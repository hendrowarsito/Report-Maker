"""
Laporan otomatis — tanpa placeholder.

1. Upload template (boleh banyak file: bab-bab laporan & surat), lembar kerja,
   dan dokumen pendukung (sertifikat, IMB, proposal)
2-4. Claude membaca template, menemukan data objek yang harus diisi, mengambil
     nilainya dari tiap sumber, dan mengecek konsistensi antarsumber
5. Penilai memeriksa tabel temuan dan memilih sumber yang dipakai
6. Preview laporan, lalu unduh
"""
import hashlib
import os
import re
import time
import zipfile
from collections import Counter
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

from report_maker import pekerjaan
from report_maker.ai import get_client
from report_maker.analisis import (
    LABEL_JENIS,
    Temuan,
    analisis_dokumen,
    buat_template_induk,
    pilih_sumber,
    rencana_perubahan,
    tebak_jenis_sumber,
)
from report_maker.checks import check_value_consistency_table
from report_maker.pemeriksaan import Hasil, kumpulkan_fakta, periksa_lembar_kerja, periksa_logika
from report_maker.docx_engine import bandingkan_format, isi_dokumen
from report_maker.pdf import docx_ke_pdf, pdf_tersedia
from report_maker.penyesuaian import daftar_paragraf, terapkan_penyesuaian, validasi_usulan
from report_maker.preview import gambar_halaman, halaman_berubah, perubahan_html, teks_per_halaman

MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
ISI_MANUAL = "Isi manual"
JANGAN_UBAH = "Jangan ubah"
BATAS_PDF_MB = 30  # batas satu permintaan API 32 MB, sisakan ruang untuk teks
JUMLAH_PH_MAKS = 3   # template dengan placeholder sebanyak ini diarahkan ke Mode placeholder
_POLA_PH = re.compile(r"\{\{\s*[#/]?[A-Za-z_][^{}]*\}\}")


@st.cache_data(show_spinner=False, max_entries=20)
def _paragraf(docx_bytes: bytes) -> dict[int, str]:
    return daftar_paragraf(docx_bytes)


@st.cache_data(show_spinner=False, max_entries=20)
def _pdf(docx_bytes: bytes) -> bytes:
    return docx_ke_pdf(docx_bytes)


@st.cache_data(show_spinner=False, max_entries=20)
def _teks_halaman(pdf: bytes) -> list[str]:
    return teks_per_halaman(pdf)


@st.cache_data(show_spinner=False, max_entries=200)
def _gambar_halaman(pdf: bytes, nomor: int) -> bytes:
    return gambar_halaman(pdf, nomor)


def _api_key() -> str:
    """API key dari secrets / variabel lingkungan, atau isian pengguna."""
    try:
        key = st.secrets.get("ANTHROPIC_API_KEY", "")
    except Exception:  # secrets.toml tidak ada
        key = ""
    key = key or os.environ.get("ANTHROPIC_API_KEY", "")
    if key:
        st.caption("API key diambil dari secrets / variabel lingkungan `ANTHROPIC_API_KEY`.")
        return key
    return st.text_input(
        "API Key Anthropic",
        key="api_key",
        type="password",
        placeholder="sk-ant-...",
        help="Dapatkan API key di console.anthropic.com. "
             "Simpan di .streamlit/secrets.toml agar tidak perlu diisi ulang.",
    )


def _tampilkan_pemeriksaan(hasil: list[Hasil], kosong: str) -> None:
    """Tampilkan hasil pemeriksaan: error merah, peringatan kuning, lolos hijau."""
    if not any(h.tingkat != "ok" for h in hasil):
        st.success(kosong + "".join(f"\n- {h.judul}" for h in hasil))
        return
    for h in hasil:
        isi = h.judul + "".join(f"\n- {r}" for r in h.rincian)
        {"error": st.error, "peringatan": st.warning}.get(h.tingkat, st.success)(isi)


@st.cache_data(show_spinner=False, max_entries=10)
def _periksa_lk(xlsx_bytes: bytes) -> list[Hasil]:
    return periksa_lembar_kerja(xlsx_bytes)


def _cocokkan_sumber(nama: str, daftar: list[str]) -> str:
    """Nama sumber dari Claude → nama file yang di-upload (abaikan huruf besar/kecil)."""
    if nama in daftar:
        return nama
    return next((d for d in daftar if d.lower() == nama.lower()), nama)


# ---------------------------------------------------------------------------
# ① Upload
# ---------------------------------------------------------------------------
st.subheader("① Upload dokumen")
c1, c2 = st.columns(2)
templates = c1.file_uploader(
    "Template laporan — bab-bab & surat (.docx)", type=["docx"], accept_multiple_files=True
)
lembar_kerja = c2.file_uploader("Lembar kerja penilaian (.xlsx)", type=["xlsx"])
pendukung = st.file_uploader(
    "Dokumen pendukung — sertifikat tanah, IMB/PBG, proposal, dll. (.pdf / .docx)",
    type=["pdf", "docx"],
    accept_multiple_files=True,
)

with st.expander("Pengaturan"):
    api_key = _api_key()
    claude_ready = bool(api_key and api_key.startswith("sk-ant-"))
    if api_key and not claude_ready:
        st.warning("Format API key tidak valid.")
    teliti = st.toggle(
        "Analisis lebih teliti",
        help="Claude berpikir lebih dalam — untuk dokumen rumit atau bila ada data "
             "yang terlewat. Prosesnya lebih lama dan sedikit lebih mahal.",
    )

sumber_files = ([lembar_kerja] if lembar_kerja else []) + list(pendukung or [])
if not (templates and sumber_files):
    st.info("Upload template laporan dan minimal satu sumber data (lembar kerja atau dokumen pendukung).")
    st.stop()

nama_template = [f.name for f in templates]
if len(set(nama_template)) < len(nama_template):
    st.error("Ada file template dengan nama sama. Ubah namanya agar bisa dibedakan.")
    st.stop()

template_bytes = {f.name: f.getvalue() for f in templates}
paragraf_per_file = {nama: _paragraf(isi) for nama, isi in template_bytes.items()}

# Template berplaceholder ({{…}}, {{#jika}}) butuh pengisian per key dan bagian bersyarat:
# halaman ini hanya mengganti teks data objek, jadi penanda dan placeholder akan tertinggal.
berplaceholder = {
    nama: n for nama, paragraf in paragraf_per_file.items()
    if (n := sum(len(_POLA_PH.findall(t)) for t in paragraf.values())) >= JUMLAH_PH_MAKS
}
if berplaceholder:
    st.error(
        "Template ini memakai placeholder `{{…}}` dan bagian bersyarat `{{#jika}}`: "
        + ", ".join(f"**{n}** ({j} placeholder)" for n, j in berplaceholder.items())
        + ". Laporan otomatis hanya mengganti data objek di laporan lama, jadi penanda, "
        "placeholder, dan frasa akan tertinggal di hasil.\n\n"
        "Gunakan **Siapkan lembar kerja**: Claude mengisi formulir dari dokumen yang sama, "
        "lalu laporan dibuat di **Mode placeholder** dengan bagian bersyarat yang benar."
    )
    st.page_link("halaman/lembar.py", label="Buka Siapkan lembar kerja →", icon="📝")
    st.stop()
sumber = [(f.name, f.getvalue()) for f in sumber_files]
nama_sumber = [n for n, _ in sumber]
ukuran_pdf_mb = sum(len(b) for n, b in sumber if n.lower().endswith(".pdf")) / 1_000_000

if lembar_kerja:
    try:
        hasil_lk = _periksa_lk(lembar_kerja.getvalue())
    except Exception as e:  # file rusak/terkunci: jangan hentikan alur utama
        hasil_lk = [Hasil("error", f"Lembar kerja tidak bisa diperiksa: {e}")]
    ada_error_lk = any(h.tingkat == "error" for h in hasil_lk)
    with st.expander(
        "Pemeriksaan lembar kerja — " + (
            "✅ siap" if not hasil_lk else
            f"{'❌' if ada_error_lk else '⚠️'} {len(hasil_lk)} hal perlu diperiksa"
        ),
        expanded=ada_error_lk,
    ):
        st.caption("Tanpa AI, tanpa biaya. Perbaiki di Excel dulu agar analisis tidak membaca data yang belum siap.")
        _tampilkan_pemeriksaan(hasil_lk, "Tidak ada error rumus, isian 'xxx', nilai 0, atau tanggal yang tidak seragam.")

# ---------------------------------------------------------------------------
# ② Analisis
# ---------------------------------------------------------------------------
st.divider()
st.subheader("② Analisis")
st.caption(
    f"Template: {len(template_bytes)} file, "
    f"{sum(len(p) for p in paragraf_per_file.values())} paragraf · "
    f"Sumber: {', '.join(nama_sumber)}. "
    "Claude mencari data objek di template (alamat, sertifikat, luas, IMB, nilai, dll.), "
    "mengambil nilainya dari setiap sumber, dan mengecek apakah sumber-sumber itu sama."
)

# VERSI_ANALISIS dinaikkan bila penomoran paragraf/format hasil berubah, agar hasil
# lama yang tersimpan di server tidak dipakai ulang
VERSI_ANALISIS = b"3"
kunci = hashlib.md5(
    VERSI_ANALISIS + b"".join(n.encode() + b for n, b in [*template_bytes.items(), *sumber])
).hexdigest()
kunci_analisis = f"analisis_{kunci}"

if ukuran_pdf_mb > BATAS_PDF_MB:
    st.error(
        f"Total PDF {ukuran_pdf_mb:.1f} MB melebihi batas {BATAS_PDF_MB} MB. "
        "Kurangi jumlah file atau perkecil ukuran scan."
    )
    st.stop()
if not claude_ready:
    st.warning("Isi API key di Pengaturan untuk menjalankan analisis.")
    st.stop()

def _saring(temuan: list[Temuan]) -> int:
    """Buang lokasi yang file/teksnya tidak benar-benar ada di template. Kembalikan jumlahnya."""
    dibuang = 0
    for t in temuan:
        sah = []
        for m in t.kemunculan:
            m.dokumen = _cocokkan_sumber(m.dokumen, nama_template)
            if m.teks_lama and m.teks_lama in paragraf_per_file.get(m.dokumen, {}).get(m.paragraf, ""):
                sah.append(m)
        dibuang += len(t.kemunculan) - len(sah)
        t.kemunculan = sah
    return dibuang


@st.fragment(run_every=2)
def _pantau_analisis(kunci: str) -> None:
    """Tampilkan kemajuan analisis latar belakang; muat ulang halaman saat selesai."""
    p = pekerjaan.status(kunci)
    if p is None or p.status != "berjalan":
        st.rerun()
    detik = int(time.time() - p.mulai)
    if p.karakter:
        fase = f"Claude sedang menulis temuan… ({p.karakter:,} karakter diterima)".replace(",", ".")
    else:
        fase = "Claude sedang membaca template dan dokumen sumber…"
    st.info(f"⏳ {fase} — {detik // 60}:{detik % 60:02d}")
    st.caption(
        "Analisis berjalan di server: aman ditinggal pindah aplikasi atau layar mati. "
        "Bila sesi terputus lama, upload ulang file yang sama — hasilnya langsung muncul "
        "tanpa analisis ulang."
    )


# Hasil analisis sebelumnya untuk file yang sama: muat dari disk, tanpa biaya
if kunci_analisis not in st.session_state and (tersimpan := pekerjaan.muat_hasil(kunci)):
    temuan_disk, catatan_disk = tersimpan
    st.session_state[kunci_analisis] = (temuan_disk, catatan_disk, _saring(temuan_disk))
    if not st.session_state.get(f"dimulai_{kunci}"):
        st.toast("Hasil analisis sebelumnya untuk file yang sama dimuat — tanpa biaya.")

berjalan = (p := pekerjaan.status(kunci)) is not None and p.status == "berjalan"
if not berjalan and st.button(
    "Analisis ulang" if kunci_analisis in st.session_state else "Analisis dokumen",
    type="primary",
):
    st.session_state.pop(kunci_analisis, None)
    st.session_state[f"dimulai_{kunci}"] = True   # hasilnya nanti bukan "hasil sebelumnya"
    pekerjaan.hapus_hasil(kunci)
    pekerjaan.bersihkan_lama()
    client = get_client(api_key)
    effort = "high" if teliti else "medium"
    pekerjaan.mulai(
        kunci,
        lambda progres: analisis_dokumen(
            client, paragraf_per_file, sumber, effort=effort, progres=progres
        ),
    )
    berjalan = True

if berjalan:
    _pantau_analisis(kunci)
    st.stop()

if (p := pekerjaan.status(kunci)) is not None and p.status == "gagal" \
        and kunci_analisis not in st.session_state:
    pesan = p.galat
    if "authentication_error" in pesan or "invalid x-api-key" in pesan:
        pesan = "API key tidak valid atau sudah dicabut. Periksa di Pengaturan."
    elif "rate_limit" in pesan or "overloaded" in pesan:
        pesan = "Layanan Claude sedang sibuk. Tunggu sebentar lalu klik Analisis lagi."
    elif "credit balance" in pesan:
        pesan = "Saldo kredit API habis. Isi ulang di console.anthropic.com."
    st.error(f"Analisis gagal: {pesan}")

if kunci_analisis not in st.session_state:
    st.stop()
temuan, catatan, dibuang = st.session_state[kunci_analisis]
temuan: list[Temuan]

if catatan:
    st.info(f"**Catatan Claude:** {catatan}")
if dibuang:
    st.caption(f"{dibuang} lokasi di template diabaikan karena teksnya tidak cocok persis.")

# ---------------------------------------------------------------------------
# ③ Temuan & pilihan sumber
# ---------------------------------------------------------------------------
st.divider()
st.subheader("③ Periksa temuan & pilih sumber")

kolom_sumber = list(nama_sumber)
for t in temuan:
    for k in t.kandidat:
        k.sumber = _cocokkan_sumber(k.sumber, nama_sumber)
        if k.sumber not in kolom_sumber:
            kolom_sumber.append(k.sumber)


def _status(t: Temuan) -> str:
    if not t.kandidat:
        return "❓ Tidak ada di sumber"
    if len(t.kandidat) == 1:
        return "➖ Satu sumber"
    return "✅ Sama" if t.konsisten else "⚠️ Berbeda"


# Jenis tiap sumber (dari analisis Claude, cadangan: nama file) untuk judul kolom
jenis_sumber = {n: tebak_jenis_sumber(n) for n in kolom_sumber}
for t in temuan:
    for k in t.kandidat:
        jenis_sumber[k.sumber] = k.jenis
judul_kolom = {n: f"{n} [{LABEL_JENIS.get(jenis_sumber[n], 'dokumen lain')}]" for n in kolom_sumber}


# Yang berbeda antarsumber tampil paling atas
urutan = sorted(range(len(temuan)), key=lambda i: (_status(temuan[i]) != "⚠️ Berbeda", i))
jumlah_beda = sum(_status(t) == "⚠️ Berbeda" for t in temuan)
jumlah_kosong = sum(not t.kemunculan for t in temuan)

m1, m2, m3 = st.columns(3)
m1.metric("Data ditemukan", len(temuan))
m2.metric("Berbeda antarsumber", jumlah_beda)
m3.metric("Lokasi di laporan", sum(len(t.kemunculan) for t in temuan))
if jumlah_beda:
    st.warning(
        f"{jumlah_beda} data berbeda antarsumber. Kolom **Gunakan** sudah diisi menurut aturan: "
        "data sertifikat dari **sertifikat** (bila tidak ada/tidak jelas: lembar kerja), data "
        "bangunan dari IMB/PBG, data penugasan dari proposal, hasil penilaian dari lembar kerja."
    )

baris = []
for i in urutan:
    t = temuan[i]
    # Semua nilai dari tiap file (bisa lebih dari satu, mis. sheet berbeda)
    per_sumber: dict[str, list[str]] = {}
    for k in t.kandidat:
        tanda = "" if k.jelas else " ⚠ tidak jelas"
        per_sumber.setdefault(k.sumber, []).append(f"{k.nilai}  ({k.lokasi}){tanda}")
    sumber_pilihan, dasar = pilih_sumber(t)
    baris.append({
        "Data": t.nama,
        "Status": _status(t),
        **{judul_kolom[s]: " · ".join(per_sumber.get(s, [])) for s in kolom_sumber},
        "Gunakan": sumber_pilihan or JANGAN_UBAH,
        "Dasar pilihan": dasar if sumber_pilihan else f"— {dasar}",
        "Nilai manual": "",
        "Di laporan saat ini": " · ".join(dict.fromkeys(m.teks_lama for m in t.kemunculan)) or "—",
        "Muncul di": ", ".join(
            f"{Path(d).stem} ({n}×)" for d, n in Counter(m.dokumen for m in t.kemunculan).items()
        ) or "—",
        "Keterangan": t.penjelasan,
    })

st.caption(
    "Periksa setiap baris. Kolom **Gunakan** sudah diisi menurut aturan sumber (lihat *Dasar "
    f"pilihan*); ganti bila perlu, pilih **{ISI_MANUAL}** lalu tulis di *Nilai manual*, atau "
    f"**{JANGAN_UBAH}**."
)
df = st.data_editor(
    pd.DataFrame(baris),
    column_config={
        "Gunakan": st.column_config.SelectboxColumn(
            options=kolom_sumber + [ISI_MANUAL, JANGAN_UBAH], required=True
        ),
        "Nilai manual": st.column_config.TextColumn(help=f"Dipakai bila Gunakan = {ISI_MANUAL}"),
    },
    disabled=[c for c in baris[0] if c not in ("Gunakan", "Nilai manual")] if baris else True,
    hide_index=True,
    width="stretch",
    key=f"temuan_{kunci}",
)

nilai_dipakai: dict[int, str] = {}
peringatan: list[str] = []
for i, (_, r) in zip(urutan, df.iterrows()):
    t = temuan[i]
    pilihan = r["Gunakan"]
    if pilihan == JANGAN_UBAH or not t.kemunculan:
        continue
    if pilihan == ISI_MANUAL:
        manual = "" if pd.isna(r["Nilai manual"]) else str(r["Nilai manual"]).strip()
        if manual:
            nilai_dipakai[i] = manual
        else:
            peringatan.append(f"**{t.nama}**: {ISI_MANUAL} dipilih tetapi Nilai manual kosong — tidak diubah")
        continue
    # Dari file terpilih: utamakan nilai yang jelas, lalu nilai pertama
    dari_file = [k for k in t.kandidat if k.sumber == pilihan]
    nilai = next((k.nilai for k in dari_file if k.jelas), dari_file[0].nilai if dari_file else None)
    if nilai is None:
        peringatan.append(f"**{t.nama}**: {pilihan} tidak memuat data ini — tidak diubah")
    else:
        nilai_dipakai[i] = nilai

perubahan_per_file, peringatan_angka = rencana_perubahan(temuan, nilai_dipakai)
perubahan_per_file = {
    nama: validasi_usulan(paragraf_per_file[nama], usulan)[0]
    for nama, usulan in perubahan_per_file.items()
}
jumlah_perubahan = sum(len(u) for u in perubahan_per_file.values())
peringatan += peringatan_angka

if jumlah_kosong:
    st.caption(f"{jumlah_kosong} data hanya untuk pengecekan (tidak ada lokasinya di template).")
if peringatan:
    st.warning(
        f"{len(peringatan)} data tidak diterapkan ke laporan:\n"
        + "\n".join(f"- {p}" for p in peringatan)
    )

with st.expander(f"Rincian {jumlah_perubahan} perubahan yang akan ditulis ke laporan"):
    if jumlah_perubahan:
        rincian = [
            (nama, u) for nama in nama_template for u in perubahan_per_file.get(nama, [])
        ]
        st.dataframe(
            pd.DataFrame({
                "Dokumen": [nama for nama, _ in rincian],
                "Paragraf": [u.paragraf for _, u in rincian],
                "Data": [u.alasan for _, u in rincian],
                "Teks lama": [u.teks_lama for _, u in rincian],
                "Teks baru": [u.teks_baru for _, u in rincian],
            }),
            hide_index=True,
            width="stretch",
        )
    else:
        st.write("Tidak ada perubahan — template sudah sesuai dengan pilihan di atas.")

# ---------------------------------------------------------------------------
# ④ Preview
# ---------------------------------------------------------------------------
hasil: dict[str, bytes] = {}
masalah: list[str] = []
jumlah = 0
for nama in nama_template:
    isi, n = terapkan_penyesuaian(template_bytes[nama], perubahan_per_file.get(nama, []))
    hasil[nama] = isi
    jumlah += n
    _, teks_hasil, sisa_placeholder = isi_dokumen(isi, {}, ())
    nominal = check_value_consistency_table(teks_hasil)
    salah_nominal = nominal[nominal["Status"].str.startswith("❌")]
    if sisa_placeholder:
        masalah.append(
            f"**{nama}** — {len(sisa_placeholder)} placeholder tersisa: "
            + ", ".join(f"`{{{{{p}}}}}`" for p in sisa_placeholder)
        )
    for _, r in salah_nominal.iterrows():
        masalah.append(f"**{nama}** — {r['Angka (Rp)']} ({r['Terbilang di Dokumen']}): {r['Status']}")

st.divider()
st.subheader("④ Preview laporan")
st.caption("Periksa tampilan akhir sebelum diunduh. Ubah pilihan di tabel ③ bila ada yang keliru — preview ikut diperbarui.")

# Kewajaran nilai yang akan ditulis: likuidasi vs pasar, komponen = total, urutan tanggal
# Data yang ditulis memakai pilihan di tabel; data "hanya pengecekan" (mis. tarif
# likuidasi yang tidak ada di template) memakai sumber pilihan aturan
fakta_laporan: dict[str, str] = {}
for i, t in enumerate(temuan):
    if i in nilai_dipakai:
        fakta_laporan[t.nama] = nilai_dipakai[i]
    elif not t.kemunculan and (sumber_aturan := pilih_sumber(t)[0]):
        fakta_laporan[t.nama] = next(k.nilai for k in t.kandidat if k.sumber == sumber_aturan)
hasil_logika = periksa_logika(kumpulkan_fakta(fakta_laporan))
if hasil_logika:
    jumlah_peringatan = sum(h.tingkat != "ok" for h in hasil_logika)
    with st.expander(
        "Pemeriksaan logika nilai — " + (
            f"⚠️ {jumlah_peringatan} hal perlu diperiksa" if jumlah_peringatan else "✅ wajar"
        ),
        expanded=bool(jumlah_peringatan),
    ):
        _tampilkan_pemeriksaan(hasil_logika, "Semua pemeriksaan lolos:")

dok = (
    st.selectbox("Dokumen", nama_template, key="preview_dokumen")
    if len(nama_template) > 1 else nama_template[0]
)
perubahan_dok = perubahan_per_file.get(dok, [])
tab_halaman, tab_teks = st.tabs(["Tampilan halaman", f"Perubahan teks ({len(perubahan_dok)})"])

with tab_halaman:
    if not pdf_tersedia():
        st.info(
            "Preview halaman butuh LibreOffice di server (lihat README). "
            "Perubahan tetap bisa diperiksa di tab **Perubahan teks**."
        )
    else:
        try:
            with st.spinner("Menyiapkan preview..."):
                pdf_dok = _pdf(hasil[dok])
                teks_halaman = _teks_halaman(pdf_dok)
        except RuntimeError as e:
            st.error(str(e))
        else:
            berubah = halaman_berubah(teks_halaman, [u.teks_baru for u in perubahan_dok])
            c1, c2 = st.columns([2, 3])
            hanya_berubah = c1.toggle(
                "Hanya halaman yang berubah", value=bool(berubah), disabled=not berubah,
                key=f"preview_berubah_{dok}",
            )
            daftar = berubah if hanya_berubah and berubah else list(range(1, len(teks_halaman) + 1))
            c2.caption(
                f"{len(teks_halaman)} halaman · ada perubahan di halaman "
                f"{', '.join(map(str, berubah)) or '—'}"
            )
            if len(daftar) > 1:
                nomor = st.select_slider(
                    "Halaman", options=daftar, key=f"preview_halaman_{dok}_{hanya_berubah}"
                )
            else:
                nomor = daftar[0]
            st.image(_gambar_halaman(pdf_dok, nomor), caption=f"{dok} — halaman {nomor}", width=820)

with tab_teks:
    if not perubahan_dok:
        st.write("Tidak ada perubahan di dokumen ini.")
    for nomor, isi in perubahan_html(paragraf_per_file[dok], perubahan_dok):
        st.markdown(
            f'<div style="border-left:3px solid #312266;padding:4px 10px;margin:6px 0">'
            f'<small style="opacity:.6">Paragraf [{nomor}]</small><br>{isi}</div>',
            unsafe_allow_html=True,
        )

# ---------------------------------------------------------------------------
# ⑤ Unduh
# ---------------------------------------------------------------------------
st.divider()
st.subheader("⑤ Unduh laporan")

if masalah:
    st.warning("Periksa sebelum dikirim:\n" + "\n".join(f"- {m}" for m in masalah))
else:
    st.success(f"Laporan siap — {jumlah} penggantian di {len(hasil)} file.")

# Bukti format tidak berubah: hanya isi teks yang boleh berbeda dari template
format_berubah = {
    nama: bagian for nama, isi in hasil.items()
    if (bagian := bandingkan_format(template_bytes[nama], isi))
}
if format_berubah:
    st.error(
        "Format berubah di luar isi teks — jangan kirim sebelum diperiksa:\n"
        + "\n".join(f"- **{n}**: {', '.join(b)}" for n, b in format_berubah.items())
    )
else:
    st.caption("✅ Format template utuh — diverifikasi: hanya isi teks yang berubah.")

nama_hasil = {nama: f"{Path(nama).stem}_terisi" for nama in nama_template}
buat_pdf = pdf_tersedia() and st.toggle("Sertakan PDF")
pdfs: dict[str, bytes] = {}
if buat_pdf:
    try:
        with st.spinner("Membuat PDF..."):
            pdfs = {nama: _pdf(isi) for nama, isi in hasil.items()}
    except RuntimeError as e:
        st.error(str(e))

if len(hasil) == 1:
    nama, isi = next(iter(hasil.items()))
    c1, c2, _ = st.columns([1, 1, 3])
    c1.download_button(
        "Unduh Word (.docx)", data=isi, file_name=f"{nama_hasil[nama]}.docx",
        mime=MIME_DOCX, type="primary", width="stretch",
    )
    if nama in pdfs:
        c2.download_button(
            "Unduh PDF", data=pdfs[nama], file_name=f"{nama_hasil[nama]}.pdf",
            mime="application/pdf", width="stretch",
        )
else:
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zipf:
        for nama, isi in hasil.items():
            zipf.writestr(f"{nama_hasil[nama]}.docx", isi)
            if nama in pdfs:
                zipf.writestr(f"{nama_hasil[nama]}.pdf", pdfs[nama])
    st.download_button(
        f"Unduh semua ({len(hasil)} file, .zip)",
        data=zip_buffer.getvalue(),
        file_name="Laporan_terisi.zip",
        mime="application/zip",
        type="primary",
    )
    with st.expander("Unduh per file"):
        for nama, isi in hasil.items():
            st.download_button(
                f"{nama_hasil[nama]}.docx", data=isi, file_name=f"{nama_hasil[nama]}.docx",
                mime=MIME_DOCX, key=f"unduh_{nama}",
            )

# ---------------------------------------------------------------------------
# Template induk — untuk laporan berikutnya
# ---------------------------------------------------------------------------
with st.expander("Buat template induk dari template ini (untuk laporan berikutnya)"):
    st.caption(
        "Data lama yang ditemukan analisis di template diganti placeholder bernama jelas, "
        "mis. `{{luas_tanah}}`, `{{nilai_pasar}}`, `{{nilai_pasar_kalimat_cap}}` (terbilang "
        "otomatis). Format template tetap utuh. Pakai template induk ini untuk laporan berikutnya "
        "— di halaman ini analisis jadi lebih tepat, atau di **Mode placeholder** diisi langsung "
        "dari lembar kerja tanpa AI (setelah pemetaan tersimpan)."
    )
    induk, kamus = buat_template_induk(template_bytes, temuan)
    if not kamus:
        st.info("Tidak ada data lama yang bisa diganti placeholder — template sudah berplaceholder.")
    else:
        rusak = {n: b for n, isi in induk.items() if (b := bandingkan_format(template_bytes[n], isi))}
        if rusak:
            st.error("Format template induk berubah — jangan dipakai: " + ", ".join(rusak))
        else:
            st.caption(f"✅ {len(kamus)} placeholder · format template utuh")
        df_kamus = pd.DataFrame(kamus).rename(columns={
            "placeholder": "Placeholder", "data": "Data", "kategori": "Kategori",
            "bentuk": "Bentuk", "contoh_nilai_lama": "Nilai lama", "dokumen": "Dokumen",
        })
        st.dataframe(df_kamus, hide_index=True, width="stretch")
        zip_induk = BytesIO()
        with zipfile.ZipFile(zip_induk, "w", zipfile.ZIP_DEFLATED) as zipf:
            for nama, isi in induk.items():
                zipf.writestr(f"{Path(nama).stem.replace('_terisi', '')}_induk.docx", isi)
            zipf.writestr("daftar_placeholder.csv", df_kamus.to_csv(index=False).encode("utf-8-sig"))
        st.download_button(
            f"Unduh template induk ({len(induk)} file + daftar placeholder, .zip)",
            data=zip_induk.getvalue(),
            file_name="Template_induk.zip",
            mime="application/zip",
            disabled=bool(rusak),
        )

