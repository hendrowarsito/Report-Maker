"""
Siapkan lembar kerja — sebelum Mode placeholder.

① Pilih template
② Unduh formulir lembar kerja kosong untuk template itu (label, status, dropdown)
③ Opsional: Claude mengisi formulir dari proposal, lembar kerja penilaian, dan
   dokumen data; penilai memeriksa, lalu memakainya di Mode placeholder.
"""
import hashlib
import os
import time
from collections import Counter
from pathlib import Path

import pandas as pd
import streamlit as st

from halaman.komponen_frasa import frasa_aktif
from report_maker import pekerjaan
from report_maker.ai import get_client
from report_maker.analisis import SumberTerlaluBesar, susun_sumber
from report_maker.docx_engine import konteks_placeholder
from report_maker.formulir import (
    DROPDOWN,
    JENIS_OBYEK,
    MAKS_BANGUNAN,
    MAKS_SARANA,
    MAKS_ULANG_PROFIL,
    OTOMATIS,
    PILIHAN,
    STANDAR,
    TUJUAN,
    TUJUAN_LIKUIDASI,
    URUTAN_STATUS,
    WAJIB,
    IsianTerisi,
    Profil,
    baca_contoh_sheet,
    buat_formulir,
    data_profil,
    kebutuhan_template,
    kunci_profil,
    susun_formulir,
    tambah_baris_profil,
    terapkan_profil,
)
from report_maker.isi_ai import KEYAKINAN_AI, isi_formulir_ai, isian_dari_dict, isian_ke_dict
from report_maker.katalog import daftar_template_pustaka, muat_kamus, muat_katalog

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
FOLDER_PUSTAKA = Path(__file__).resolve().parent.parent / "pustaka"
FOLDER_TEMPLATE = FOLDER_PUSTAKA / "template"
BATAS_MB = 30   # satu permintaan API maksimal 32 MB


@st.cache_data(show_spinner=False)
def _katalog(isi: bytes):
    return muat_katalog(isi)


def _template_pustaka():
    """Template baku di pustaka; daftar file dibaca ulang tiap rerun agar ikut perubahan repo."""
    try:
        katalog = _katalog((FOLDER_PUSTAKA / "katalog_template.xlsx").read_bytes())
    except Exception:  # katalog rusak: tetap tampilkan file template
        katalog = None
    return daftar_template_pustaka(FOLDER_TEMPLATE, katalog)


@st.cache_data(show_spinner=False)
def _muat_kamus(isi: bytes):
    return muat_kamus(isi)


def _kamus():
    """Kamus dibaca ulang bila filenya berubah (cache berdasarkan isi file)."""
    return _muat_kamus((FOLDER_PUSTAKA / "kamus_data.xlsx").read_bytes())


@st.cache_data(show_spinner=False, max_entries=20)
def _kebutuhan(templates: dict[str, bytes], _frasa: dict, sidik_frasa: str):
    return kebutuhan_template(templates, _frasa)


@st.cache_data(show_spinner=False, max_entries=20)
def _dengan_profil(templates: dict[str, bytes], profil: Profil, syarat: frozenset) -> dict[str, bytes]:
    return terapkan_profil(templates, profil, set(syarat))


def _profil(keb) -> tuple[Profil | None, dict[str, str]]:
    """Widget profil laporan — hanya untuk bagian yang memang diatur template terpilih."""
    ada = kunci_profil(keb.syarat)
    if not ada:
        return None, {}
    st.markdown("**Profil laporan** — formulir hanya memuat data untuk bagian yang dipilih di sini.")
    pf = Profil()
    if {"jenis_obyek", "standar_laporan"} & ada:
        e1, e2, _ = st.columns(3)
        if "jenis_obyek" in ada:
            pf.jenis_obyek = JENIS_OBYEK[e1.selectbox("Jenis obyek", list(JENIS_OBYEK), key="profil_jenis")]
        if "standar_laporan" in ada:
            if pf.jenis_obyek in ("kapal", "mesin"):
                e2.caption("Standar laporan: SPI (format POJK hanya untuk properti).")
            else:
                pf.standar = STANDAR[e2.selectbox("Standar laporan", list(STANDAR), key="profil_standar")]
    c1, c2, c3 = st.columns(3)
    if "tujuan_penugasan" in ada:
        label = c1.selectbox("Tujuan penugasan", list(TUJUAN), key="profil_tujuan")
        pf.tujuan = TUJUAN[label]
    if "nilai_pasar_usd" in ada:
        pf.usd = c2.radio("Mata uang laporan", ["Rupiah", "US$ + padanan Rupiah"], key="profil_mu",
                          horizontal=True) != "Rupiah"
    if "nilai_likuidasi" in ada:
        # bawaan ikut tujuan: jaminan/lelang dengan likuidasi, pelaporan keuangan/transaksi tanpa
        pf.likuidasi = c3.toggle("Dengan nilai likuidasi", value=pf.tujuan in TUJUAN_LIKUIDASI,
                                 key=f"profil_likuidasi_{pf.tujuan}")
    if "pendekatan_penilaian" in ada:
        lain = "(diisi sendiri di lembar kerja)"
        opsi = [*PILIHAN["pendekatan_penilaian"], lain]
        # hotel: bawaan pendekatan pendapatan (DCF) + biaya; key terpisah agar bawaan ikut jenis obyek
        hotel = pf.jenis_obyek == "hotel"
        pilih = st.selectbox("Pendekatan penilaian", opsi, index=len(opsi) - 2 if hotel else 0,
                             key="profil_pdk_hotel" if hotel else "profil_pdk")
        pf.pendekatan = "" if pilih == lain else pilih
    if pf.jenis_obyek == "kapal":       # bangunan, sarana, tanaman, mesin & kendaraan hanya untuk properti
        pf.bangunan = 0
        return pf, data_profil(pf, keb.syarat)[2]
    if pf.jenis_obyek == "mesin":       # mesin & peralatan saja: tanpa tanah, bangunan, sarana, tanaman
        pf.bangunan = 0
        d1, d2, _ = st.columns(3)
        if "rincian_peralatan" in ada:
            pf.peralatan = d1.toggle("Ada mesin/peralatan", value=True, key="profil_peralatan_m")
        if "rincian_kendaraan" in ada:
            pf.kendaraan = d2.toggle("Ada kendaraan", value=False, key="profil_kendaraan")
        return pf, data_profil(pf, keb.syarat)[2]
    # template dengan {{#ulang …}}: jumlah bebas; template lama: sebanyak kunci bangunanN_/saranaN_
    n_bgn = MAKS_ULANG_PROFIL if "jumlah_bangunan" in ada else (
        sum(1 for k in ada if k.startswith("bangunan")) or (1 if "luas_bangunan" in ada else 0))
    n_srn = MAKS_ULANG_PROFIL if "jumlah_sarana" in ada else sum(1 for k in ada if k.startswith("sarana"))
    d1, d2, d3 = st.columns(3)
    if "jumlah_obyek" in ada:
        pojk = "pojk" in pf.standar.lower()
        pf.obyek = int(d1.number_input("Jumlah obyek", 1, MAKS_ULANG_PROFIL, value=1, key="profil_obyek",
                                       help="≥ 2: satu laporan untuk beberapa obyek (lokasi/sertifikat berbeda) — "
                                            + ("bab I uraian umum, lalu satu bab per obyek (II, III, …) berisi "
                                               "ringkasan, pendekatan, uraian penilaian, dan uraian obyek."
                                               if pojk else "tabel nilai per obyek, resume per obyek, dan bab E "
                                                            "diulang per obyek.")))
    per = " per obyek" if pf.obyek >= 2 else ""
    if n_bgn:
        maks = n_bgn if "jumlah_bangunan" in ada else (min(n_bgn, MAKS_BANGUNAN) if n_bgn > 1 else 1)
        pf.bangunan = int(d1.number_input("Jumlah bangunan" + per, 0, maks,
                                          value=1, key="profil_bangunan"))
    if n_srn:
        maks = n_srn if "jumlah_sarana" in ada else min(n_srn, MAKS_SARANA)
        pf.sarana = int(d2.number_input("Jumlah sarana pelengkap" + per, 0, maks, value=1,
                                        key="profil_sarana"))
    if pf.jenis_obyek == "hotel":       # hotel: FF&E, mesin, peralatan kantor, kendaraan
        h1, h2, h3, h4 = st.columns(4)
        if "rincian_ffe" in ada:
            pf.ffe = h1.toggle("Ada FF&E hotel", value=True, key="profil_ffe")
        if "rincian_peralatan" in ada:
            pf.peralatan = h2.toggle("Ada mesin", value=True, key="profil_peralatan_h")
        if "rincian_peralatan_kantor" in ada:
            pf.kantor = h3.toggle("Ada peralatan kantor", value=True, key="profil_kantor")
        if "rincian_kendaraan" in ada:
            pf.kendaraan = h4.toggle("Ada kendaraan", value=False, key="profil_kendaraan")
        return pf, data_profil(pf, keb.syarat)[2]
    if "rincian_peralatan" in ada:
        pf.peralatan = d3.toggle("Ada mesin/peralatan", value=False, key="profil_peralatan")
    if "rincian_kendaraan" in ada:
        pf.kendaraan = d3.toggle("Ada kendaraan", value=False, key="profil_kendaraan")
    if "rincian_tanaman" in ada:
        pf.tanaman = d2.toggle("Ada tanaman", value=False, key="profil_tanaman")
    return pf, data_profil(pf, keb.syarat)[2]


@st.cache_data(show_spinner=False, max_entries=20)
def _konteks(docx_bytes: bytes) -> dict[str, str]:
    return konteks_placeholder(docx_bytes)


def _api_key() -> str:
    try:
        key = st.secrets.get("ANTHROPIC_API_KEY", "")
    except Exception:  # secrets.toml tidak ada
        key = ""
    key = key or os.environ.get("ANTHROPIC_API_KEY", "")
    if key:
        st.caption("API key diambil dari secrets / variabel lingkungan `ANTHROPIC_API_KEY`.")
        return key
    return st.text_input(
        "API Key Anthropic", key="api_key", type="password", placeholder="sk-ant-...",
        help="Simpan di .streamlit/secrets.toml agar tidak perlu diisi ulang.",
    )


# ---------------------------------------------------------------------------
# ① Template
# ---------------------------------------------------------------------------
st.subheader("① Pilih template")
st.caption(
    "Aplikasi membuat lembar kerja yang hanya berisi data yang dibutuhkan template, "
    "lengkap dengan label, status wajib/opsional, dan contoh isian."
)
pustaka = _template_pustaka()
per_label = {t.label: t for t in pustaka}
terpilih = st.multiselect(
    "Template dari pustaka", list(per_label), key="lembar_template",
    placeholder="Pilih template dari pustaka",
)
upload = st.file_uploader("…atau upload template sendiri (.docx)", type=["docx"], accept_multiple_files=True)

templates: dict[str, bytes] = {per_label[x].nama: per_label[x].berkas.read_bytes() for x in terpilih}
contoh: dict[str, str] = {}
for x in terpilih:
    if (c := per_label[x].contoh) is not None:
        contoh = {**baca_contoh_sheet(c.read_bytes()), **contoh}
for f in upload or []:
    templates[f.name] = f.getvalue()

if not templates:
    st.info("Pilih atau upload template untuk melanjutkan.")
    st.stop()

frasa, _, _ = frasa_aktif()
sidik_frasa = hashlib.md5(repr(sorted(frasa)).encode()).hexdigest()
keb = _kebutuhan(templates, frasa, sidik_frasa)
profil, isian_profil = _profil(keb)
if profil is not None:
    keb = _kebutuhan(_dengan_profil(templates, profil, frozenset(keb.syarat)), frasa, sidik_frasa)
baris = tambah_baris_profil(susun_formulir(keb, _kamus(), contoh), isian_profil)
nama_dasar = Path(next(iter(templates))).stem if len(templates) == 1 else "laporan"

# ---------------------------------------------------------------------------
# ② Formulir kosong
# ---------------------------------------------------------------------------
st.divider()
st.subheader("② Formulir lembar kerja")
jumlah = Counter(b.status for b in baris)
st.markdown(
    f"**{len(baris)} isian** — "
    + " · ".join(f"{s}: {jumlah[s]}" for s in URUTAN_STATUS if jumlah[s])
)
with st.expander("Lihat daftar isian"):
    st.dataframe(
        pd.DataFrame([{
            "Key": b.kunci, "Label": b.label, "Kelompok": b.kelompok, "Status": b.status,
            "Contoh isian": b.contoh, "Petunjuk": b.petunjuk,
        } for b in baris]),
        hide_index=True, width="stretch",
    )
st.download_button(
    "⬇️ Unduh formulir kosong (.xlsx)",
    buat_formulir(baris, f"Lembar kerja {nama_dasar}"),
    file_name=f"Lembar kerja {nama_dasar}.xlsx",
    mime=MIME_XLSX,
    help="Isi kolom Nilai, lalu upload di Mode placeholder.",
)
st.caption(
    "Kolom Nilai berformat Teks (nomor 00382 dan 35% tidak diubah Excel). Isian penentu bagian "
    "punya dropdown. Kolom Contoh berisi data fiktif sebagai panduan format."
)

# ---------------------------------------------------------------------------
# ③ Isi dengan Claude
# ---------------------------------------------------------------------------
st.divider()
st.subheader("③ Isi otomatis dengan Claude (opsional)")
st.caption(
    "Upload dokumen penugasan. Claude mengisi formulir beserta sumber dan lokasi setiap "
    "nilai; angka dari lembar kerja dicek ulang terhadap isi selnya. Periksa hasilnya sebelum dipakai."
)
c1, c2 = st.columns(2)
proposal = c1.file_uploader("Proposal / surat penugasan (.pdf / .docx)", type=["pdf", "docx"],
                            accept_multiple_files=True)
lk = c2.file_uploader("Lembar kerja penilaian (.xlsx)", type=["xlsx"], accept_multiple_files=True)
data_dok = st.file_uploader(
    "Dokumen data — sertifikat, IMB/PBG, PBB, KRK, foto dokumen (.pdf / .docx / .jpg / .png)",
    type=["pdf", "docx", "jpg", "jpeg", "png"], accept_multiple_files=True,
)
sumber = [(f.name, f.getvalue()) for f in [*(proposal or []), *(lk or []), *(data_dok or [])]]
if not sumber:
    st.stop()

# Excel tidak dikirim mentah (dibaca jadi teks, diringkas bila besar): hanya PDF/gambar/Word yang dihitung
ukuran = sum(len(isi) for nama, isi in sumber if not nama.lower().endswith(".xlsx")) / 1e6
if ukuran > BATAS_MB:
    st.error(f"Total dokumen PDF/gambar/Word {ukuran:.1f} MB — batas satu permintaan {BATAS_MB} MB. "
             "Kurangi halaman yang tidak perlu (mis. lampiran foto).")
    st.stop()



@st.cache_data(show_spinner="Memperkirakan ukuran dokumen…", max_entries=8)
def _ukuran_sumber(sumber: list[tuple[str, bytes]]) -> tuple[list[tuple[str, int, str, bool]], str]:
    """[(nama, perkiraan token, keterangan, dipangkas)], pesan galat bila terlalu besar."""
    try:
        siap = susun_sumber(sumber)
    except SumberTerlaluBesar as e:
        return [], str(e)
    return [(r.nama, r.token, r.keterangan, r.token < r.token_asli) for r in siap.rincian], ""


rincian_ukuran, galat_ukuran = _ukuran_sumber(sumber)
if galat_ukuran:
    st.error(galat_ukuran)
    st.stop()
if diringkas := [r for r in rincian_ukuran if r[3]]:
    st.info(
        "Lembar kerja besar diringkas otomatis sebelum dikirim ke Claude: " + ", ".join(f"**{n}**" for n, *_ in
        diringkas) + ". Sheet pendek (rekap, tanah, bangunan) dikirim utuh. Sheet panjang (daftar mesin, proyeksi) "
        "dikirim sebagai judul kolom, baris awal & akhir, semua baris total/jumlah/subtotal, dan statistik tiap "
        "kolom (jumlah, min, maks, nilai terbanyak) yang dihitung aplikasi dari semua baris. Angka yang dikutip "
        "dari sel tetap dicek ulang terhadap isi sel aslinya."
    )
st.caption("Perkiraan ukuran: " + "; ".join(
    f"{n} ± {t:,} token".replace(",", ".") + (f" ({k})" if k else "") for n, t, k, _ in rincian_ukuran))

with st.expander("Pengaturan Claude", expanded=False):
    api_key = _api_key()
    teliti = st.toggle("Mode teliti (lebih lama, lebih akurat)", value=True)
claude_ready = bool(api_key and api_key.startswith("sk-ant-"))
if not claude_ready:
    st.warning("Isi API key Anthropic di Pengaturan Claude untuk memakai pengisian otomatis.")
    st.stop()

sidik = hashlib.sha256()
for nama, isi in sorted(sumber):
    sidik.update(nama.encode() + hashlib.sha256(isi).digest())
sidik.update("|".join(b.kunci for b in baris).encode())
kunci = "isian_" + sidik.hexdigest()[:32]
kunci_sesi = f"hasil_{kunci}"


@st.fragment(run_every=2)
def _pantau(kunci: str) -> None:
    p = pekerjaan.status(kunci)
    if p is None or p.status != "berjalan":
        st.rerun()
    detik = int(time.time() - p.mulai)
    fase = (f"Claude sedang mengisi formulir… ({p.karakter:,} karakter diterima)".replace(",", ".")
            if p.karakter else "Claude sedang membaca dokumen…")
    st.info(f"⏳ {fase} — {detik // 60}:{detik % 60:02d}")
    st.caption("Berjalan di server: aman ditinggal. Upload ulang file yang sama untuk memuat hasilnya.")


if kunci_sesi not in st.session_state and (tersimpan := pekerjaan.muat_json(kunci)):
    st.session_state[kunci_sesi] = isian_dari_dict(tersimpan)

berjalan = (p := pekerjaan.status(kunci)) is not None and p.status == "berjalan"
if not berjalan and st.button(
    "Isi ulang dengan Claude" if kunci_sesi in st.session_state else "Isi formulir dengan Claude",
    type="primary",
):
    st.session_state.pop(kunci_sesi, None)
    pekerjaan.hapus_hasil(kunci)
    pekerjaan.bersihkan_lama()
    client = get_client(api_key)
    konteks: dict[str, str] = {}
    for isi in templates.values():
        for ph, k in _konteks(isi).items():
            konteks.setdefault(ph, k)
    effort = "high" if teliti else "medium"
    pekerjaan.mulai(
        kunci,
        lambda progres: isi_formulir_ai(client, baris, konteks, sumber, effort=effort, progres=progres),
        simpan=lambda k, hasil: pekerjaan.simpan_json(k, isian_ke_dict(*hasil)),
    )
    berjalan = True

if berjalan:
    _pantau(kunci)
    st.stop()

if (p := pekerjaan.status(kunci)) is not None and p.status == "gagal" and kunci_sesi not in st.session_state:
    pesan = p.galat
    if "authentication_error" in pesan or "invalid x-api-key" in pesan:
        pesan = "API key tidak valid atau sudah dicabut."
    elif "rate_limit" in pesan or "overloaded" in pesan:
        pesan = "Layanan Claude sedang sibuk. Tunggu sebentar lalu coba lagi."
    elif "prompt is too long" in pesan or "terlalu besar" in pesan:
        pesan = ("Dokumen terlalu besar untuk satu permintaan Claude (batas 1 juta token). Kurangi halaman PDF "
                 "yang tidak perlu, atau upload hanya sheet lembar kerja yang memuat data laporan.")
    elif "credit balance" in pesan:
        pesan = "Saldo kredit API habis. Isi ulang di console.anthropic.com."
    st.error(f"Pengisian gagal: {pesan}")

if kunci_sesi not in st.session_state:
    st.stop()

isian, catatan = st.session_state[kunci_sesi]
isian: dict[str, IsianTerisi]

# -- Tinjau hasil ------------------------------------------------------------
wajib_kosong = [b for b in baris if b.status == WAJIB and b.kunci not in isian]
perlu_cek = [k for k, v in isian.items() if v.keyakinan != "tinggi" or v.catatan]
st.markdown(
    f"**{len(isian)} dari {len(baris)} isian terisi** · ⚠️ {len(perlu_cek)} perlu dicek · "
    f"❌ {len(wajib_kosong)} wajib masih kosong"
)
if catatan:
    st.info(f"**Catatan Claude:** {catatan}")
if wajib_kosong:
    st.warning("Wajib, tidak ditemukan di dokumen: " + ", ".join(f"`{b.kunci}`" for b in wajib_kosong))

tampil = st.radio(
    "Tampilkan", ["Perlu dicek", "Terisi", "Semua"], horizontal=True, key="lembar_tampil",
)
df = pd.DataFrame([{
    "Key": b.kunci,
    "Label": b.label,
    "Status": b.status,
    "Nilai": (v := isian.get(b.kunci)) and v.nilai or "",
    "Sumber": v.sumber if v else "",
    "Lokasi": v.lokasi if v else "",
    "Keyakinan": v.keyakinan if v else "",
    "Catatan": v.catatan if v else "",
} for b in baris])
saring = {
    "Perlu dicek": df["Key"].isin(perlu_cek) | df["Key"].isin([b.kunci for b in wajib_kosong]),
    "Terisi": df["Nilai"] != "",
    "Semua": pd.Series(True, index=df.index),
}[tampil]
kunci_editor = f"editor_{kunci}"
suntingan = st.session_state.setdefault(f"suntingan_{kunci}", {})
tabel = df[saring].assign(Nilai=lambda d: [suntingan.get(k, n) for k, n in zip(d["Key"], d["Nilai"])])
tabel = tabel.astype({"Nilai": "object", "Keyakinan": "object"})   # tabel kosong tetap kolom teks
if tabel.empty:
    st.caption(f"Tidak ada isian pada pilihan *{tampil}*.")
dfe = st.data_editor(
    tabel,
    column_config={
        "Nilai": st.column_config.TextColumn(width="large"),
        "Keyakinan": st.column_config.SelectboxColumn(options=KEYAKINAN_AI),
    },
    disabled=["Key", "Label", "Status", "Sumber", "Lokasi", "Catatan"],
    hide_index=True, width="stretch", key=f"{kunci_editor}_{tampil}",
)
for k, n in zip(dfe["Key"], dfe["Nilai"]):
    n = "" if pd.isna(n) else str(n)
    if n != ((v := isian.get(k)) and v.nilai or ""):
        suntingan[k] = n
    else:
        suntingan.pop(k, None)

final: dict[str, IsianTerisi] = {}
for b in baris:
    v = isian.get(b.kunci)
    nilai = suntingan.get(b.kunci, v.nilai if v else b.nilai)
    if not nilai:
        continue
    if v is None or b.kunci in suntingan:
        asal = "Diisi penilai" if b.kunci in suntingan else ("Profil laporan" if nilai == b.nilai else "")
        final[b.kunci] = IsianTerisi(nilai, asal, "", "", "")
    else:
        final[b.kunci] = v
st.caption(
    f"Isian {OTOMATIS.lower()} dan {DROPDOWN.lower()} boleh tetap kosong. "
    "Nilai yang diedit di tabel ditandai 'Diisi penilai' di kolom Sumber."
)

hasil_xlsx = buat_formulir(baris, f"Lembar kerja {nama_dasar} — diisi Claude, periksa sebelum dipakai", final)
nama_hasil = f"Lembar kerja {nama_dasar} (terisi).xlsx"
k1, k2 = st.columns(2)
k1.download_button("⬇️ Unduh lembar kerja terisi (.xlsx)", hasil_xlsx, file_name=nama_hasil,
                   mime=MIME_XLSX, width="stretch")
if k2.button("Lanjut ke Mode placeholder →", type="primary", width="stretch",
             help="Memakai lembar kerja ini dan template yang sama tanpa upload ulang."):
    st.session_state["lembar_siap"] = (nama_hasil, hasil_xlsx)
    if terpilih and not upload:
        st.session_state["sumber_template"] = "Dari pustaka"
        st.session_state["template_pustaka"] = terpilih
    st.switch_page("halaman/placeholder.py")
