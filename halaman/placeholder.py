"""Mode placeholder: isi {{placeholder}} di template dari Excel (alur lama)."""
import hashlib
import os
import re
import zipfile
from io import BytesIO
from pathlib import Path

import anthropic
import pandas as pd
import streamlit as st

from halaman.komponen_frasa import frasa_aktif
from halaman.komponen_klien import daftar_klien, pilih_klien
from halaman.komponen_tim import daftar_tim, pilih_tim
from report_maker.ai import get_client, review_document_ai
from report_maker.checks import (
    adalah_judul_kolom,
    build_placeholder_check,
    check_value_consistency_table,
    deteksi_baris_awal,
)
from report_maker.isian import (
    KOMPONEN,
    lengkapi_otomatis,
    nilai_contoh,
    periksa_isian,
    rapikan_isian,
    ringkas_bagian,
)
from report_maker.katalog import daftar_template_pustaka, muat_katalog
from report_maker.docx_engine import (
    bandingkan_format,
    highlight_placeholders,
    konteks_placeholder,
    isi_dokumen,
    nama_file_hasil,
    pindai_kondisi,
    placeholders_dari_bytes,
    template_setelah_kondisi,
    ulang_dari_bytes,
)
from report_maker.frasa import isi_frasa, kebutuhan_frasa
from report_maker.kondisi import LaporanKondisi, evaluasi, jumlah_ulang, kunci_syarat
from report_maker.lembar_kerja import (
    KEYAKINAN,
    Pemetaan,
    baca_sel,
    baca_tabel_ulang,
    kebutuhan_kunci,
    pemetaan_dari_json,
    pemetaan_ke_json,
    petakan_dengan_ai,
    terapkan_pemetaan,
)
from report_maker.klien import KUNCI_KLIEN, pecah_nomor
from report_maker.tim import peran_dipakai
from report_maker.pdf import docx_ke_pdf, pdf_tersedia
from report_maker.pemeriksaan import Hasil, kumpulkan_fakta, periksa_lembar_kerja, periksa_logika
from report_maker.penyesuaian import (
    Usulan,
    daftar_paragraf,
    excel_ke_teks,
    terapkan_penyesuaian,
    usulkan_penyesuaian,
    validasi_usulan,
)
from report_maker.terbilang import (
    buat_turunan_gaya,
    format_nilai,
    generate_auto_terbilang,
    kunci_sumber,
    pecah_turunan,
)

MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
# Akhiran gaya teks: {{klien_nama_kapital}} → kunci dasar klien_nama
_GAYA = re.compile(r"_(kapital|judul|kecil|awal|cap)$", re.I)

# =============================================================================
# Cache — dokumen hanya diproses ulang bila template, data, atau F&R berubah
# =============================================================================

@st.cache_data(show_spinner=False, max_entries=20)
def _placeholders(docx_bytes: bytes) -> set[str]:
    return placeholders_dari_bytes(docx_bytes)


@st.cache_data(show_spinner=False, max_entries=50)
def _isi(docx_bytes: bytes, data: dict, pairs: tuple, kondisi: bool = False) -> tuple[bytes, str, list[str]]:
    return isi_dokumen(docx_bytes, data, pairs, kondisi=kondisi)


@st.cache_data(show_spinner=False, max_entries=20)
def _ulang(docx_bytes: bytes) -> set[str]:
    return ulang_dari_bytes(docx_bytes)


@st.cache_data(show_spinner=False, max_entries=20)
def _tabel_ulang(xlsx_bytes: bytes, awalan: frozenset) -> dict[str, str]:
    return baca_tabel_ulang(xlsx_bytes, set(awalan))


@st.cache_data(show_spinner=False, max_entries=20)
def _kondisi(docx_bytes: bytes) -> LaporanKondisi:
    return pindai_kondisi(docx_bytes)


@st.cache_data(show_spinner=False, max_entries=50)
def _template_kondisi(docx_bytes: bytes, data: dict) -> bytes:
    return template_setelah_kondisi(docx_bytes, data)


@st.cache_data(show_spinner=False, max_entries=50)
def _pdf(docx_bytes: bytes) -> bytes:
    return docx_ke_pdf(docx_bytes)


@st.cache_data(show_spinner=False, max_entries=20)
def _paragraf(docx_bytes: bytes) -> dict[int, str]:
    return daftar_paragraf(docx_bytes)


@st.cache_data(show_spinner=False, max_entries=20)
def _excel_teks(xlsx_bytes: bytes) -> str:
    return excel_ke_teks(xlsx_bytes)


@st.cache_data(show_spinner=False, max_entries=10)
def _sel_lembar_kerja(xlsx_bytes: bytes) -> dict[str, str]:
    return baca_sel(xlsx_bytes)


@st.cache_data(show_spinner=False, max_entries=20)
def _konteks(docx_bytes: bytes) -> dict[str, str]:
    return konteks_placeholder(docx_bytes)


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


class _BerkasMemori(BytesIO):
    """Pengganti file upload untuk lembar kerja yang sudah ada di memori."""

    def __init__(self, nama: str, isi: bytes):
        super().__init__(isi)
        self.name = nama


FOLDER_TEMPLATE = Path(__file__).resolve().parent.parent / "pustaka" / "template"
FILE_KATALOG = FOLDER_TEMPLATE.parent / "katalog_template.xlsx"


@st.cache_data(show_spinner=False)
def _nilai_contoh_cache(tanda: tuple) -> dict[str, set[str]]:
    return nilai_contoh(FOLDER_TEMPLATE)


def _nilai_contoh() -> dict[str, set[str]]:
    """Nilai contoh lembar kerja; dibaca ulang bila file contoh bertambah atau berubah."""
    tanda = tuple(sorted((f.name, f.stat().st_mtime_ns, f.stat().st_size)
                         for f in FOLDER_TEMPLATE.glob("Contoh lembar kerja*.xlsx")))
    return _nilai_contoh_cache(tanda)


@st.cache_data(show_spinner=False)
def _katalog(isi: bytes):
    return muat_katalog(isi)


def _template_pustaka():
    """Template baku di pustaka; daftar file dibaca ulang tiap rerun agar ikut perubahan repo."""
    try:
        katalog = _katalog(FILE_KATALOG.read_bytes())
    except Exception:
        katalog = None
    return daftar_template_pustaka(FOLDER_TEMPLATE, katalog)


def _api_key_tersimpan() -> str:
    """API key dari .streamlit/secrets.toml atau variabel lingkungan, bila ada."""
    try:
        key = st.secrets.get("ANTHROPIC_API_KEY", "")
    except Exception:  # secrets.toml tidak ada
        key = ""
    return key or os.environ.get("ANTHROPIC_API_KEY", "")


# =============================================================================
# Streamlit UI — tiga langkah: Upload → Periksa → Unduh
# =============================================================================

# ---------------------------------------------------------------------------
# ① Upload
# ---------------------------------------------------------------------------
st.subheader("① Upload")
col_word, col_excel = st.columns(2)

SUMBER_PUSTAKA = "Dari pustaka"
SUMBER_UPLOAD = "Upload sendiri"
pustaka_tersedia = _template_pustaka()
sumber_template = col_word.radio(
    "Template laporan",
    [SUMBER_PUSTAKA, SUMBER_UPLOAD] if pustaka_tersedia else [SUMBER_UPLOAD],
    horizontal=True,
    key="sumber_template",
    help="**Dari pustaka**: template baku yang tersimpan di aplikasi (`pustaka/template/`) — "
         "tidak perlu upload.  \n**Upload sendiri**: template .docx milik Anda.",
)
templates_masuk: dict[str, bytes] = {}
if sumber_template == SUMBER_PUSTAKA:
    per_label = {t.label: t for t in pustaka_tersedia}
    terpilih = col_word.multiselect(
        "Pilih template",
        list(per_label),
        key="template_pustaka",
        placeholder="Pilih template dari pustaka",
        label_visibility="collapsed",
    )
    for label in terpilih:
        t = per_label[label]
        templates_masuk[t.nama] = t.berkas.read_bytes()
        if t.contoh:
            col_word.download_button(
                f"⬇️ {t.contoh.name}",
                t.contoh.read_bytes(),
                file_name=t.contoh.name,
                key=f"contoh_{t.nama}",
                help="Contoh lembar kerja berdata fiktif — salin, isi sheet Laporan, lalu upload di kanan.",
            )
else:
    for wf in col_word.file_uploader(
        "Template Laporan (.docx)", type=["docx"], accept_multiple_files=True
    ) or []:
        templates_masuk[wf.name] = wf.getvalue()
excel_file = col_excel.file_uploader("Lembar Kerja (.xlsx)", type=["xlsx"])
if excel_file is None and (siap := st.session_state.get("lembar_siap")):
    # Lembar kerja dari halaman "Siapkan lembar kerja" — tanpa unduh & upload ulang
    col_excel.success(f"Memakai **{siap[0]}** dari halaman Siapkan lembar kerja.")
    if col_excel.button("Lepas lembar kerja ini", key="lepas_lembar_siap"):
        st.session_state.pop("lembar_siap", None)
        st.rerun()
    excel_file = _BerkasMemori(*siap)

MODE_PETA = "Baca langsung dari lembar kerja"
MODE_SHEET = "Sheet berisi key | nilai"

sheet_names: list[str] = []
if excel_file:
    try:
        sheet_names = pd.ExcelFile(excel_file, engine="openpyxl").sheet_names
    except Exception as e:
        st.error(f"Gagal membaca Excel: {e}")
        st.stop()
    finally:
        excel_file.seek(0)

mode_data = st.radio(
    "Sumber data",
    [MODE_PETA, MODE_SHEET],
    index=1 if "Laporan" in sheet_names else 0,
    horizontal=True,
    help=(
        "**Baca langsung**: AI mencari sendiri sel yang cocok untuk tiap placeholder "
        "di sheet mana pun (mis. alamat di sheet LK Tanah) — tidak perlu sheet Laporan.  \n"
        "**Sheet key | nilai**: cara lama, satu sheet berisi nama key dan nilainya."
    ),
)

with st.expander("Pengaturan"):
    if mode_data == MODE_PETA:
        st.markdown("**Pemetaan tersimpan** — pakai lagi pemetaan dari laporan sebelumnya.")
        file_pemetaan = st.file_uploader(
            "Pemetaan (.json)", type=["json"], label_visibility="collapsed"
        )
        sheet_name, skiprows = None, None
    else:
        file_pemetaan = None
        st.markdown("**Excel**")
        c1, c2 = st.columns(2)
        if sheet_names:
            sheet_name = c1.selectbox(
                "Sheet",
                sheet_names,
                index=sheet_names.index("Laporan") if "Laporan" in sheet_names else 0,
            )
        else:
            sheet_name = None
            c1.selectbox("Sheet", [], placeholder="Upload Excel dulu", disabled=True)
        skiprows = c2.number_input(
            "Lewati baris pertama",
            min_value=0,
            value=None,
            step=1,
            placeholder="Otomatis",
            help="Kosongkan agar baris awal data dideteksi dari key yang dipakai template.",
        )

    st.markdown("**Nama file hasil**")
    pola_nama = st.text_input(
        "Nama file hasil",
        value="{{nama_file}}_terisi",
        label_visibility="collapsed",
        help=(
            "Boleh memakai key Excel, misalnya `LP_{{nama_debitur}}_{{tgl_laporan}}`. "
            "`{{nama_file}}` = nama template."
        ),
    )

    st.markdown("**Find & Replace** — ganti kata langsung di dokumen, tanpa placeholder.")
    df_fr = st.data_editor(
        pd.DataFrame({"Cari": pd.Series(dtype=str), "Ganti dengan": pd.Series(dtype=str)}),
        num_rows="dynamic",
        width="stretch",
        hide_index=True,
        key="find_replace",
    )
    active_pairs = tuple(
        (str(f), "" if pd.isna(r) else str(r))
        for f, r in zip(df_fr["Cari"], df_fr["Ganti dengan"])
        if not pd.isna(f) and str(f).strip()
    )

    st.markdown("**Claude AI** (opsional) — untuk review dokumen otomatis.")
    api_key = _api_key_tersimpan()
    if api_key:
        st.caption("API key diambil dari secrets / variabel lingkungan `ANTHROPIC_API_KEY`.")
    else:
        api_key = st.text_input(
            "API Key Anthropic",
            key="api_key",
            type="password",
            placeholder="sk-ant-...",
            help="Dapatkan API key di console.anthropic.com. "
                 "Simpan di .streamlit/secrets.toml agar tidak perlu diisi ulang.",
        )
    claude_ready = bool(api_key and api_key.startswith("sk-ant-"))
    if api_key and not claude_ready:
        st.warning("Format API key tidak valid.")

with st.expander("Panduan placeholder"):
    st.markdown(
        "Tulis placeholder sebagai `{{nama}}` di template Word. Pada mode "
        "**Baca langsung dari lembar kerja**, beri nama yang menjelaskan isinya "
        "(mis. `{{alamat_objek}}`, `{{luas_tanah}}`, `{{nilai_pasar}}`) — AI "
        "mencarikan selnya di lembar kerja. Pada mode **Sheet key | nilai**, "
        "nama = isi kolom pertama sheet. "
        "Untuk nominal, tambahkan akhiran agar terbilang dibuat otomatis. "
        "Contoh untuk key `NP_nominal` = 200000000:\n\n"
        "| Placeholder | Hasil |\n|---|---|\n"
        "| `{{NP_nominal}}` | 200.000.000,00 |\n"
        "| `{{NP_nominal_FORMAT}}` | Rp 200.000.000,00 |\n"
        "| `{{NP_nominal_TERBILANG}}` | DUA RATUS JUTA RUPIAH |\n"
        "| `{{NP_nominal_TERBILANG_TITLE}}` | Dua Ratus Juta Rupiah |\n\n"
        "Akhiran `_kalimat_cap` / `_kalimat` juga dikenali, dan angkanya dicari dari "
        "`NP`, `NP_nominal`, `NP_nilai`, atau `NP_angka`: `{{NP_kalimat_cap}}` → "
        "terbilang KAPITAL dari `{{NP_nominal}}`. Terbilang selalu dihitung dari angka."
    )
    st.caption("Key sumber diformat ribuan hanya bila salah satu akhiran dipakai.")

if not (templates_masuk and excel_file):
    st.info(
        "Pilih template dari pustaka (atau upload template Word) dan upload lembar kerja Excel "
        "untuk melanjutkan."
    )
    st.stop()


# ---------------------------------------------------------------------------
# Pindai placeholder template
# ---------------------------------------------------------------------------
template_bytes = templates_masuk
placeholders_per_file: dict[str, list[str]] = {}
for nama, isi in template_bytes.items():
    for ph in _placeholders(isi):
        placeholders_per_file.setdefault(ph, []).append(nama)

# Bagian bersyarat {{#jika …}} dan pustaka frasa {{frasa_…}}: data yang mereka
# butuhkan ikut dicari, walau tidak ditulis langsung sebagai placeholder.
kondisi_per_file = {nama: _kondisi(isi) for nama, isi in template_bytes.items()}
frasa, sumber_frasa, galat_frasa = frasa_aktif()
frasa_dipakai = {ph for ph in placeholders_per_file if ph in frasa}
kunci_tambahan = kebutuhan_frasa(frasa, frasa_dipakai) | {
    k for lap in kondisi_per_file.values() for kd in lap.kondisi for k in kunci_syarat(kd.syarat)
}
ph_efektif = (set(placeholders_per_file) - frasa_dipakai) | kunci_tambahan

st.divider()
st.subheader("② Periksa")

try:
    hasil_lk = _periksa_lk(excel_file.getvalue())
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
    st.caption("Tanpa AI. Perbaiki di Excel, lalu upload ulang.")
    _tampilkan_pemeriksaan(hasil_lk, "Tidak ada error rumus, isian 'xxx', nilai 0, atau tanggal yang tidak seragam.")

# Peringatan dari sumber data (mis. sel kosong) — ditampilkan di Kelengkapan Data
peringatan_data: dict[str, str] = {}

if mode_data == MODE_PETA:
    # -----------------------------------------------------------------------
    # Baca langsung dari lembar kerja: placeholder → sel (dipetakan AI)
    # -----------------------------------------------------------------------
    excel_bytes = excel_file.getvalue()
    try:
        sel = _sel_lembar_kerja(excel_bytes)
    except Exception as e:
        st.error(f"Gagal membaca lembar kerja: {e}")
        st.stop()

    kebutuhan = kebutuhan_kunci(ph_efektif)
    peta: dict[str, Pemetaan] = st.session_state.setdefault("pemetaan", {})
    st.session_state.setdefault("pemetaan_versi", 0)

    # Pemetaan tersimpan di-upload: gabungkan sekali per file
    if file_pemetaan is not None:
        sidik = hashlib.md5(file_pemetaan.getvalue()).hexdigest()
        if st.session_state.get("pemetaan_file") != sidik:
            try:
                peta.update(pemetaan_dari_json(file_pemetaan.getvalue()))
                st.session_state["pemetaan_versi"] += 1
            except ValueError as e:
                st.error(str(e))
            st.session_state["pemetaan_file"] = sidik

    st.caption(
        f"Lembar kerja: {len(sel)} sel berisi di {len({r.rsplit('!', 1)[0] for r in sel})} sheet · "
        f"{len(kebutuhan)} data dibutuhkan template."
    )

    # Tabel pemetaan — bisa dikoreksi; baris dihapus agar dipetakan ulang AI
    kunci_tampil = [k for k in kebutuhan if k in peta]
    peta_edit: dict[str, Pemetaan] = {}
    if kunci_tampil:
        with st.expander("Pemetaan data → sel lembar kerja (bisa dikoreksi)"):
            df_peta = st.data_editor(
                pd.DataFrame({
                    "Key":       kunci_tampil,
                    "Sel":       ["; ".join(peta[k].sel) for k in kunci_tampil],
                    "Pemisah":   [peta[k].pemisah for k in kunci_tampil],
                    "Keyakinan": [peta[k].keyakinan for k in kunci_tampil],
                    "Alasan":    [peta[k].alasan for k in kunci_tampil],
                }),
                column_config={
                    "Sel": st.column_config.TextColumn(
                        help="Format `Nama Sheet!C5`; beberapa sel dipisah `;`"
                    ),
                    "Keyakinan": st.column_config.SelectboxColumn(options=KEYAKINAN),
                },
                disabled=["Key", "Alasan"],
                num_rows="delete",
                hide_index=True,
                width="stretch",
                key=f"editor_pemetaan_{st.session_state['pemetaan_versi']}",
            )
            for _, r in df_peta.iterrows():
                peta_edit[r["Key"]] = Pemetaan(
                    sel=[x.strip() for x in str(r["Sel"] or "").split(";") if x.strip()],
                    pemisah="" if pd.isna(r["Pemisah"]) else str(r["Pemisah"]),
                    keyakinan=str(r["Keyakinan"]),
                    alasan=str(r["Alasan"]),
                )
            c_simpan, c_hapus = st.columns(2)
            if c_hapus.button(
                "Kosongkan pemetaan",
                help="Untuk lembar kerja dengan format lain — semua data dipetakan ulang.",
            ):
                st.session_state["pemetaan"] = {}
                st.session_state.pop("pemetaan_catatan", None)
                st.session_state["pemetaan_versi"] += 1
                st.rerun()
            c_simpan.download_button(
                "Simpan pemetaan (.json)",
                data=pemetaan_ke_json({**peta, **peta_edit}),
                file_name="pemetaan_lembar_kerja.json",
                mime="application/json",
                help="Upload di Pengaturan untuk laporan berikutnya dengan format "
                     "lembar kerja yang sama — tanpa AI, tanpa biaya.",
            )

    belum = [k for k in kebutuhan if k not in peta_edit]
    if belum:
        st.warning(
            f"{len(belum)} data belum dipetakan ke lembar kerja: "
            + ", ".join(f"`{k}`" for k in belum)
        )
        if not claude_ready:
            st.caption(
                "Isi API key di Pengaturan agar AI bisa mencarikan selnya, "
                "atau upload pemetaan tersimpan."
            )
        elif st.button(f"Petakan {len(belum)} data dengan AI", type="primary"):
            konteks: dict[str, str] = {}
            for isi in template_bytes.values():
                for ph, k in _konteks(isi).items():
                    konteks.setdefault(ph, k)
            try:
                with st.spinner("Claude sedang membaca lembar kerja..."):
                    hasil_peta, catatan_peta = petakan_dengan_ai(
                        get_client(api_key), sel, {k: kebutuhan[k] for k in belum}, konteks
                    )
            except (anthropic.APIError, RuntimeError, ValueError) as e:
                st.error(f"Gagal memetakan: {e}")
            else:
                # Simpan koreksi di tabel + hasil AI, lalu tampilkan ulang tabelnya
                st.session_state["pemetaan"] = {**peta, **peta_edit, **hasil_peta}
                st.session_state["pemetaan_catatan"] = catatan_peta
                st.session_state["pemetaan_versi"] += 1
                st.rerun()

    if catatan_peta := st.session_state.get("pemetaan_catatan"):
        st.info(f"**Catatan Claude:** {catatan_peta}")

    data_excel, peringatan_data = terapkan_pemetaan(peta_edit, sel)

else:
    # -----------------------------------------------------------------------
    # Cara lama: satu sheet berisi key | nilai
    # -----------------------------------------------------------------------
    try:
        df_excel = pd.read_excel(
            excel_file, header=None, sheet_name=sheet_name, engine="openpyxl"
        )
    except Exception as e:
        st.error(f"Gagal membaca Excel: {e}")
        st.stop()

    if df_excel.shape[1] < 2:
        st.error(f"Sheet **{sheet_name}** harus punya minimal 2 kolom: key dan nilai.")
        st.stop()

    # Format tanggal/angka sebelum ditampilkan, agar yang terlihat di tabel
    # sama persis dengan yang akan ditempel ke laporan.
    # Kolom nilai diformat dengan konteks key-nya (kode pos/NIB tanpa titik ribuan)
    kunci_baris = df_excel.iloc[:, 0].map(format_nilai)
    kolom_nilai = df_excel.columns[1]
    df_excel[kolom_nilai] = [format_nilai(v, k) for k, v in zip(kunci_baris, df_excel[kolom_nilai])]
    df_excel = df_excel.apply(lambda col: col.map(format_nilai))

    if skiprows is None:
        baris_awal = deteksi_baris_awal(
            df_excel.iloc[:, 0].tolist(),
            df_excel.iloc[:, 1].tolist(),
            ph_efektif,
        )
        sumber_baris = "terdeteksi otomatis"
    else:
        baris_awal = int(skiprows)
        sumber_baris = "diatur manual"
    df_excel = df_excel.iloc[baris_awal:].reset_index(drop=True)

    st.caption(
        f"Data dibaca dari sheet **{sheet_name}** mulai baris ke-{baris_awal + 1} "
        f"({sumber_baris}). Ubah di Pengaturan bila keliru."
    )
    with st.expander("Data Excel (bisa diedit)"):
        df_editable = st.data_editor(df_excel, num_rows="dynamic", width="stretch")

    data_excel = {}
    for _, row in df_editable.iterrows():
        key = format_nilai(row.iloc[0])
        if key and not adalah_judul_kolom(key, format_nilai(row.iloc[1])):
            data_excel[key] = format_nilai(row.iloc[1], key)

# -- Sheet tabel untuk blok berulang ({{#ulang bangunan}}): sheet "Bangunan", satu baris per bangunan --
awalan_tabel = frozenset().union(*(_ulang(isi) for isi in template_bytes.values()))
if tabel_ulang := _tabel_ulang(excel_file.getvalue(), awalan_tabel):
    data_excel = {**tabel_ulang, **data_excel}      # kunci di sheet utama tetap diutamakan
    st.caption("Sheet tabel dibaca: " + ", ".join(
        f"**{a.title()}** ({jumlah_ulang(a, tabel_ulang)} baris)" for a in sorted(awalan_tabel)
        if jumlah_ulang(a, tabel_ulang)))

# -- Data lembar kerja harus benar-benar terbaca: tanpa ini laporan hanya berisi kalimat baku --
dibutuhkan = ph_efektif | {_GAYA.sub("", ph) for ph in ph_efektif} | {
    d for ph in ph_efektif if (d := pecah_turunan(ph)[0])
}
data_cocok = {k for k, v in data_excel.items() if v and k in dibutuhkan}
if not data_cocok:
    if mode_data == MODE_PETA:
        sebab = ("Mode **Baca langsung dari lembar kerja** belum punya pemetaan. Klik **Petakan … data "
                 "dengan AI** di atas, atau pilih *Sumber data* = **Sheet berisi key | nilai** untuk "
                 "lembar kerja dari halaman Siapkan lembar kerja.")
    elif not data_excel:
        sebab = (f"Sheet **{sheet_name}** tidak berisi key dan nilai mulai baris yang dibaca. "
                 "Periksa sheet dan *Lewati baris pertama* di Pengaturan.")
    else:
        contoh_kunci = ", ".join(f"`{k}`" for k in list(data_excel)[:8])
        terisi = sum(1 for v in data_excel.values() if v)
        sebab = (f"{len(data_excel)} key terbaca ({terisi} bernilai), tetapi tidak ada yang dipakai "
                 f"template ini. Key pertama: {contoh_kunci}. Pastikan lembar kerja dibuat untuk "
                 "template yang sama dan kolom Nilai (B) sudah terisi.")
    st.error("**Tidak ada data lembar kerja yang masuk ke laporan.** " + sebab)
else:
    st.caption(f"✅ {len(data_cocok)} data dari lembar kerja dipakai template.")

# -- Klien & proposal: hanya bila template memakai {{klien_*}} / {{nomor_proposal}} dst. --
data_klien: dict[str, str] = {}
if any(_GAYA.sub("", ph) in KUNCI_KLIEN for ph in ph_efektif):
    st.markdown("**Klien & proposal**")
    daftar, ket_daftar = daftar_klien()
    if daftar:
        _, data_klien = pilih_klien(daftar, "placeholder")
    elif ket_daftar:
        st.warning(ket_daftar)
    else:
        st.caption("Template memakai data klien. Muat daftar proposal di **Pustaka template → "
                   "Data klien** agar klien dan proposal bisa dipilih dari dropdown.")

# -- Tim penilai: satu dropdown per peran yang dipakai template ({{reviewer_nama}} …) --
data_tim: dict[str, str] = {}
if peran := peran_dipakai(ph_efektif):
    st.markdown("**Tim penilai**")
    tim, ket_tim = daftar_tim()
    if tim:
        inisial = pecah_nomor(data_klien.get("nomor_proposal", "") or data_excel.get("nomor_proposal", ""))["inisial"]
        data_tim = pilih_tim(tim, peran, "placeholder", inisial)
    elif ket_tim:
        st.warning(ket_tim)
    else:
        st.caption("Template memakai data tim penilai. Muat master tim di **Pustaka template → "
                   "Tim penilai** agar anggota bisa dipilih dari dropdown.")

# Nilai Excel yang terisi tetap diutamakan; daftar proposal & master tim mengisi yang kosong
isi_klien = {k: v for k, v in data_klien.items() if not data_excel.get(k)}
isi_tim = {k: v for k, v in data_tim.items() if not data_excel.get(k)}
data_sumber = {**data_excel, **isi_klien, **isi_tim}

# Data turunan dihitung dari data dasar (hanya bila kosong): angka ribuan, rincian resume,
# jumlah sertifikat, tanggal inspeksi, … — agar tidak diketik dua kali dan tidak bertentangan.
data_sumber.update({k: t.nilai for k, t in rapikan_isian(data_sumber).items()})
isi_otomatis = lengkapi_otomatis(data_sumber, dibutuhkan, format_spi="nilai_likuidasi_ribuan" in dibutuhkan)
data_sumber.update({k: t.nilai for k, t in isi_otomatis.items()})

# Placeholder di blok berulang dipindai sebagai salinan pertama (bangunan1_…): salinan lain ikut dibuatkan turunan
ph_turunan = set(ph_efektif)
for a in awalan_tabel:
    pola_1 = re.compile(rf"{a}1_(.+)")
    ph_turunan |= {f"{a}{i}_{m.group(1)}" for ph in ph_efektif if (m := pola_1.fullmatch(ph))
                   for i in range(2, jumlah_ulang(a, data_sumber) + 1)}
# Buat terbilang otomatis dari akhiran nama placeholder
auto_tb, peringatan_tb = generate_auto_terbilang(data_sumber, ph_turunan)
# Gaya teks dari kunci dasar: {{alamat_kapital}}, {{jenis_aset_judul}}, {{zonasi_kecil}}
gaya_tb = buat_turunan_gaya({**data_sumber, **auto_tb}, ph_turunan)
data_dict = {**data_sumber, **auto_tb, **gaya_tb}

# Frasa baku: dipilih menurut syarat dari data di atas. Nilai Excel tetap diutamakan.
hasil_frasa = isi_frasa(frasa, {k for k in frasa_dipakai if not data_excel.get(k)}, data_dict)
data_dict.update(hasil_frasa.nilai)
for k in hasil_frasa.tidak_cocok:
    peringatan_tb[k] = "Tidak ada baris frasa yang syaratnya terpenuhi — tambahkan baris bawaan"

# Peringatan sel/key berlaku juga untuk placeholder turunannya ({{X_TERBILANG}})
for ph in placeholders_per_file:
    sumber = kunci_sumber(d, data_sumber) if (d := pecah_turunan(ph)[0]) else ph
    if sumber in peringatan_data and ph not in peringatan_tb:
        peringatan_tb[ph] = peringatan_data[sumber]

# -- Kelengkapan data: placeholder template vs Excel --
st.markdown("**Kelengkapan Data**")
# Nilai kosong tidak ditulis: placeholdernya dibiarkan agar tetap terlihat & diperingatkan
# Frasa yang sengaja "(kosong)" tetap ditulis agar placeholdernya hilang.
data_isi = {k: v for k, v in data_dict.items() if v != "" or k in hasil_frasa.nilai}

asal_otomatis = {
    ph: kunci_sumber(d, data_sumber)
    for ph in auto_tb if (d := pecah_turunan(ph)[0])
}
asal_otomatis.update({ph: _GAYA.sub("", ph) for ph in gaya_tb})
# Placeholder di dalam frasa terpilih ikut diperiksa, dengan keterangan frasanya
ph_cek = dict(placeholders_per_file)
for k, isi_ph in hasil_frasa.placeholder.items():
    for ph in isi_ph:
        ph_cek.setdefault(ph, []).append(f"via {{{{{k}}}}}")
# Placeholder yang hanya ada di bagian {{#jika}} yang dibuang tidak perlu diisi
ph_terpakai: set[str] = set().union(*(_placeholders(_template_kondisi(isi, data_isi)) for isi in template_bytes.values()))
ph_terpakai |= {ph for k in ph_terpakai for ph in hasil_frasa.placeholder.get(k, ())}
dibuang = {ph: "Bagian bersyaratnya dibuang" for ph in ph_cek
           if ph not in ph_terpakai and not data_dict.get(ph)}
check_df = build_placeholder_check(
    ph_cek, data_excel, data_dict, peringatan_tb, asal_otomatis,
    sumber_lain={k: "Dari daftar proposal" for k in isi_klien}
    | {k: "Dari master tim" for k in isi_tim}
    | {k: f"Otomatis — {t.asal}" for k, t in isi_otomatis.items()}
    | hasil_frasa.keterangan | dibuang,
)
if galat_frasa:
    st.warning(galat_frasa)
elif frasa_dipakai:
    st.caption(f"Frasa baku dari {sumber_frasa} — atur di **Pustaka template → Frasa**.")
if check_df.empty:
    st.info("Tidak ada placeholder {{...}} di template.")
else:
    jumlah_masalah = (~check_df["Status"].str.startswith("✅")).sum()
    if jumlah_masalah:
        st.warning(f"{jumlah_masalah} dari {len(check_df)} placeholder perlu diperiksa.")
    else:
        st.success(f"Semua {len(check_df)} placeholder terisi.")
    st.dataframe(check_df, width="stretch", hide_index=True)

# -- Bagian bersyarat: mana yang dipakai / dibuang, dengan data yang sama --
baris_kondisi, galat_kondisi = [], []
for nama, lap in kondisi_per_file.items():
    galat_kondisi += [f"**{nama}**: {g}" for g in lap.galat]
    for kd in lap.kondisi:
        hasil = evaluasi(kd.syarat, data_isi) != kd.negasi
        baris_kondisi.append({
            "Syarat": kd.label,
            "Jenis": kd.jenis,
            "Data": "; ".join(f"{k} = {data_isi.get(k, '') or '(kosong)'}" for k in kunci_syarat(kd.syarat)),
            "Hasil": "✅ dipakai" if hasil else "✂️ dibuang (atau bagian {{#lain}})",
            "Dokumen": nama,
        })
if baris_kondisi or galat_kondisi:
    with st.expander(
        f"Bagian bersyarat — {len(baris_kondisi)} syarat"
        + (f", ❌ {len(galat_kondisi)} kesalahan penulisan" if galat_kondisi else ""),
        expanded=bool(galat_kondisi),
    ):
        for g in galat_kondisi:
            st.error(g)
        st.caption("Data yang tidak ada dianggap kosong. Angka nol, '-', dan 'tidak' juga dianggap kosong.")
        if baris_kondisi:
            st.dataframe(pd.DataFrame(baris_kondisi), hide_index=True, width="stretch")

# -- Pemeriksaan isian: data contoh tertinggal, isian penentu, angka, penulisan --
syarat_template = {kd.syarat for lap in kondisi_per_file.values() for kd in lap.kondisi}
teks_template = "\n".join(t for isi in template_bytes.values() for t in _paragraf(isi).values())
hasil_isian = periksa_isian(data_isi, data_excel, teks_template, syarat_template, _nilai_contoh())
masalah_umum: list[str] = []
jumlah_error_isian = sum(h.tingkat == "error" for h in hasil_isian)
if hasil_isian:
    with st.expander(
        f"Pemeriksaan isian — ⚠️ {len(hasil_isian)} hal perlu diperiksa", expanded=True,
    ):
        _tampilkan_pemeriksaan(hasil_isian, "")
    masalah_umum += [h.judul for h in hasil_isian if h.tingkat == "error"]
else:
    st.success("Pemeriksaan isian lolos: tidak ada data contoh tertinggal, angka saling cocok, "
               "dan isian penentu laporan dikenali.")

# -- Bagian laporan yang muncul / tidak muncul: dikonfirmasi user --
bagian_muncul, bagian_tidak = ringkas_bagian(data_isi, syarat_template)
if bagian_muncul or bagian_tidak:
    with st.expander(
        f"Bagian laporan — {len(bagian_muncul)} muncul, {len(bagian_tidak)} tidak muncul",
        expanded=bool(bagian_tidak),
    ):
        k1, k2 = st.columns(2)
        k1.markdown("**✅ Muncul**\n" + "".join(f"\n- {b}" for b in bagian_muncul))
        k2.markdown("**✂️ Tidak muncul**\n" + "".join(f"\n- {b}" for b in bagian_tidak))
        st.caption("Bagian muncul bila datanya terisi. Isi data yang bersangkutan bila sebuah "
                   "bagian seharusnya ada.")
        if bagian_tidak and not st.checkbox(
            "Bagian yang tidak muncul memang tidak diperlukan untuk penugasan ini.",
            key="konfirmasi_bagian",
        ):
            masalah_umum.append("bagian laporan yang tidak muncul belum dikonfirmasi (② Periksa)")

dipakai = set(placeholders_per_file) | ph_efektif | {_GAYA.sub("", ph) for ph in ph_efektif} | {
    kunci_sumber(d, data_excel) for ph in ph_efektif if (d := pecah_turunan(ph)[0])
} | {f"{a}_{k}" for a in ("np", "nl") for k, _, _ in KOMPONEN} | {"diskon_likuidasi"}
tidak_dipakai = sorted(set(data_excel) - dipakai)
if tidak_dipakai:
    st.caption(
        f"{len(tidak_dipakai)} key Excel tidak dipakai di template: "
        + ", ".join(f"`{k}`" for k in tidak_dipakai)
    )

# -- Per dokumen: placeholder tersisa, konsistensi nominal, preview, review AI --
processed_files: list[tuple[str, bytes]] = []
masalah_per_file: dict[str, list[str]] = {}

tabs = st.tabs(list(template_bytes))
for tab, (nama_template, isi_template) in zip(tabs, template_bytes.items()):
    output_bytes, raw_text, remaining = _isi(isi_template, data_isi, active_pairs, True)
    consistency_df = check_value_consistency_table(raw_text)
    salah_nominal = consistency_df["Status"].str.startswith("❌").sum()

    masalah = []
    if remaining:
        masalah.append(f"{len(remaining)} placeholder belum terganti")
    if salah_nominal:
        masalah.append(f"{salah_nominal} nominal tidak sesuai terbilang")
    masalah_per_file[nama_template] = masalah

    with tab:
        if remaining:
            st.error(
                f"**{len(remaining)} placeholder belum terganti:** "
                + ", ".join(f"`{{{{{p}}}}}`" for p in remaining)
            )

        if not consistency_df.empty:
            st.markdown("**Nominal vs Terbilang**")
            if salah_nominal:
                st.warning("Terdapat ketidaksesuaian nominal — periksa sebelum diunduh.")
            else:
                st.success("Semua nominal sesuai dengan terbilangnya.")
            st.dataframe(consistency_df, width="stretch", hide_index=True)

        if not masalah and consistency_df.empty:
            st.success("Tidak ada masalah ditemukan.")

        with st.expander("Preview isi dokumen"):
            st.text_area(
                "Isi Dokumen Terisi (Placeholder ditandai):",
                value=highlight_placeholders(raw_text),
                height=400,
                # Kunci ikut isi: widget berkunci tetap mengabaikan value baru
                key=f"{nama_template}_preview_{hashlib.md5(raw_text.encode()).hexdigest()}",
                disabled=True,
                label_visibility="collapsed",
            )

        # -- Satu tombol review AI (termasuk konteks Find & Replace) --
        # Hasil disimpan per isi dokumen, jadi review lama tidak tampil
        # setelah data atau Find & Replace diubah.
        review_key = "review_" + hashlib.md5(
            (raw_text + repr(active_pairs)).encode()
        ).hexdigest()
        if claude_ready:
            if st.button("Periksa dengan AI", key=nama_template + "_ai_btn"):
                with st.spinner("Claude sedang mereview dokumen..."):
                    st.session_state[review_key] = review_document_ai(
                        raw_text, get_client(api_key), list(active_pairs)
                    )
            if review_key in st.session_state:
                st.markdown(st.session_state[review_key])
        else:
            st.caption("Isi API key di Pengaturan untuk review dokumen dengan AI.")

    processed_files.append((nama_template, output_bytes))


# ---------------------------------------------------------------------------
# ③ Sesuaikan dengan AI — tanpa placeholder, dari dokumen sumber
# ---------------------------------------------------------------------------
st.divider()
st.subheader("③ Sesuaikan dengan AI")
st.caption(
    "Opsional. Claude membandingkan laporan dengan sertifikat (PDF) dan lembar kerja "
    "(Excel), lalu mengusulkan perubahan kalimat yang tidak sesuai — tanpa placeholder. "
    "Tidak ada yang diubah sebelum Anda setujui."
)

BATAS_PDF_MB = 30  # batas satu permintaan API 32 MB, sisakan ruang untuk teks

if not claude_ready:
    st.caption("Isi API key di Pengaturan untuk memakai fitur ini.")
else:
    sumber_files = st.file_uploader(
        "Dokumen sumber (PDF sertifikat, Excel lembar kerja)",
        type=["pdf", "xlsx"],
        accept_multiple_files=True,
        key="dokumen_sumber",
    )
    pdfs = [(f.name, f.getvalue()) for f in sumber_files if f.name.lower().endswith(".pdf")]
    excels = [
        (f.name, _excel_teks(f.getvalue()))
        for f in sumber_files if f.name.lower().endswith(".xlsx")
    ]
    ukuran_pdf_mb = sum(len(isi) for _, isi in pdfs) / 1_000_000
    sidik_sumber = hashlib.md5(
        b"".join(f.name.encode() + f.getvalue() for f in sumber_files)
    ).hexdigest()

    if not sumber_files:
        st.info("Upload dokumen sumber untuk mulai.")
    elif ukuran_pdf_mb > BATAS_PDF_MB:
        st.error(
            f"Total PDF {ukuran_pdf_mb:.1f} MB melebihi batas {BATAS_PDF_MB} MB. "
            "Kurangi jumlah file atau perkecil ukuran scan."
        )
    else:
        tabs_ai = st.tabs([nama for nama, _ in processed_files])
        for idx, (tab, (nama_template, output_bytes)) in enumerate(zip(tabs_ai, processed_files)):
            paragraf = _paragraf(output_bytes)
            kunci = hashlib.md5(output_bytes + sidik_sumber.encode()).hexdigest()
            kunci_usulan = f"usulan_{kunci}"

            with tab:
                st.caption(
                    f"{len(paragraf)} paragraf laporan · {len(pdfs)} PDF · "
                    f"{len(excels)} Excel"
                )
                if st.button("Cari ketidaksesuaian", key=f"cari_{kunci}", type="primary"):
                    try:
                        with st.spinner("Claude sedang membaca dokumen sumber dan laporan..."):
                            usulan, catatan = usulkan_penyesuaian(
                                get_client(api_key), paragraf, pdfs, excels
                            )
                        st.session_state[kunci_usulan] = (
                            *validasi_usulan(paragraf, usulan), catatan
                        )
                    except (anthropic.APIError, RuntimeError, ValueError) as e:
                        st.error(f"Gagal mendapatkan usulan: {e}")

                if kunci_usulan not in st.session_state:
                    continue
                valid, tidak_valid, catatan = st.session_state[kunci_usulan]

                if catatan:
                    st.info(f"**Catatan Claude:** {catatan}")
                if not valid:
                    st.success("Tidak ada ketidaksesuaian yang ditemukan.")
                    continue

                st.markdown(
                    f"**{len(valid)} usulan perubahan** — hapus centang untuk menolak, "
                    "atau ubah kolom *Usulan baru* sebelum diterapkan."
                )
                df_usulan = st.data_editor(
                    pd.DataFrame({
                        "Terapkan":       [True] * len(valid),
                        "Paragraf":       [u.paragraf for u in valid],
                        "Kalimat lama":   [u.teks_lama for u in valid],
                        "Usulan baru":    [u.teks_baru for u in valid],
                        "Alasan":         [u.alasan for u in valid],
                        "Sumber":         [u.sumber for u in valid],
                        "Kutipan sumber": [u.kutipan_sumber for u in valid],
                    }),
                    disabled=["Paragraf", "Kalimat lama", "Alasan", "Sumber", "Kutipan sumber"],
                    hide_index=True,
                    width="stretch",
                    key=f"editor_{kunci}",
                )
                if tidak_valid:
                    with st.expander(f"{len(tidak_valid)} usulan tidak dapat diterapkan"):
                        for u, alasan in tidak_valid:
                            st.markdown(f"- [{u.paragraf}] “{u.teks_lama}” → “{u.teks_baru}” — *{alasan}*")

                disetujui = [
                    Usulan(
                        paragraf=u.paragraf, teks_lama=u.teks_lama,
                        teks_baru="" if pd.isna(baru) else str(baru),
                        alasan=u.alasan, sumber=u.sumber, kutipan_sumber=u.kutipan_sumber,
                    )
                    for u, pakai, baru in zip(valid, df_usulan["Terapkan"], df_usulan["Usulan baru"])
                    if pakai
                ]
                if not disetujui:
                    continue

                # Usulan yang disetujui langsung dipakai untuk file unduhan,
                # lalu dokumen hasilnya diperiksa ulang.
                hasil_ai, jumlah = terapkan_penyesuaian(output_bytes, disetujui)
                processed_files[idx] = (nama_template, hasil_ai)
                _, teks_ai, sisa_ai = _isi(hasil_ai, {}, ())
                salah_ai = check_value_consistency_table(teks_ai)["Status"].str.startswith("❌").sum()
                masalah = []
                if sisa_ai:
                    masalah.append(f"{len(sisa_ai)} placeholder belum terganti")
                if salah_ai:
                    masalah.append(f"{salah_ai} nominal tidak sesuai terbilang")
                masalah_per_file[nama_template] = masalah

                st.success(f"{len(disetujui)} usulan disetujui ({jumlah} penggantian) — ikut di file unduhan.")
                if salah_ai:
                    st.warning("Setelah perubahan, masih ada nominal yang tidak sesuai terbilang.")


# ---------------------------------------------------------------------------
# ④ Unduh
# ---------------------------------------------------------------------------
st.divider()
st.subheader("④ Unduh")

# Kewajaran nilai: likuidasi vs pasar & tarif, komponen = total, urutan tanggal
hasil_logika = periksa_logika(kumpulkan_fakta(data_isi))
if hasil_logika:
    jumlah_peringatan = sum(h.tingkat != "ok" for h in hasil_logika)
    with st.expander(
        "Pemeriksaan logika nilai — " + (
            f"⚠️ {jumlah_peringatan} hal perlu diperiksa" if jumlah_peringatan else "✅ wajar"
        ),
        expanded=bool(jumlah_peringatan),
    ):
        _tampilkan_pemeriksaan(hasil_logika, "Semua pemeriksaan lolos:")

ada_masalah = {nama: m for nama, m in masalah_per_file.items() if m}
if not data_cocok:
    masalah_umum.insert(0, "**tidak ada data lembar kerja yang terbaca** — unduhan diblokir (lihat ② Periksa)")
if ada_masalah or masalah_umum:
    st.warning(
        "Masih ada yang perlu diperiksa:\n"
        + "".join(f"\n- {m}" for m in masalah_umum)
        + "".join(f"\n- **{nama}**: {', '.join(m)}" for nama, m in ada_masalah.items())
    )
    boleh_unduh = st.checkbox("Saya sudah memeriksa dan tetap ingin mengunduh.", disabled=not data_cocok)
else:
    st.success("Semua dokumen siap diunduh.")
    boleh_unduh = True

# Bukti format tidak berubah: hanya isi teks yang boleh berbeda dari template
format_berubah = {
    nama: bagian for nama, isi in processed_files
    if (bagian := bandingkan_format(_template_kondisi(template_bytes[nama], data_isi), isi))
}
if format_berubah:
    st.error(
        "Format berubah di luar isi teks — jangan kirim sebelum diperiksa:\n"
        + "\n".join(f"- **{n}**: {', '.join(b)}" for n, b in format_berubah.items())
    )
else:
    st.caption("✅ Format template utuh — diverifikasi: hanya isi teks yang berubah.")

if pdf_tersedia():
    sertakan_pdf = st.toggle("Sertakan PDF", disabled=not boleh_unduh)
else:
    sertakan_pdf = False
    st.caption("Ekspor PDF butuh LibreOffice di server — lihat README.")

# Nama file hasil dari pola; tambahkan nomor bila ada yang kembar
hasil: list[tuple[str, bytes]] = []
dipakai_nama: set[str] = set()
for nama_template, output_bytes in processed_files:
    dasar = nama_file_hasil(pola_nama, nama_template, data_dict)
    nama, n = dasar, 2
    while nama in dipakai_nama:
        nama, n = f"{dasar} ({n})", n + 1
    dipakai_nama.add(nama)
    hasil.append((nama, output_bytes))

pdfs: dict[str, bytes] = {}
if sertakan_pdf and boleh_unduh:
    try:
        with st.spinner("Membuat PDF..."):
            pdfs = {nama: _pdf(isi) for nama, isi in hasil}
    except Exception as e:
        st.error(str(e))

if len(hasil) == 1:
    nama, isi = hasil[0]
    c1, c2, _ = st.columns([1, 1, 3])
    c1.download_button(
        "Unduh Word (.docx)",
        data=isi,
        file_name=f"{nama}.docx",
        mime=MIME_DOCX,
        type="primary",
        disabled=not boleh_unduh,
        width="stretch",
    )
    if nama in pdfs:
        c2.download_button(
            "Unduh PDF",
            data=pdfs[nama],
            file_name=f"{nama}.pdf",
            mime="application/pdf",
            width="stretch",
        )
else:
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zipf:
        for nama, isi in hasil:
            zipf.writestr(f"{nama}.docx", isi)
            if nama in pdfs:
                zipf.writestr(f"{nama}.pdf", pdfs[nama])
    st.download_button(
        f"Unduh Semua Dokumen (.zip, {len(hasil)} file)",
        data=zip_buffer.getvalue(),
        file_name="Laporan_terisi.zip",
        mime="application/zip",
        type="primary",
        disabled=not boleh_unduh,
    )
