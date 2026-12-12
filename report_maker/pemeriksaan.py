"""
Pemeriksaan tanpa AI (tanpa biaya):

1. periksa_lembar_kerja — kesiapan Excel sebelum analisis: error rumus, rumus
   yang belum pernah dihitung, isian sementara "xxx", nilai hasil penilaian
   yang masih 0, dan tanggal penilaian yang tidak seragam antar-sheet.
2. periksa_logika — kewajaran isi laporan: nilai likuidasi vs nilai pasar &
   tarif likuidasi, jumlah komponen = total, urutan tanggal.
"""
import datetime
import re
from dataclasses import dataclass, field
from io import BytesIO

import openpyxl

from .terbilang import _BULAN, NILAI_ERROR_EXCEL, format_nilai, format_ribuan, parse_angka

BATAS_CONTOH = 8   # jumlah lokasi yang ditampilkan per temuan


@dataclass
class Hasil:
    tingkat: str                 # "error" | "peringatan" | "ok"
    judul: str
    rincian: list[str] = field(default_factory=list)


def _norm(teks: str) -> str:
    return " ".join(re.sub(r"[^0-9a-z]+", " ", str(teks).lower()).split())


def _ringkas(lokasi: list[str]) -> list[str]:
    if len(lokasi) <= BATAS_CONTOH:
        return lokasi
    return lokasi[:BATAS_CONTOH] + [f"… dan {len(lokasi) - BATAS_CONTOH} lainnya"]


# =============================================================================
# Tanggal Indonesia
# =============================================================================

_BULAN_KE_ANGKA = {b.lower(): i for i, b in enumerate(_BULAN, start=1)}
_BULAN_KE_ANGKA.update({b.lower()[:3]: i for i, b in enumerate(_BULAN, start=1)})
_BULAN_KE_ANGKA.update({"agt": 8, "agu": 8, "nop": 11, "pebruari": 2, "nopember": 11})


def parse_tanggal(nilai) -> datetime.date | None:
    """'6 Oktober 2025', '28/10/2026', '2026-10-28', datetime → date; selain itu None."""
    if isinstance(nilai, datetime.datetime):
        return nilai.date()
    if isinstance(nilai, datetime.date):
        return nilai
    teks = str(nilai).strip()
    if m := re.fullmatch(r"(\d{1,2})\s+([A-Za-z]+)\.?\s+(\d{4})", teks):
        bulan = _BULAN_KE_ANGKA.get(m.group(2).lower())
        if bulan:
            try:
                return datetime.date(int(m.group(3)), bulan, int(m.group(1)))
            except ValueError:
                return None
    for pola in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.datetime.strptime(teks.split(" ")[0], pola).date()
        except ValueError:
            continue
    return None


# =============================================================================
# 1. Pemeriksaan lembar kerja
# =============================================================================

_LABEL_NILAI_HASIL = re.compile(r"\b(nilai pasar|nilai likuidasi|market value|liquidation value)\b")
_LABEL_TGL_PENILAIAN = re.compile(r"\b(tanggal|tgl)\s*(penilaian|cut off)\b|\bcut off date\b")


def _label_kiri(baris: dict[int, object], kolom: int) -> str:
    """Teks label terdekat di sebelah kiri sel pada baris yang sama."""
    for k in range(kolom - 1, 0, -1):
        v = baris.get(k)
        if isinstance(v, str) and v.strip() and parse_angka(v) is None:
            return v.strip()
    return ""


def periksa_lembar_kerja(xlsx_bytes: bytes) -> list[Hasil]:
    """Daftar temuan pada lembar kerja; kosong bila tidak ada masalah."""
    nilai_wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=True)
    rumus_wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=False)

    error_rumus, belum_dihitung, isian_x, nilai_nol = [], [], [], []
    tgl_penilaian: dict[datetime.date, list[str]] = {}

    for ws in nilai_wb.worksheets:
        ws_rumus = rumus_wb[ws.title]
        grid: dict[int, dict[int, object]] = {}
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    grid.setdefault(cell.row, {})[cell.column] = cell.value
        # Kolom contoh / petunjuk (mis. "Contoh isian" di formulir lembar kerja) bukan data
        bukan_data = {
            c for c, v in grid.get(1, {}).items()
            if isinstance(v, str) and re.match(r"(contoh|petunjuk|catatan)", _norm(v))
        }
        for baris in grid.values():
            for c in bukan_data:
                baris.pop(c, None)

        for r, baris in grid.items():
            for c, v in baris.items():
                ref = f"{ws.title}!{openpyxl.utils.get_column_letter(c)}{r}"
                teks = str(v).strip()
                if teks.upper() in NILAI_ERROR_EXCEL:
                    error_rumus.append(f"{ref}: {teks}")
                elif re.fullmatch(r"x{3,}", teks, re.IGNORECASE):
                    label = _label_kiri(baris, c)
                    isian_x.append(f"{ref}" + (f" ({label})" if label else ""))
                elif isinstance(v, (int, float)) and not isinstance(v, bool) and v == 0:
                    label = _label_kiri(baris, c)
                    if _LABEL_NILAI_HASIL.search(_norm(label)):
                        nilai_nol.append(f"{ref} ({label})")

            # Tanggal penilaian: sel bertanggal pertama di kanan label "tanggal penilaian".
            # Satu tanggal per baris: label kedua di baris yang sama (mis. key dan
            # labelnya di formulir) tidak menambah tanggal lain.
            for c in sorted(baris):
                v = baris[c]
                if isinstance(v, str) and _LABEL_TGL_PENILAIAN.search(_norm(v)):
                    c2 = next((k for k in sorted(baris) if k > c and parse_tanggal(baris[k]) is not None), None)
                    if c2 is not None:
                        ref = f"{ws.title}!{openpyxl.utils.get_column_letter(c2)}{r}"
                        tgl_penilaian.setdefault(parse_tanggal(baris[c2]), []).append(ref)
                    break

        # Rumus tanpa nilai tersimpan: file belum pernah dihitung/simpan di Excel
        for row in ws_rumus.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("=") \
                        and ws.cell(cell.row, cell.column).value is None:
                    belum_dihitung.append(f"{ws.title}!{cell.coordinate}")

    hasil: list[Hasil] = []
    if error_rumus:
        hasil.append(Hasil(
            "error",
            f"{len(error_rumus)} sel berisi error rumus Excel (mis. fungsi/makro tidak tersedia)",
            _ringkas(error_rumus),
        ))
    if belum_dihitung:
        hasil.append(Hasil(
            "error",
            f"{len(belum_dihitung)} sel rumus belum punya hasil — buka file di Excel, "
            "tekan Ctrl+Alt+F9, lalu simpan",
            _ringkas(belum_dihitung),
        ))
    if nilai_nol:
        hasil.append(Hasil(
            "error",
            "Nilai pasar/likuidasi masih 0 — perhitungan belum selesai?",
            _ringkas(nilai_nol),
        ))
    if isian_x:
        hasil.append(Hasil("peringatan", f"{len(isian_x)} isian masih 'xxx'", _ringkas(isian_x)))
    if len(tgl_penilaian) > 1:
        hasil.append(Hasil(
            "peringatan",
            "Tanggal penilaian berbeda antar-sheet",
            [f"{format_nilai(t)}: {', '.join(_ringkas(refs))}" for t, refs in sorted(tgl_penilaian.items())],
        ))
    return hasil


# =============================================================================
# 3. Pemeriksaan logika nilai
# =============================================================================

# Nama data (key placeholder atau nama temuan) → fakta baku. Dicocokkan setelah
# dinormalkan: huruf kecil, selain huruf/angka jadi spasi.
_POLA_FAKTA = {
    "nilai_pasar":      r"(np|nilai pasar)( nominal)?",
    "nilai_likuidasi":  r"(nl|nilai likuidasi)( nominal)?",
    "np_tanah":         r"(np|nilai pasar) (tnh|tanah)",
    "np_bangunan":      r"(np|nilai pasar) (bgn|bangunan)",
    "np_sarana":        r"(np|nilai pasar) (srn|sarana|sarana pelengkap)",
    "np_total":         r"(np|nilai pasar) (aset|total)",
    "nl_tanah":         r"(nl|nilai likuidasi) (tnh|tanah)",
    "nl_bangunan":      r"(nl|nilai likuidasi) (bgn|bangunan)",
    "nl_sarana":        r"(nl|nilai likuidasi) (srn|sarana|sarana pelengkap)",
    "nl_total":         r"(nl|nilai likuidasi) (aset|total)",
    "tarif_likuidasi":  r"(tarif|diskon|discount|potongan)( nilai)? likuidasi|likuidasi (tarif|diskon)",
    "tgl_proposal":     r"(tanggal|tgl) (proposal|penawaran)",
    "tgl_inspeksi":     r"(tanggal|tgl) (inspeksi|survei|survey|peninjauan)",
    "tgl_penilaian":    r"(tanggal|tgl) penilaian",
    "tgl_laporan":      r"(tanggal|tgl) laporan",
}


def kumpulkan_fakta(data: dict[str, str]) -> dict[str, str]:
    """{nama data: nilai} → {fakta baku: nilai}, mis. 'NP_nominal' → 'nilai_pasar'."""
    fakta: dict[str, str] = {}
    for nama, nilai in data.items():
        if not str(nilai).strip():
            continue
        n = _norm(nama)
        for kunci, pola in _POLA_FAKTA.items():
            if kunci not in fakta and re.fullmatch(pola, n):
                fakta[kunci] = str(nilai)
                break
    return fakta


def _rp(n: float) -> str:
    return format_ribuan(round(n))


def periksa_logika(fakta: dict[str, str]) -> list[Hasil]:
    """Pemeriksaan kewajaran; tiap hasil 'ok' atau 'peringatan'. Fakta yang tidak ada dilewati."""
    angka = {k: parse_angka(v) for k, v in fakta.items() if not k.startswith("tgl_")}
    tgl = {k: parse_tanggal(v) for k, v in fakta.items() if k.startswith("tgl_")}
    hasil: list[Hasil] = []

    np_, nl = angka.get("nilai_pasar"), angka.get("nilai_likuidasi")
    if np_ and nl:
        if nl > np_:
            hasil.append(Hasil("peringatan", "Nilai likuidasi lebih besar dari nilai pasar",
                               [f"Pasar {_rp(np_)} · likuidasi {_rp(nl)}"]))
        tarif = angka.get("tarif_likuidasi")
        if tarif is not None:
            t = tarif / 100 if tarif > 1 else tarif
            harap = np_ * (1 - t)
            if abs(nl - harap) > max(1000, 0.005 * np_):
                hasil.append(Hasil(
                    "peringatan",
                    f"Nilai likuidasi tidak sama dengan nilai pasar × (1 − {fakta['tarif_likuidasi']})",
                    [f"Seharusnya ± {_rp(harap)}, tertulis {_rp(nl)}"],
                ))
            else:
                hasil.append(Hasil("ok", f"Nilai likuidasi = nilai pasar × (1 − {fakta['tarif_likuidasi']})"))
        elif nl <= np_:
            hasil.append(Hasil("ok", f"Nilai likuidasi ≤ nilai pasar ({nl / np_:.0%} dari nilai pasar)"))

    # Komponen (tanah + bangunan + sarana) = total resume, dan total resume = nominal
    for awal, nama, nominal in (("np", "pasar", np_), ("nl", "likuidasi", nl)):
        komponen = [angka.get(f"{awal}_{k}") for k in ("tanah", "bangunan", "sarana")]
        komponen = [k for k in komponen if k is not None]
        total = angka.get(f"{awal}_total")
        if komponen and total is not None:
            jumlah = sum(komponen)
            if abs(jumlah - total) > 1:
                hasil.append(Hasil("peringatan", f"Jumlah komponen nilai {nama} ≠ total resume",
                                   [f"Komponen {_rp(jumlah)}, total {_rp(total)}"]))
            else:
                hasil.append(Hasil("ok", f"Komponen nilai {nama} = total resume ({_rp(total)})"))
        if total is not None and nominal:
            # Resume sering dalam ribuan rupiah (Rp .000)
            if abs(total - nominal) > 1 and abs(total * 1000 - nominal) > 1000:
                hasil.append(Hasil("peringatan", f"Total resume nilai {nama} ≠ nilai {nama} di surat",
                                   [f"Resume {_rp(total)}, surat {_rp(nominal)}"]))

    # Urutan tanggal: proposal ≤ inspeksi/penilaian ≤ laporan
    label = {"tgl_proposal": "proposal", "tgl_inspeksi": "inspeksi",
             "tgl_penilaian": "penilaian", "tgl_laporan": "laporan"}
    urutan = [("tgl_proposal", "tgl_inspeksi"), ("tgl_proposal", "tgl_penilaian"),
              ("tgl_inspeksi", "tgl_laporan"), ("tgl_penilaian", "tgl_laporan")]
    salah = [
        f"Tanggal {label[a]} ({format_nilai(tgl[a])}) setelah tanggal {label[b]} ({format_nilai(tgl[b])})"
        for a, b in urutan if tgl.get(a) and tgl.get(b) and tgl[a] > tgl[b]
    ]
    if salah:
        hasil.append(Hasil("peringatan", "Urutan tanggal tidak wajar", salah))
    elif sum(1 for v in tgl.values() if v) >= 2:
        hasil.append(Hasil("ok", "Urutan tanggal wajar (proposal → inspeksi/penilaian → laporan)"))
    if tgl.get("tgl_inspeksi") and tgl.get("tgl_penilaian") \
            and tgl["tgl_inspeksi"] != tgl["tgl_penilaian"]:
        hasil.append(Hasil("peringatan", "Tanggal inspeksi berbeda dengan tanggal penilaian",
                           [f"Inspeksi {format_nilai(tgl['tgl_inspeksi'])}, "
                            f"penilaian {format_nilai(tgl['tgl_penilaian'])}"]))
    return hasil
