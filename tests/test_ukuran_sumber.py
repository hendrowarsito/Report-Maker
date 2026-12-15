"""Sumber untuk Claude dijaga di bawah batas konteks: lembar kerja besar dipangkas, PDF terlalu besar ditolak."""
from io import BytesIO

import openpyxl
import pypdfium2
import pytest

from report_maker.analisis import (KARAKTER_PER_TOKEN, SumberTerlaluBesar, jumlah_halaman_pdf, susun_sumber)
from report_maker.lembar_kerja import sel_ke_teks


def _xlsx(baris_proyeksi: int) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rekap"
    ws["B5"], ws["C5"] = "Nilai pasar", 246400000000
    p = wb.create_sheet("Proyeksi")
    for r in range(1, baris_proyeksi + 1):
        for c in range(1, 11):
            p.cell(r, c, r * c * 1000)
    b = BytesIO()
    wb.save(b)
    return b.getvalue()


def _pdf(halaman: int) -> bytes:
    pdf = pypdfium2.PdfDocument.new()
    for _ in range(halaman):
        pdf.new_page(595, 842)
    b = BytesIO()
    pdf.save(b)
    return b.getvalue()


def _daftar_mesin(n: int) -> dict[str, str]:
    """Sel lembar kerja mesin: judul, judul kolom, n baris mesin, subtotal tiap 100 baris, total."""
    sel = {"Daftar!A1": "DAFTAR MESIN DAN PERALATAN", "Daftar!A3": "No", "Daftar!B3": "Nama Mesin",
           "Daftar!C3": "Kondisi", "Daftar!D3": "Nilai Pasar (Rp)"}
    r, total = 4, 0
    for i in range(1, n + 1):
        sel |= {f"Daftar!A{r}": str(i), f"Daftar!B{r}": ["Genset", "Kompresor"][i % 2],
                f"Daftar!C{r}": "Baik" if i % 3 else "Cukup", f"Daftar!D{r}": f"{1000 * i:,}".replace(",", ".")}
        total += 1000 * i
        r += 1
        if i % 100 == 0:
            sel |= {f"Daftar!B{r}": "Sub Total", f"Daftar!D{r}": "x"}
            r += 1
    sel |= {f"Daftar!B{r}": "TOTAL NILAI PASAR", f"Daftar!D{r}": f"{total:,}".replace(",", ".")}
    return sel


def test_sel_ke_teks_ringkas_daftar_mesin():
    sel = {"Rekap!B5": "Nilai pasar", "Rekap!C5": "246.400.000.000"} | _daftar_mesin(5000)
    utuh = sel_ke_teks(sel)
    teks = sel_ke_teks(sel, 20_000)
    assert len(teks) <= 20_000 < len(utuh)
    assert "## Sheet: Rekap\nB5: Nilai pasar | C5: 246.400.000.000" in teks           # sheet kecil utuh
    assert "## Sheet: Daftar (diringkas, 5.053 baris)" in teks
    assert "B3: Nama Mesin" in teks and "TOTAL NILAI PASAR | D5054: 12.502.500.000" in teks   # judul & total
    assert "B104: Sub Total" in teks                                                   # baris subtotal dikirim
    # statistik baris yang diringkas, dihitung aplikasi (30 baris awal & 10 baris akhir dikirim utuh)
    jumlah = sum(1000 * i for i in range(29, 4993))
    assert "Kolom D (Nilai Pasar (Rp)): 4.964 isian" in teks and f"jumlah {jumlah:,}".replace(",", ".") in teks
    assert "Kolom C (Kondisi): " in teks and "“Baik”" in teks and "“Cukup”" in teks
    kecil = _daftar_mesin(100)
    assert sel_ke_teks(kecil, 1_000_000) == sel_ke_teks(kecil)                         # muat: tidak diringkas


def test_sel_ke_teks_ringkas_tetap_dipotong_bila_batas_sangat_kecil():
    teks = sel_ke_teks(_daftar_mesin(2000), 3000)
    assert len(teks) <= 3000 and "baris berikutnya tidak dikirim" in teks


def test_sheet_sangat_panjang_selalu_diringkas():
    sel = _daftar_mesin(20_000)
    teks = sel_ke_teks(sel, 10_000_000)            # muat batas, tetapi > RINGKAS_DI_ATAS → diringkas (hemat)
    assert "(diringkas, " in teks and len(teks) < 60_000


def test_susun_sumber_pangkas_lembar_kerja():
    siap = susun_sumber([("Penilaian.xlsx", _xlsx(3000)), ("SHGB.pdf", _pdf(2))], batas_token=20_000)
    lk = siap.rincian[0]
    assert lk.token < lk.token_asli and "diringkas" in lk.keterangan
    assert siap.total_token <= 20_000 + 10
    teks = siap.konten[0]["text"]
    assert "C5: 246.400.000.000" in teks and "(diringkas, " in teks
    assert len(siap.sel_per_file["Penilaian.xlsx"]) == 30_002          # cek ulang angka tetap memakai semua sel
    assert siap.rincian[1].keterangan == "2 halaman" and siap.konten[1]["type"] == "document"
    kecil = susun_sumber([("Penilaian.xlsx", _xlsx(10))])
    assert not kecil.dipangkas and "diringkas" not in kecil.konten[0]["text"]


def test_pdf_terlalu_besar_ditolak():
    assert jumlah_halaman_pdf(_pdf(3)) == 3
    with pytest.raises(SumberTerlaluBesar, match="Kurangi halaman"):
        susun_sumber([("Lampiran.pdf", _pdf(10)), ("LK.xlsx", _xlsx(5))], batas_token=20_000)
    assert KARAKTER_PER_TOKEN == 3
