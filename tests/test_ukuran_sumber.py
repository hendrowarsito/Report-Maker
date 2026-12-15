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


def test_sel_ke_teks_potong_sheet_besar_saja():
    sel = {"Rekap!B5": "Nilai pasar", "Rekap!C5": "246.400.000.000"} | {
        f"Proyeksi!A{r}": str(r * 1000) for r in range(1, 5001)}
    utuh = sel_ke_teks(sel)
    teks = sel_ke_teks(sel, 5000)
    assert len(teks) < 5200 < len(utuh)
    assert "B5: Nilai pasar | C5: 246.400.000.000" in teks   # sheet kecil utuh
    assert "baris berikutnya di sheet ini tidak dikirim" in teks
    assert sel_ke_teks(sel, len(utuh) + 10) == utuh


def test_susun_sumber_pangkas_lembar_kerja():
    siap = susun_sumber([("Penilaian.xlsx", _xlsx(3000)), ("SHGB.pdf", _pdf(2))], batas_token=20_000)
    lk = siap.rincian[0]
    assert lk.token < lk.token_asli and "dipangkas" in lk.keterangan
    assert siap.total_token <= 20_000 + 10
    teks = siap.konten[0]["text"]
    assert "C5: 246.400.000.000" in teks and "tidak dikirim" in teks
    assert len(siap.sel_per_file["Penilaian.xlsx"]) == 30_002          # cek ulang angka tetap memakai semua sel
    assert siap.rincian[1].keterangan == "2 halaman" and siap.konten[1]["type"] == "document"
    kecil = susun_sumber([("Penilaian.xlsx", _xlsx(10))])
    assert not kecil.dipangkas and "tidak dikirim" not in kecil.konten[0]["text"]


def test_pdf_terlalu_besar_ditolak():
    assert jumlah_halaman_pdf(_pdf(3)) == 3
    with pytest.raises(SumberTerlaluBesar, match="Kurangi halaman"):
        susun_sumber([("Lampiran.pdf", _pdf(10)), ("LK.xlsx", _xlsx(5))], batas_token=20_000)
    assert KARAKTER_PER_TOKEN == 3
