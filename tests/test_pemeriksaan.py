import datetime
from io import BytesIO

import openpyxl
import pytest

from report_maker.pemeriksaan import (
    kumpulkan_fakta,
    parse_tanggal,
    periksa_lembar_kerja,
    periksa_logika,
)


def _xlsx(isi: dict[str, dict[str, object]]) -> bytes:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for nama, sel in isi.items():
        ws = wb.create_sheet(nama)
        for ref, nilai in sel.items():
            ws[ref] = nilai
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


@pytest.mark.parametrize("teks, tanggal", [
    ("6 Oktober 2025", datetime.date(2025, 10, 6)),
    ("6 Okt 2025", datetime.date(2025, 10, 6)),
    ("28/10/2026", datetime.date(2026, 10, 28)),
    ("2026-10-28", datetime.date(2026, 10, 28)),
    (datetime.datetime(2026, 9, 28, 0, 0), datetime.date(2026, 9, 28)),
    ("xxx", None),
    ("31 Februari 2026", None),
])
def test_parse_tanggal(teks, tanggal):
    assert parse_tanggal(teks) == tanggal


def test_lembar_kerja_bersih_tidak_ada_temuan():
    assert periksa_lembar_kerja(_xlsx({"Laporan": {
        "A1": "Nilai pasar", "B1": 151_500_000, "A2": "Tanggal penilaian", "B2": "6 Oktober 2025",
    }})) == []


def test_lembar_kerja_seperti_milik_pengguna():
    hasil = periksa_lembar_kerja(_xlsx({
        "Laporan": {
            "A1": "Nilai pasar", "B1": 0,
            "A2": "NP_kalimat_cap", "B2": "#NAME?",
            "A3": "Nomor laporan", "B3": "xxx",
            "A4": "Tanggal penilaian", "B4": datetime.datetime(2026, 9, 28),
            "A5": "Luas tanah", "B5": 0,            # 0 tapi bukan nilai hasil: tidak dilaporkan
        },
        "Dashboard": {
            "C14": "Tanggal Penilaian :", "D14": "28 Oktober 2026",
            "A1": "Total", "B1": "=SUM(Laporan!B1:B5)",   # belum pernah dihitung Excel
        },
    }))
    judul = {h.judul.split(" — ")[0]: (h.tingkat, h.rincian) for h in hasil}
    assert judul["1 sel berisi error rumus Excel (mis. fungsi/makro tidak tersedia)"] == (
        "error", ["Laporan!B2: #NAME?"])
    assert judul["1 sel rumus belum punya hasil"] == ("error", ["Dashboard!B1"])
    assert judul["Nilai pasar/likuidasi masih 0"] == ("error", ["Laporan!B1 (Nilai pasar)"])
    assert judul["1 isian masih 'xxx'"] == ("peringatan", ["Laporan!B3 (Nomor laporan)"])
    assert judul["Tanggal penilaian berbeda antar-sheet"] == ("peringatan", [
        "28 September 2026: Laporan!B4", "28 Oktober 2026: Dashboard!D14",
    ])


def test_kumpulkan_fakta_dari_key_placeholder_dan_nama_temuan():
    assert kumpulkan_fakta({
        "NP_nominal": "151.500.000,00", "NL_Aset": "90.900", "tarif_likuidasi": "40%",
        "Tanggal penilaian": "6 Oktober 2025", "alamat": "Jl. X", "kosong": "",
    }) == {
        "nilai_pasar": "151.500.000,00", "nl_total": "90.900", "tarif_likuidasi": "40%",
        "tgl_penilaian": "6 Oktober 2025",
    }


def test_logika_data_pengguna_lolos_kecuali_tanggal_proposal():
    hasil = periksa_logika(kumpulkan_fakta({
        "NP_nominal": "151.500.000,00", "NL_nominal": "90.900.000,00",
        "NP_Tnh": "0", "NP_Bgn": "151.500", "NP_Aset": "151.500",
        "NL_Tnh": "0", "NL_Bgn": "90.900", "NL_Aset": "90.900",
        "tarif_likuidasi": "40%",
        "tanggal_inspeksi": "6 Oktober 2025", "tanggal_penilaian": "6 Oktober 2025",
        "tanggal_proposal": "16 September 2026",
    }))
    assert [h.tingkat for h in hasil if h.tingkat != "ok"] == ["peringatan"]
    salah = next(h for h in hasil if h.tingkat != "ok")
    assert salah.judul == "Urutan tanggal tidak wajar"
    assert "Tanggal proposal (16 September 2026) setelah tanggal penilaian (6 Oktober 2025)" in salah.rincian


def test_logika_menemukan_nilai_tidak_cocok():
    hasil = periksa_logika(kumpulkan_fakta({
        "NP_nominal": "100.000.000", "NL_nominal": "70.000.000", "tarif_likuidasi": "40%",
        "NP_Tnh": "60.000", "NP_Bgn": "30.000", "NP_Aset": "100.000",
        "tanggal_penilaian": "6 Oktober 2025", "tanggal_inspeksi": "5 Oktober 2025",
        "tanggal_laporan": "1 Oktober 2025",
    }))
    peringatan = {h.judul for h in hasil if h.tingkat == "peringatan"}
    assert peringatan == {
        "Nilai likuidasi tidak sama dengan nilai pasar × (1 − 40%)",
        "Jumlah komponen nilai pasar ≠ total resume",
        "Urutan tanggal tidak wajar",
        "Tanggal inspeksi berbeda dengan tanggal penilaian",
    }


def test_likuidasi_lebih_besar_dari_pasar():
    hasil = periksa_logika({"nilai_pasar": "100", "nilai_likuidasi": "120"})
    assert hasil[0].judul == "Nilai likuidasi lebih besar dari nilai pasar"


def test_formulir_kolom_contoh_tidak_diperiksa():
    """Formulir lembar kerja: tanggal di kolom 'Contoh isian' bukan tanggal penilaian kedua."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Laporan"
    ws.append(["Key", "Nilai", "Label", "Kelompok", "Status", "Contoh isian", "Petunjuk"])
    ws.append(["tanggal_penilaian", "28 September 2026", "Tanggal penilaian", "Penugasan", "Wajib",
               "1 Desember 2026", ""])
    ws.append(["kode", "xxx", "Kode", "", "", "xxx", ""])
    buf = BytesIO()
    wb.save(buf)
    judul = {h.judul: h for h in periksa_lembar_kerja(buf.getvalue())}
    assert "Tanggal penilaian berbeda antar-sheet" not in judul
    assert judul["1 isian masih 'xxx'"].rincian == ["Laporan!B3 (kode)"]
