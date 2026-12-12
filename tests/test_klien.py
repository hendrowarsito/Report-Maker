"""Data master klien dari daftar proposal (data contoh fiktif)."""
from datetime import date
from io import BytesIO

import pandas as pd
import pytest

from report_maker.checks import build_placeholder_check
from report_maker.klien import (
    baca_daftar_proposal,
    baca_tanggal,
    kunci_nama,
    pecah_nomor,
    susun_klien,
    tabel_klien,
    url_ekspor_csv,
)

KOLOM = ["upload", "pembuatan_file", "nama_file", "no_proposal", "tanggal_proposal",
         "pemberi_tugas", "alamat_1", "alamat_2", "kota", "kode_pos", "up", "penugasan",
         "fee", "proposed_fee", "approved_fee", "Deal?"]

BARIS = [
    # Klien A: dua revisi proposal pertama, lalu proposal kedua yang lebih baru
    ["2026-01-02", "D:20260105100000+07'00'",
     "260105.001-SPN-A-Klien Contoh A-Penilaian Tanah Bogor-OR-SPI-DR01.pdf",
     "260105.001/SRR-JK/SPN-A/KCA/OR", "5 Januari 2026", "PT KLIEN CONTOH A Tbk",
     "Gedung Lama Lt. 2", "Jl. Lama No. 1", "Jakarta", "10110", "Direksi",
     "Jasa Penilaian Properti", "Satu Juta Rupiah", "1000000", "", ""],
    ["2026-01-02", "D:20260106100000+07'00'",
     "260105.001-SPN-A-Klien Contoh A-Penilaian Tanah Bogor-OR-SPI-DR02.pdf",
     "260105.001/ SRR-JK/SPN-A/KCA/OR", "5 Januari 2026", "PT. Klien Contoh A Tbk.",
     "Gedung Lama Lt. 3", "Jl. Lama No. 1", "Jakarta", "10110", "Direksi",
     "Jasa Penilaian Properti", "", "", "", ""],
    ["2026-03-02", "D:20260302100000+07'00'",
     "260302.004-SPN-AB-Klien Contoh A-Penilaian Aset dan Saham-EH-SPI-DR00.pdf",
     "260302.004/SRR-JK/SPN-AB/KCA/EH", "2 Maret 2026", "PT KLIEN CONTOH A Tbk",
     "Menara Baru Lt. 9", "Jl. Baru Kav. 2", "Jakarta Selatan", "12190", "Bpk. Fulan",
     "Jasa Penilaian Aset dan Penilaian Ekuitas", "", "", "", ""],
    # Klien B: satu kali salah singkatan, singkatan yang paling sering yang dipakai
    ["2026-02-01", "", "260201.001-SPN-B-Contoh B-SV-OR-SPI-DR00.pdf",
     "260201.001/SRR-JK/SPN-B/KCB/OR", "1 Februari 2026", "PT KLIEN CONTOH B",
     "Jl. Contoh B", "", "Bandung", "", "", "Jasa Penilaian Ekuitas", "", "", "", ""],
    ["2026-02-03", "", "260203.001-SPN-B-Contoh B-SV-OR-SPI-DR00.pdf",
     "260203.001/SRR-JK/SPN-B/XXX/OR", "3 Februari 2026", "PT KLIEN CONTOH B",
     "Jl. Contoh B", "", "Bandung", "", "", "Jasa Penilaian Ekuitas", "", "", "", ""],
    ["2026-02-04", "", "260204.001-SPN-B-Contoh B-SV-OR-SPI-DR00.pdf",
     "260204.001/SRR-JK/SPN-B/KCB/OR", "4 Februari 2026", "PT KLIEN CONTOH B",
     "Jl. Contoh B", "", "Bandung", "", "", "Jasa Penilaian Ekuitas", "", "", "", ""],
    # Baris tidak lengkap diabaikan
    ["2026-02-05", "", "", "", "", "PT TANPA NOMOR", "", "", "", "", "", "", "", "", "", ""],
]


@pytest.fixture
def df():
    buf = BytesIO()
    pd.DataFrame(BARIS, columns=KOLOM).to_csv(buf, index=False)
    return baca_daftar_proposal(buf.getvalue(), "daftar.csv")


def test_kolom_fee_tidak_dibaca(df):
    assert not {"fee", "proposed_fee", "approved_fee", "deal"} & set(df.columns)
    assert "no_proposal" in df.columns and "pemberi_tugas" in df.columns


def test_xlsx_kode_pos_angka():
    buf = BytesIO()
    data = pd.DataFrame(BARIS[:1], columns=KOLOM)
    data["kode_pos"] = [10110.0]
    data.to_excel(buf, index=False)
    hasil = baca_daftar_proposal(buf.getvalue(), "daftar.xlsx")
    assert hasil.loc[0, "kode_pos"] == "10110"


def test_kolom_wajib_hilang():
    buf = BytesIO()
    pd.DataFrame({"nama": ["x"]}).to_csv(buf, index=False)
    with pytest.raises(ValueError, match="no_proposal"):
        baca_daftar_proposal(buf.getvalue())


def test_susun_klien(df):
    daftar = susun_klien(df)
    assert [k.nama for k in daftar] == ["PT KLIEN CONTOH A Tbk", "PT KLIEN CONTOH B"]

    a = daftar[0]
    assert a.singkatan == "KCA"
    assert [p.nomor for p in a.proposal] == [
        "260302.004/SRR-JK/SPN-AB/KCA/EH", "260105.001/SRR-JK/SPN-A/KCA/OR"]
    lama = a.proposal[1]
    assert lama.revisi == 2 and lama.alamat_1 == "Gedung Lama Lt. 3"  # revisi terakhir
    assert lama.judul == "Penilaian Tanah Bogor"
    assert a.terbaru.kode_jasa == "AB"

    assert daftar[1].singkatan == "KCB"  # XXX hanya sekali


def test_data_placeholder(df):
    a = susun_klien(df)[0]
    data = a.data()
    assert data == {
        "klien_nama": "PT KLIEN CONTOH A Tbk",
        "klien_singkatan": "KCA",
        "klien_alamat": "Menara Baru Lt. 9, Jl. Baru Kav. 2, Jakarta Selatan 12190",
        "klien_alamat_1": "Menara Baru Lt. 9",
        "klien_alamat_2": "Jl. Baru Kav. 2",
        "klien_kota": "Jakarta Selatan",
        "klien_kode_pos": "12190",
        "klien_up": "Bpk. Fulan",
        "nomor_proposal": "260302.004/SRR-JK/SPN-AB/KCA/EH",
        "tanggal_proposal": "2 Maret 2026",
        "penugasan_jasa": "Jasa Penilaian Aset dan Penilaian Ekuitas",
    }
    # Proposal lain: alamat ikut proposal itu, nilai kosong tidak dikirim
    b = susun_klien(df)[1].data()
    assert b["klien_alamat"] == "Jl. Contoh B, Bandung" and "klien_up" not in b


def test_tabel_klien(df):
    t = tabel_klien(susun_klien(df))
    assert list(t["Jumlah proposal"]) == [2, 3]


@pytest.mark.parametrize("url, hasil", [
    ("https://docs.google.com/spreadsheets/d/ABC_123-x/edit?usp=drivesdk",
     "https://docs.google.com/spreadsheets/d/ABC_123-x/export?format=csv"),
    ("https://docs.google.com/spreadsheets/d/ABC/edit#gid=42",
     "https://docs.google.com/spreadsheets/d/ABC/export?format=csv&gid=42"),
    ("https://docs.google.com/spreadsheets/d/e/2PACX-1x/pubhtml?gid=7",
     "https://docs.google.com/spreadsheets/d/e/2PACX-1x/pub?output=csv&gid=7"),
])
def test_url_ekspor_csv(url, hasil):
    assert url_ekspor_csv(url) == hasil


def test_url_bukan_sheet():
    with pytest.raises(ValueError):
        url_ekspor_csv("https://example.com/file.csv")


def test_tanggal_nomor_nama():
    assert baca_tanggal("03 Februari 2026") == date(2026, 2, 3)
    assert baca_tanggal("2026-02-03") == date(2026, 2, 3)
    assert baca_tanggal("bukan tanggal") is None
    assert pecah_nomor("260302.004/SRR-JK/SPN-ABF/KCA/EH") == {
        "kode_jasa": "ABF", "singkatan": "KCA", "inisial": "EH"}
    assert pecah_nomor("rusak")["singkatan"] == ""
    assert kunci_nama("PT. Contoh (Persero) Tbk.") == kunci_nama("PT CONTOH") == "CONTOH"
    assert kunci_nama("Contoh Pte. Ltd.") != kunci_nama("Contoh Limited")


def test_status_dari_daftar_proposal():
    df = build_placeholder_check(
        {"klien_nama": ["a.docx"], "luas": ["a.docx"]},
        {"luas": "100"},
        {"klien_nama": "PT KLIEN CONTOH A Tbk", "luas": "100"},
        {},
        sumber_lain={"klien_nama": "Dari daftar proposal"},
    )
    status = dict(zip(df["Placeholder"], df["Status"]))
    assert status == {"{{klien_nama}}": "✅ Dari daftar proposal", "{{luas}}": "✅ Dari Excel"}
