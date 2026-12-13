"""Data turunan otomatis dan pemeriksaan isian lembar kerja (data fiktif)."""
from pathlib import Path

import openpyxl

from report_maker.isian import (
    diskon_pecahan,
    lengkapi_otomatis,
    nilai_contoh,
    periksa_isian,
    rapikan_isian,
    ringkas_bagian,
)
from report_maker.terbilang import format_nilai

PUSTAKA = Path(__file__).resolve().parent.parent / "pustaka" / "template"
SPI = {"nilai_likuidasi_ribuan", "nilai_pasar_ribuan", "rincian_nilai", "nilai_pasar", "nilai_likuidasi",
       "jumlah_sertifikat", "jumlah_bidang", "tanggal_inspeksi", "pemilik_nama"}


def _nilai(hasil):
    return {k: t.nilai for k, t in hasil.items()}


def test_spi_dua_komponen_dengan_diskon():
    data = {"np_tanah": "68.040.000", "np_bangunan": "288.200.000", "diskon_likuidasi": "35%",
            "luas_tanah": "72,00", "luas_bangunan": "120,00"}
    h = _nilai(lengkapi_otomatis(data, SPI))
    assert h["nilai_pasar"] == "356240000"
    assert h["nilai_likuidasi"] == "231556000"
    assert h["nilai_pasar_ribuan"] == "356.240"
    assert h["nilai_likuidasi_ribuan"] == "231.556"
    assert h["rincian_nilai"] == ("1.\tTanah (72,00 m²)\t68.040\t44.226\n"
                                  "2.\tBangunan (120,00 m²)\t288.200\t187.330")


def test_satu_komponen_memakai_tanda_strip_dan_nl_sendiri():
    data = {"np_tanah": "3529500000", "nl_tanah": "2000000000", "luas_tanah": "2.715,00",
            "diskon_likuidasi": "35%"}
    h = _nilai(lengkapi_otomatis(data, SPI))
    assert h["rincian_nilai"] == "-\tTanah (2.715,00 m²)\t3.529.500\t2.000.000"
    assert h["nilai_likuidasi"] == "2000000000"


def test_format_pojk_tanpa_kolom_likuidasi():
    data = {"np_bangunan": "40000000000", "np_peralatan": "58765000000"}
    h = _nilai(lengkapi_otomatis(data, {"nilai_pasar", "nilai_pasar_ribuan", "rincian_nilai"}, format_spi=False))
    assert h["rincian_nilai"] == "Bangunan\t40.000.000\nMesin dan Peralatan\t58.765.000"
    assert h["nilai_pasar_ribuan"] == "98.765.000"


def test_isian_user_tidak_ditimpa_dan_hanya_yang_dibutuhkan():
    data = {"nilai_pasar": "1000000000", "nilai_pasar_ribuan": "999", "tanggal_penilaian": "1 Desember 2026",
            "tanggal_inspeksi": "30 November 2026", "klien_nama": "PT Fiktif"}
    h = _nilai(lengkapi_otomatis(data, {"nilai_pasar_ribuan", "tanggal_inspeksi", "pemilik_nama"}))
    assert h == {}      # pemilik_nama hanya otomatis untuk laporan lelang (debitur_nama dipakai)


def test_nilai_bawaan():
    data = {"daftar_sertifikat": "SHM No. 00001\nSHM No. 00002\n", "tanggal_penilaian": "1 Desember 2026",
            "klien_nama": "PT Fiktif Lelang"}
    h = _nilai(lengkapi_otomatis(data, SPI | {"debitur_nama"}))
    assert h["jumlah_sertifikat"] == "2 (dua)"
    assert h["jumlah_bidang"] == "2 (dua)"
    assert h["tanggal_inspeksi"] == "1 Desember 2026"
    assert h["pemilik_nama"] == "PT Fiktif Lelang"
    assert _nilai(lengkapi_otomatis({"sertifikat": "SHM No. 00001"}, SPI))["jumlah_sertifikat"] == "1 (satu)"


def test_likuidasi_dari_nilai_pasar_dan_diskon():
    h = _nilai(lengkapi_otomatis({"nilai_pasar": "1.000.000.000", "diskon_likuidasi": "0,3"}, SPI))
    assert h["nilai_likuidasi"] == "700000000"
    assert diskon_pecahan("35%") == 0.35 and diskon_pecahan("35") == 0.35 and diskon_pecahan("0,25") == 0.25


def test_rapikan_batas_dan_rincian():
    h = _nilai(rapikan_isian({"batas_tanah": "Sebelah utara : Rumah\nSebelah selatan: Jalan",
                              "rincian_nilai": "1. | Tanah | 100 | 65"}))
    assert h["batas_tanah"] == "Sebelah utara\t:\tRumah\nSebelah selatan\t:\tJalan"
    assert h["rincian_nilai"] == "1.\tTanah\t100\t65"
    assert rapikan_isian({"batas_tanah": "Utara\t:\tJalan"}) == {}


def _judul(hasil):
    return {h.judul.split(" —")[0].split(" (")[0]: h for h in hasil}


def test_periksa_data_contoh_tertinggal():
    contoh = {"nomor_laporan": {"00001/2.0001-00/PI/07/0001/1/XII/2026"}}
    hasil = periksa_isian(
        {}, {"klien_nama": "PT Contoh Makmur", "nomor_laporan": "00001/2.0001-00/PI/07/0001/1/XII/2026",
             "alamat": "Jl. Mawar No. 1"}, contoh=contoh)
    j = _judul(hasil)
    assert j["Data contoh fiktif masih tertinggal"].tingkat == "error"
    assert j["Sama persis dengan contoh lembar kerja"].tingkat == "peringatan"


def test_periksa_angka_tidak_cocok():
    data = {"nilai_pasar": "356240000", "nilai_pasar_ribuan": "356.000",
            "rincian_nilai": "1.\tTanah\t68.040\t44.226\n2.\tBangunan\t288.200\t187.330",
            "nilai_likuidasi": "231556000", "np_tanah": "68040000", "np_bangunan": "1"}
    r = _judul(periksa_isian(data, data))["Angka di lembar kerja tidak saling cocok"]
    assert r.tingkat == "error"
    teks = "\n".join(r.rincian)
    assert "nilai_pasar_ribuan" in teks and "np_*" in teks
    assert "rincian_nilai" not in teks          # rincian cocok dengan nilai pasar & likuidasi


def test_periksa_saklar_dan_penulisan():
    data = {"pendekatan_penilaian": "metode perbandingan", "bangunan1_kondisi": "Bagus",
            "diskon_likuidasi": "0,35", "pemilik_hubungan": "punya", "bangunan1_nama": "Rumah",
            "sertifikat": "SHM No. 3 atas nama Fiktif.", "bangunan1_tipe": "Rumah tinggal."}
    hasil = _judul(periksa_isian(data, data, "Tipe {{bangunan1_tipe}}. Kondisi {{bangunan1_kondisi}}",
                                 {"pendekatan_penilaian ~ biaya", "luas_bangunan"}))
    saklar = "\n".join(hasil["Isian yang mengatur isi laporan perlu dicek"].rincian)
    for kata in ("pendekatan_penilaian", "bangunan1_kondisi", "diskon_likuidasi", "pemilik_hubungan",
                 "luas_bangunan"):
        assert kata in saklar
    tulis = "\n".join(hasil["Penulisan perlu dicek"].rincian)
    assert "bangunan1_tipe" in tulis and "SHM No. 3" in tulis


def test_ringkas_bagian_hanya_syarat_di_template():
    data = {"nilai_likuidasi": "1", "pendekatan_penilaian": "pendekatan pasar"}
    muncul, tidak = ringkas_bagian(data, {"nilai_likuidasi", "pendekatan_penilaian ~ biaya", "luas_tanah"})
    assert any("likuidasi" in b for b in muncul)
    assert any("biaya" in b for b in tidak) and any("tanah" in b for b in tidak)
    assert len(muncul) + len(tidak) == 3


def test_contoh_lembar_kerja_angkanya_konsisten():
    """Contoh di pustaka: nilai turunan dihitung dari komponen dan lolos pemeriksaan angka."""
    contoh = nilai_contoh(PUSTAKA)
    assert contoh
    for f in sorted(PUSTAKA.glob("Contoh lembar kerja*.xlsx")):
        wb = openpyxl.load_workbook(f, data_only=True)
        spi = "SPI" in f.name or "Induk" in f.name
        for ws in wb.worksheets:
            if ws.title == "Petunjuk":
                continue
            data = {format_nilai(k): format_nilai(v, format_nilai(k))
                    for k, v in ws.iter_rows(min_row=2, max_col=2, values_only=True) if k}
            kapal = "Kapal" in f.name or data.get("jenis_obyek") == "kapal"   # satu kapal: tanpa rincian komponen
            pojk = not spi or "pojk" in data.get("standar_laporan", "").lower()
            butuh = {"nilai_pasar", "nilai_pasar_ribuan", "rincian_nilai", "jumlah_sertifikat"} if pojk else SPI
            if kapal:
                butuh = {"nilai_pasar", "nilai_likuidasi", "nilai_likuidasi_usd", "nilai_pasar_ribuan",
                         "nilai_likuidasi_ribuan", "nilai_pasar_usd_resume", "nilai_likuidasi_usd_resume"}
            if any(str(k).startswith("obyek1_") for k in data):     # laporan multi obyek
                butuh = butuh | {"multi_obyek", "rincian_nilai_obyek", "lokasi_multi", "jumlah_obyek_kalimat"}
            lengkap = {**data, **_nilai(lengkapi_otomatis(data, butuh, not pojk and not kapal))}
            assert kapal or lengkap.get("rincian_nilai"), (f.name, ws.title)
            assert lengkap.get("nilai_pasar_ribuan"), (f.name, ws.title)
            judul = _judul(periksa_isian(lengkap, data))
            assert "Angka di lembar kerja tidak saling cocok" not in judul, (f.name, ws.title)
            assert "Penulisan perlu dicek" not in judul, (f.name, ws.title)


def test_nilai_usd_ke_rupiah_dan_likuidasi():
    from report_maker.terbilang import generate_auto_terbilang
    perlu = {"nilai_pasar", "nilai_likuidasi", "nilai_likuidasi_usd", "nilai_pasar_usd_resume",
             "nilai_likuidasi_usd_resume", "nilai_pasar_ribuan"}
    hasil = lengkapi_otomatis({"nilai_pasar_usd": "9800000", "kurs_usd": "17.762,00", "diskon_likuidasi": "35%"},
                              perlu, format_spi=False)
    nilai = {k: t.nilai for k, t in hasil.items()}
    assert nilai["nilai_likuidasi_usd"] == "6370000"
    assert nilai["nilai_pasar"] == "174067600000" and nilai["nilai_likuidasi"] == "113143940000"
    assert nilai["nilai_pasar_usd_resume"] == "9.800.000" and nilai["nilai_pasar_ribuan"] == "174.067.600"
    tb, _ = generate_auto_terbilang({"nilai_pasar_usd": "9800000"},
                                    {"nilai_pasar_usd_format", "nilai_pasar_usd_kalimat_cap", "nilai_pasar_usd_kalimat"})
    assert tb["nilai_pasar_usd_format"] == "US$ 9.800.000,00"
    assert tb["nilai_pasar_usd_kalimat_cap"] == "SEMBILAN JUTA DELAPAN RATUS RIBU DOLLAR AMERIKA SERIKAT"
    assert tb["nilai_pasar_usd_kalimat"] == "Sembilan Juta Delapan Ratus Ribu Dollar Amerika Serikat"
