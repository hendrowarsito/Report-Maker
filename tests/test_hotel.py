"""Laporan hotel (jenis_obyek = hotel) di template induk aset: DCF hotel, CAPM/WACC, rekonsiliasi berbobot."""
from report_maker.formulir import (JENIS_OBYEK, PILIHAN, Profil, data_profil, kebutuhan_template, susun_formulir,
                                   terapkan_profil)
from report_maker.frasa import muat_frasa
from report_maker.isian import hitung_rekonsiliasi, hitung_wacc, lengkapi_otomatis, periksa_isian
from report_maker.katalog import muat_kamus
from tests.test_multi_obyek import INDUK, PUSTAKA, _render, _sheet

ASUMSI = "Obyek Penilaian merupakan satu kesatuan usaha yang dikelola oleh manajemen yang kompeten."


def test_contoh_hotel_spi():
    baris, sisa, d, temuan = _render(_sheet("Laporan hotel"))
    teks = "\n".join(baris)
    assert sisa == [] and "{{" not in teks
    assert ASUMSI in baris
    # DCF hotel
    assert "Hotel memiliki kamar berjumlah 150 unit" in teks
    assert "Pendapatan makanan dan minuman diasumsikan sebesar 35% dari pendapatan kamar." in teks
    # CAPM/WACC dihitung aplikasi
    assert "βL = βU × (1 + DER) = 0,62 × (1 + 42,86%) = 0,89" in baris
    assert "ke = 6,85% + (0,89 × 7,03%) = 13,11%" in baris
    assert "WACC = (13,11% × 70%) + (9,50% × 30%) = 12,03%" in baris
    assert d["tingkat_diskonto"] == "12,03%"
    # rekonsiliasi berbobot
    assert "Pendekatan Pendapatan\tRp 255.000.000.000,00\t60%\tRp 153.000.000.000,00" in baris
    assert "Pendekatan Biaya\tRp 233.500.000.000,00\t40%\tRp 93.400.000.000,00" in baris
    assert "Total\t\t100%\tRp 246.400.000.000,00" in baris
    assert "Berdasarkan hasil rekonsiliasi, nilai pasar Obyek Penilaian adalah sebesar Rp 246.400.000.000,00." in baris
    # komponen hotel
    assert "DATA OPERASIONAL HOTEL" in baris and "FURNITURE, FIXTURE, DAN PERALATAN HOTEL" in baris
    assert "PERALATAN KANTOR" in baris
    assert "metode indeks biaya (cost indexing method)" in teks
    assert d["komponen_biaya"] == "bangunan"          # FF&E/mesin/kantor tidak ikut BPB per m²
    assert d["komponen_indeks"] == "furniture, fixture, dan peralatan hotel, mesin-mesin, dan peralatan kantor"
    assert not any("Angka" in str(h) or "jenis_obyek" in str(h) for h in temuan)


def test_contoh_hotel_pojk():
    baris, sisa, d, temuan = _render(_sheet("Laporan hotel POJK"))
    teks = "\n".join(baris)
    assert sisa == [] and "{{" not in teks
    assert ASUMSI in baris
    assert "PENILAIAN OBYEK PENILAIAN MENGGUNAKAN PENDEKATAN PENDAPATAN" in baris
    assert "WACC = (13,11% × 70%) + (9,50% × 30%) = 12,03%" in baris
    assert "Total\t\t100%\tRp 246.400.000.000,00" in baris
    assert "DATA OPERASIONAL HOTEL" in teks and "BANGUNAN" in teks
    assert "Total\t246.400.000" in teks                 # resume = alokasi np_* hasil rekonsiliasi
    assert not any("Angka" in str(h) for h in temuan)


def test_properti_pendapatan_tetap():
    baris, sisa, d, _ = _render(_sheet("Laporan pendapatan"))
    teks = "\n".join(baris)
    assert ASUMSI not in teks and "WACC" not in teks and "Nilai Tertimbang" not in teks


def test_hitung_wacc():
    h = {k: t.nilai for k, t in hitung_wacc({"rf": "6,85%", "rpm": "7,03%", "beta_unlevered": "0,62",
                                             "bobot_ekuitas": "70%", "kd": "9,5%", "rbds": "1%"}).items()}
    assert h["bobot_utang"] == "30%" and h["der"] == "42,86%" and h["beta_relevered"] == "0,89"
    assert h["ke"] == "12,11%" and h["wacc"] == h["tingkat_diskonto"] == "11,33%"
    # isian yang sudah diisi tidak ditimpa
    h = hitung_wacc({"rf": "6%", "rpm": "7%", "beta_relevered": "1", "ke": "15%", "kd": "10%",
                     "bobot_utang": "0,4", "tingkat_diskonto": "12%"})
    assert "ke" not in h and "tingkat_diskonto" not in h and h["wacc"].nilai == "13%"
    assert hitung_wacc({}) == {}


def test_hitung_rekonsiliasi():
    h = hitung_rekonsiliasi({"indikasi_pendapatan": "100.000", "indikasi_biaya": "80.000", "bobot_biaya": "25%",
                             "nilai_pasar": "95.000"})
    assert h["bobot_pendapatan"].nilai == "75%" and h["nilai_rekonsiliasi"].nilai == "95000"
    assert h["rekonsiliasi_bobot"].nilai == "Pendekatan Pendapatan: 75%\nPendekatan Biaya: 25%"
    assert "nilai_rekonsiliasi_dibulatkan" not in h
    h = hitung_rekonsiliasi({"indikasi_pendapatan": "100.000", "indikasi_biaya": "80.000", "bobot_biaya": "25%",
                             "nilai_pasar": "95.100"})
    assert h["nilai_rekonsiliasi_dibulatkan"].nilai == "ya"
    assert hitung_rekonsiliasi({"indikasi_pendapatan": "1"}) == {}                 # satu pendekatan
    assert "tabel_rekonsiliasi" not in hitung_rekonsiliasi(
        {"indikasi_pendapatan": "1", "indikasi_biaya": "1"})                         # bobot belum diisi


def test_komponen_hotel_otomatis():
    dib = {"komponen_biaya", "komponen_indeks", "komponen_hotel"}
    data = {"jenis_obyek": "hotel", "np_tanah": "1", "np_bangunan": "2", "np_ffe": "3", "np_peralatan": "4",
            "np_kendaraan": "5"}
    h = {k: t.nilai for k, t in lengkapi_otomatis(data, dib).items()}
    assert h["komponen_biaya"] == "bangunan"
    assert h["komponen_indeks"] == "furniture, fixture, dan peralatan hotel dan mesin-mesin"
    assert h["komponen_hotel"] == "tanah, bangunan, furniture, fixture, dan peralatan hotel, dan mesin-mesin"
    # properti biasa: label lama, FF&E tidak dikenal sebagai komponen hotel
    h = {k: t.nilai for k, t in lengkapi_otomatis({"np_bangunan": "1", "np_peralatan": "2"}, dib).items()}
    assert h["komponen_biaya"] == "bangunan dan mesin dan peralatan"


def test_periksa_hotel():
    def temuan(data):
        return " ".join(str(h) for h in periksa_isian(data, data))
    assert "gunakan 'properti'" not in temuan({"jenis_obyek": "hotel"})
    assert "lazim dinilai dengan DCF" in temuan({"jenis_obyek": "hotel", "pendekatan_penilaian": "pendekatan biaya"})
    assert "`jumlah_kamar` kosong" in temuan({"jenis_obyek": "hotel", "pendekatan_penilaian": "pendekatan pendapatan"})
    assert "tidak bisa digabung" not in temuan({"jenis_obyek": "hotel", "standar_laporan": "SPI + POJK"})
    assert "jauh dari hasil rekonsiliasi" in temuan({"indikasi_pendapatan": "100", "indikasi_biaya": "80",
                                                     "bobot_pendapatan": "50%", "nilai_pasar": "100"})
    assert "`tingkat_kapitalisasi`" not in temuan({"pendekatan_penilaian": "pendekatan pendapatan", "wacc": "12%"})


def test_profil_dan_formulir_hotel():
    assert JENIS_OBYEK["Hotel (properti operasional)"] == "hotel"
    pdk = PILIHAN["pendekatan_penilaian"][-1]
    assert pdk.startswith("pendekatan pendapatan") and "pendekatan biaya" in pdk
    tpl = {"induk": INDUK.read_bytes()}
    frasa = muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes())
    kamus = muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes())
    keb = kebutuhan_template(tpl, frasa)
    pf = Profil(jenis_obyek="hotel", pendekatan=pdk, ffe=True, peralatan=True, kantor=True, likuidasi=False)
    keb2 = kebutuhan_template(terapkan_profil(tpl, pf, keb.syarat), frasa)
    f = {b.kunci: b for b in susun_formulir(keb2, kamus)}
    assert {"jumlah_kamar", "arr_tahun1", "rf", "beta_unlevered", "kd", "indikasi_pendapatan", "bobot_pendapatan",
            "rincian_ffe", "np_ffe", "rincian_peralatan_kantor", "np_peralatan_kantor", "luas_tanah"} <= set(f)
    assert not {"tabel_rekonsiliasi", "komponen_indeks", "komponen_hotel", "bobot_total"} & set(f)
    assert {"wacc", "beta_relevered", "ke"} <= set(f) and f["wacc"].petunjuk.startswith("Bila kosong")
    # tanpa FF&E dan peralatan kantor: isiannya hilang
    pf2 = Profil(jenis_obyek="hotel", pendekatan=pdk, likuidasi=False)
    f2 = {b.kunci for b in susun_formulir(kebutuhan_template(terapkan_profil(tpl, pf2, keb.syarat), frasa), kamus)}
    assert not {"rincian_ffe", "np_ffe", "np_peralatan_kantor"} & f2
    _, _, isian = data_profil(pf, keb.syarat)
    assert isian["jenis_obyek"] == "hotel"
