"""Laporan mesin & peralatan saja (jenis_obyek = mesin) di template induk aset."""
from io import BytesIO

from docx import Document

from report_maker.formulir import (JENIS_OBYEK, PILIHAN, Profil, data_profil, kebutuhan_template, susun_formulir,
                                   terapkan_profil)
from report_maker.frasa import muat_frasa
from report_maker.isian import lengkapi_otomatis, periksa_isian
from report_maker.katalog import muat_kamus
from tests.test_multi_obyek import INDUK, PUSTAKA, _render, _sheet


def _footer(data: dict) -> set[str]:
    from report_maker.docx_engine import isi_dokumen
    out, _, _ = isi_dokumen(INDUK.read_bytes(), data, (), kondisi=True)
    doc = Document(BytesIO(out))
    return {p.text.split("\t")[0] for s in doc.sections for p in s.footer.paragraphs if p.text.strip()}


def test_contoh_mesin_saja():
    data = _sheet("Laporan mesin saja")
    baris, sisa, d, temuan = _render(data)
    teks = "\n".join(baris)
    assert sisa == [] and "{{" not in teks
    assert "LAPORAN PENILAIAN MESIN DAN PERALATAN" in baris
    assert "LAPORAN PENILAIAN PROPERTI" not in teks
    assert "Hal\t:\tPenilaian Mesin dan Peralatan yang Dikuasai oleh" in teks
    assert "Aset yang Dinilai\t:\t" in teks and "Properti yang Dinilai" not in teks
    assert "Premis Nilai\t:\tTerpasang dan digunakan di lokasinya (in-use/in situ)" in teks
    assert "Bukti Kepemilikan\t:\t" in teks and "Bukti Kepemilikan Tanah" not in teks
    # tanpa uraian tanah, tata kota, HBU, dan BPB per m² bangunan
    for t in ("Penggunaan Tertinggi dan Terbaik", "rencana tata kota", "kondisi tanah", "TANAH", "per m²",
              "Nilai Pasar Tanah"):
        assert t not in teks, t
    assert "uji kinerja" in teks and "PENILAIAN MESIN DAN PERALATAN" in teks
    assert d["komponen_biaya"] == "mesin dan peralatan"
    assert any(b.startswith("Indikasi Nilai Likuidasi") for b in baris)
    assert not any("jenis_obyek" in str(h) for h in temuan)
    assert _footer(d) == {"Penilaian Mesin dan Peralatan yang Dikuasai oleh PT Contoh Baja Perkasa"}


def test_mesin_premis_pindah_dan_pendekatan_pasar():
    data = _sheet("Laporan mesin saja") | {
        "premis_mesin": "dipindahkan dari lokasi (in-exchange/removal)", "pemilik_hubungan": "milik",
        "pendekatan_penilaian": "pendekatan pasar (market approach)"}
    baris, sisa, d, _ = _render(data)
    teks = "\n".join(baris)
    assert sisa == []
    assert "Premis Nilai\t:\tDipindahkan dari lokasinya (in-exchange/removal)" in teks
    assert "Hal\t:\tPenilaian Mesin dan Peralatan Milik" in teks
    assert "membandingkan mesin dan peralatan yang sejenis" in teks
    assert "biaya pengganti baru (BPB) mesin" not in teks
    assert "data pembanding) di sini" not in teks


def test_properti_tetap_teks_properti():
    baris, sisa, d, _ = _render(_sheet("Laporan mesin kendaraan"))
    teks = "\n".join(baris)
    assert "LAPORAN PENILAIAN PROPERTI" in baris and "Premis Nilai" not in teks and "uji kinerja" not in teks


def test_komponen_biaya_otomatis():
    dib = {"komponen_biaya"}
    hasil = lengkapi_otomatis({"np_tanah": "1", "np_bangunan": "2", "np_sarana": "3", "np_peralatan": "4"}, dib)
    assert hasil["komponen_biaya"].nilai == "bangunan, sarana pelengkap lainnya, dan mesin dan peralatan"
    assert "komponen_biaya" not in lengkapi_otomatis({"komponen_biaya": "bangunan", "np_bangunan": "1"}, dib)


def test_periksa_mesin():
    def temuan(data):
        return " ".join(str(h) for h in periksa_isian(data, data))
    assert "ada data tanah/bangunan" in temuan({"jenis_obyek": "mesin", "luas_tanah": "100", "np_peralatan": "1"})
    assert "belum ada `rincian_peralatan`" in temuan({"jenis_obyek": "mesin"})
    assert "tidak bisa digabung" in temuan({"jenis_obyek": "mesin", "standar_laporan": "SPI + POJK",
                                            "np_peralatan": "1"})
    assert "gunakan 'properti'" not in temuan({"jenis_obyek": "mesin", "np_peralatan": "1"})


def test_profil_dan_formulir_mesin():
    assert JENIS_OBYEK["Mesin & peralatan (tanpa tanah/bangunan)"] == "mesin"
    assert len(PILIHAN["premis_mesin"]) == 2
    tpl = {"induk": INDUK.read_bytes()}
    frasa = muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes())
    kamus = muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes())
    keb = kebutuhan_template(tpl, frasa)
    pf = Profil(jenis_obyek="mesin", bangunan=0, peralatan=True, obyek=3)
    keb2 = kebutuhan_template(terapkan_profil(tpl, pf, keb.syarat), frasa)
    f = {b.kunci: b for b in susun_formulir(keb2, kamus)}
    assert {"premis_mesin", "alasan_premis_mesin", "rincian_peralatan", "np_peralatan", "alamat"} <= set(f)
    assert f["premis_mesin"].pilihan == PILIHAN["premis_mesin"]
    assert not {"luas_tanah", "np_tanah", "zonasi", "kdb", "sertifikat", "batas_tanah", "hbu_penggunaan",
                "kota_bpb", "perhitungan_tata_kota"} & set(f)
    data, _, isian = data_profil(pf, keb.syarat)
    assert isian["jenis_obyek"] == "mesin" and data.get("multi_obyek") == ""
