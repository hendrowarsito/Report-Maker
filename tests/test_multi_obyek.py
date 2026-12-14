"""Laporan multi obyek di template induk: {{#ulang obyek}} bersarang, nilai per obyek, formulir per obyek."""
import re
from io import BytesIO
from pathlib import Path

import openpyxl
from docx import Document

from report_maker.docx_engine import isi_dokumen, ulang_dari_bytes
from report_maker.formulir import Profil, data_profil, kebutuhan_template, susun_formulir, terapkan_profil
from report_maker.frasa import isi_frasa, muat_frasa
from report_maker.isian import lengkapi_otomatis, periksa_isian, rapikan_isian
from report_maker.katalog import muat_kamus
from report_maker.kondisi import perluas_indeks
from report_maker.terbilang import buat_turunan_gaya, format_nilai, generate_auto_terbilang, pecah_turunan

PUSTAKA = Path(__file__).resolve().parents[1] / "pustaka"
INDUK = PUSTAKA / "template" / "LP-Induk-Aset.docx"
CONTOH = PUSTAKA / "template" / "Contoh lembar kerja LP-Induk-Aset.xlsx"
_GAYA = re.compile(r"_(kapital|judul|kecil|awal)$")


def _sheet(nama: str) -> dict[str, str]:
    ws = openpyxl.load_workbook(CONTOH)[nama]
    return {format_nilai(k): format_nilai(v, format_nilai(k))
            for k, v in ws.iter_rows(min_row=2, max_col=2, values_only=True) if k and v not in (None, "")}


def _render(data: dict) -> tuple[list[str], list[str], dict, list]:
    """Alur halaman Buat laporan: kebutuhan template → isian otomatis → salinan blok ulang → frasa."""
    out, sisa, d, keb = _isi(data)
    baris = [p.text for p in Document(BytesIO(out)).paragraphs if p.text.strip()]
    return baris, sisa, d, periksa_isian(d, data, "", keb.syarat)


def _render_bytes(data: dict) -> bytes:
    return _isi(data)[0]


def _isi(data: dict):
    tpl = INDUK.read_bytes()
    frasa = muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes())
    keb = kebutuhan_template({"induk": tpl}, frasa)
    dib = keb.efektif | {_GAYA.sub("", p) for p in keb.efektif} | {
        d for p in keb.efektif if (d := pecah_turunan(p)[0])}
    d = dict(data)
    d.update({k: t.nilai for k, t in rapikan_isian(d).items()})
    d.update({k: t.nilai for k, t in lengkapi_otomatis(d, dib, format_spi="nilai_likuidasi_ribuan" in dib).items()})
    ph = perluas_indeks(set(keb.efektif), d, ulang_dari_bytes(tpl, bersarang=True))
    tb, _ = generate_auto_terbilang(d, ph)
    d.update(tb)
    d.update(buat_turunan_gaya(d, ph))
    d.update(isi_frasa(frasa, keb.frasa_dipakai, d).nilai)
    out, _, sisa = isi_dokumen(tpl, d, (), kondisi=True)
    return out, sisa, d, keb


def test_contoh_multi_obyek():
    baris, sisa, d, temuan = _render(_sheet("Laporan multi obyek"))
    teks = "\n".join(baris)
    assert sisa == [] and "{{" not in teks
    # sampul & lokasi: semua kabupaten/kota obyek
    assert "KABUPATEN CONTOH BARAT, PROPINSI JAWA BARAT" in teks
    # tabel nilai per obyek (surat, ringkasan, D.2) dan jumlahnya = nilai pasar total
    assert teks.count("Nilai tersebut merupakan jumlah nilai 2 (dua) obyek") == 3
    assert "1.\tRumah tinggal dan kantor, Kotamadya Jakarta Pusat, Propinsi DKI Jakarta\tRp 26.118.600.000,00" in teks
    assert "\tJumlah\tRp 32.042.600.000,00\tRp 20.827.690.000,00" in teks
    assert d["nilai_pasar_ribuan"] == "32.042.600"
    # resume dikelompokkan per obyek
    i = baris.index("RESUME PENILAIAN")
    resume = baris[i:i + 15]
    assert any(b.startswith("2.\tGudang di Jl. Contoh Industri Kav. 7") for b in resume)
    assert "\tc. Sarana Pelengkap Lainnya\t84.000\t54.600" in resume
    assert "\tJumlah obyek 2\t5.924.000\t3.850.600" in resume
    assert "Total\t32.042.600\t20.827.690" in resume
    # bab E diulang per obyek, bangunan bersarang per obyek
    assert "OBYEK 1 – RUMAH TINGGAL DAN KANTOR" in baris and "OBYEK 2 – GUDANG" in baris
    e = baris.index("OBYEK 2 – GUDANG")
    assert "Tanah dalam penilaian adalah 1 (satu) bidang tanah yang terletak di Propinsi Jawa Barat" in "\n".join(
        baris[e:e + 8])
    assert "Sebelah barat\t:\tPabrik." in baris[e:]               # batas_tanah per obyek dirapikan jadi kolom
    assert baris.count("BANGUNAN") == 2 and baris.count("SARANA PELENGKAP LAINNYA") == 1
    assert "-\tPaviliun" not in teks and "-\tKantor" in teks and "-\tGudang" in teks
    # lampiran foto per obyek
    assert "FOTO-FOTO OBYEK 2 – GUDANG DI" in baris
    assert not any("multi obyek" in str(h) or "belum punya nilai" in str(h) for h in temuan)


def test_satu_obyek_tanpa_bagian_multi():
    baris, sisa, d, _ = _render(_sheet("Laporan"))
    teks = "\n".join(baris)
    assert sisa == [] and "multi_obyek" not in d
    assert "Nilai tersebut merupakan jumlah nilai" not in teks and "OBYEK 1 –" not in teks


def test_isian_multi_obyek():
    dib = {"multi_obyek", "jumlah_obyek", "rincian_nilai", "rincian_nilai_obyek", "nilai_pasar", "nilai_likuidasi",
           "lokasi_multi", "jumlah_obyek_kalimat", "luas_tanah", "obyek1_jumlah_sertifikat", "nilai_likuidasi_ribuan"}
    data = {"obyek1_nama": "ruko", "obyek1_kabupaten": "Kota Contoh", "obyek1_np_tanah": "1000000",
            "obyek1_luas_tanah": "100", "obyek1_daftar_sertifikat": "SHM No. 1\nSHM No. 2",
            "obyek2_nama": "tanah kosong", "obyek2_kabupaten": "Kota Contoh", "obyek2_np_tanah": "500000",
            "obyek2_luas_tanah": "50", "np_peralatan": "250000", "diskon_likuidasi": "20%"}
    h = {k: t.nilai for k, t in lengkapi_otomatis(data, dib).items()}
    assert h["multi_obyek"] == "ya" and h["jumlah_obyek_kalimat"] == "2 (dua)"
    assert h["lokasi_multi"] == "Kota Contoh" and h["luas_tanah"] == "150"
    assert h["obyek1_jumlah_sertifikat"] == "2 (dua)"
    assert h["nilai_pasar"] == "1750000" and h["nilai_likuidasi"] == "1400000"
    assert h["rincian_nilai"].splitlines() == [
        "1.\tRuko di Kota Contoh", "\ta. Tanah (100 m²)\t1.000\t800", "\tJumlah obyek 1\t1.000\t800",
        "2.\tTanah kosong di Kota Contoh", "\ta. Tanah (50 m²)\t500\t400", "\tJumlah obyek 2\t500\t400",
        "3.\tMesin dan Peralatan\t250\t200"]
    assert h["rincian_nilai_obyek"].splitlines()[-1] == "3.\tMesin dan Peralatan\tRp 250.000,00\tRp 200.000,00"
    # satu obyek: tetap format lama
    satu = lengkapi_otomatis({"np_tanah": "1000", "obyek1_nama": "x"}, dib)
    assert "multi_obyek" not in satu and "rincian_nilai_obyek" not in satu


def test_periksa_multi_obyek():
    data = {"multi_obyek": "ya", "jenis_obyek": "kapal", "obyek1_np_tanah": "1", "obyek2_nama": "gudang"}
    temuan = " ".join(str(h) for h in periksa_isian(data, data))
    assert "hanya untuk properti dan hotel" in temuan and "Obyek 2 belum punya nilai" in temuan


def test_profil_dan_formulir_multi_obyek():
    tpl = {"induk": INDUK.read_bytes()}
    frasa = muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes())
    kamus = muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes())
    keb = kebutuhan_template(tpl, frasa)

    def formulir(profil):
        keb2 = kebutuhan_template(terapkan_profil(tpl, profil, keb.syarat), frasa)
        return {b.kunci: b for b in susun_formulir(keb2, kamus)}

    dua = formulir(Profil(obyek=2, bangunan=2, sarana=1))
    assert {"obyek1_alamat", "obyek2_alamat", "obyek2_bangunan2_nama", "obyek2_sarana1_nama", "obyek2_np_tanah",
            "obyek2_np_bangunan", "obyek2_np_sarana", "obyek1_nama"} <= set(dua)
    assert "obyek3_alamat" not in dua and "obyek1_bangunan3_nama" not in dua and "obyek3_np_tanah" not in dua
    assert "alamat" not in dua and "np_tanah" not in dua and "bangunan1_nama" not in dua
    assert dua["obyek2_kabupaten"].kelompok == "Obyek 2" and dua["obyek2_kabupaten"].label.endswith("(obyek 2)")
    assert dua["luas_tanah"].status == "Otomatis bila kosong"
    assert dua["obyek2_jumlah_sertifikat"].status == "Otomatis bila kosong"
    assert not {"rincian_nilai_obyek", "lokasi_multi", "multi_obyek"} & set(dua)
    satu = formulir(Profil())
    assert "alamat" in satu and not any(k.startswith("obyek1_") for k in satu)
    assert data_profil(Profil(obyek=2), keb.syarat)[2]["jumlah_obyek"] == "2"
    # POJK: kini boleh multi obyek (satu bab per obyek)
    data, _, _ = data_profil(Profil(obyek=3, standar="SPI + POJK"), keb.syarat)
    assert data.get("multi_obyek") == "ya" and data.get("jumlah_obyek") == "3"
