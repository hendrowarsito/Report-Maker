from io import BytesIO
from pathlib import Path

import pytest
from docx import Document

from report_maker.docx_engine import bandingkan_format, isi_dokumen
from report_maker.katalog import (
    EntriTemplate,
    Katalog,
    cocok,
    ganti_ke_nama_baku,
    muat_kamus,
    muat_katalog,
    periksa_placeholder,
    pilih_template,
)
from report_maker.penyesuaian import daftar_paragraf
from report_maker.terbilang import buat_turunan_gaya

PUSTAKA = Path(__file__).resolve().parents[1] / "pustaka"


@pytest.fixture(scope="module")
def kamus():
    return muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes())


@pytest.fixture(scope="module")
def katalog():
    return muat_katalog((PUSTAKA / "katalog_template.xlsx").read_bytes())


KLIEN_A = {
    "Klien": "PT Klien Contoh A", "Tujuan": "Lelang",
    "Dasar nilai": "Nilai pasar dan nilai likuidasi", "Jenis aset": "Rumah tinggal",
    "Standar": "SPI", "Pendekatan": ["Pasar", "Biaya"],
}


def test_contoh_pustaka_terbaca(kamus, katalog):
    assert len(kamus.entri) >= 60 and "nilai_pasar" in kamus.entri
    assert {"Klien", "Tujuan", "Dasar nilai", "Jenis aset", "Standar", "Pendekatan"} <= set(katalog.pilihan)
    assert all(t.bagian for t in katalog.template)


def test_profil_klien_a_pilih_surat_khusus_klien(katalog):
    hasil = {p.bagian: p for p in pilih_template(katalog, KLIEN_A)}
    assert hasil["Surat pengantar"].terpilih.kode == "SRT-KA"         # paling spesifik
    assert hasil["Bab D - Uraian penilaian"].terpilih.kode == "PNL-01"
    assert "Pernyataan POJK" not in hasil                              # opsional & tidak relevan
    assert all(p.terpilih for p in hasil.values())


def test_profil_lain_pakai_surat_umum_dan_tanah_kosong(katalog):
    profil = {**KLIEN_A, "Klien": "PT Bank Contoh Tbk", "Tujuan": "Jaminan utang",
              "Jenis aset": "Tanah kosong", "Pendekatan": ["Pasar"]}
    hasil = {p.bagian: p.terpilih.kode for p in pilih_template(katalog, profil) if p.terpilih}
    assert hasil["Surat pengantar"] == "SRT-02"
    assert hasil["Bab D - Uraian penilaian"] == "PNL-02"
    assert hasil["Bab E - Uraian objek"] == "OBJ-02"


def test_profil_pojk_tampilkan_celah_pustaka(katalog):
    profil = {"Klien": "PT Contoh Terbuka Tbk", "Tujuan": "Pelaporan keuangan",
              "Dasar nilai": "Nilai wajar", "Jenis aset": "Gedung kantor",
              "Standar": "SPI + POJK", "Pendekatan": ["Pendapatan"]}
    hasil = {p.bagian: p for p in pilih_template(katalog, profil)}
    assert hasil["Pernyataan POJK"].terpilih.kode == "OJK-01"
    assert hasil["Surat pengantar"].terpilih is None
    assert hasil["Bab C - Pendekatan"].peringatan.startswith("Hanya ada template Draft (PDK-02)")
    assert [p.bagian for p in pilih_template(katalog, profil)][:2] == ["Cover", "Surat pengantar"]


def test_cocok_pendekatan_harus_tercakup_semua():
    t = EntriTemplate("X", "x.docx", "Bab C", 1, {"Pendekatan": ["Pasar", "Biaya"]}, "1", "Aktif", "")
    assert cocok(t, {"Pendekatan": ["Pasar"]})[0]
    assert not cocok(t, {"Pendekatan": ["Pasar", "Pendapatan"]})[0]


def test_dua_template_sama_spesifik_diperingatkan():
    a = EntriTemplate("A", "a.docx", "Surat", 1, {"Klien": ["K"]}, "1", "Aktif", "")
    b = EntriTemplate("B", "b.docx", "Surat", 1, {"Tujuan": ["T"]}, "1", "Aktif", "")
    [p] = pilih_template(Katalog([a, b], {}, [("Surat", True)]), {"Klien": "K", "Tujuan": "T"})
    assert p.terpilih.kode == "A" and "B" in p.peringatan


def test_periksa_placeholder_nama_lama_pengguna(kamus):
    df = periksa_placeholder(
        {"NP_nominal", "NP_kalimat_cap", "alamat_cap", "jenis_aset2", "zonasi2", "atasnama_sert",
         "nilai_pasar", "alamat_kapital", "xyz"}, kamus)
    status = dict(zip(df["Placeholder"], zip(df["Status"], df["Nama baku"])))
    assert status["{{NP_nominal}}"] == ("🔁 Nama lama", "{{nilai_pasar}}")
    assert status["{{NP_kalimat_cap}}"] == ("🔁 Nama lama", "{{nilai_pasar_kalimat_cap}}")
    assert status["{{alamat_cap}}"] == ("🔁 Nama lama", "{{alamat_kapital}}")
    assert status["{{jenis_aset2}}"] == ("🔁 Nama lama", "{{jenis_aset_judul}}")
    assert status["{{zonasi2}}"] == ("🔁 Nama lama", "{{zonasi_kecil}}")
    assert status["{{atasnama_sert}}"] == ("🔁 Nama lama", "{{pemegang_hak}}")
    assert status["{{nilai_pasar}}"][0] == status["{{alamat_kapital}}"][0] == "✅ Baku"
    assert status["{{xyz}}"][0] == "❌ Tidak ada di kamus"


def test_migrasi_ke_nama_baku_format_utuh(kamus):
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("Nilai Rp {{NP_").bold = True
    p.add_run("nominal}} ({{NP_kalimat_cap}}) di {{alamat_cap}}, {{nilai_pasar}}.")
    out = BytesIO()
    doc.save(out)
    src = out.getvalue()
    baru, peta = ganti_ke_nama_baku(src, kamus)
    assert daftar_paragraf(baru)[0] == (
        "Nilai Rp {{nilai_pasar}} ({{nilai_pasar_kalimat_cap}}) di {{alamat_kapital}}, {{nilai_pasar}}."
    )
    assert set(peta) == {"NP_nominal", "NP_kalimat_cap", "alamat_cap"}
    assert bandingkan_format(src, baru) == []


def test_turunan_gaya_teks():
    data = {"alamat": "Jalan Raya Cimanggu", "jenis_aset": "rumah tinggal", "zonasi": "Kawasan Pemukiman",
            "pemberi_tugas": "PT ABCtech investments", "desa_cap": "ISI EXCEL"}
    hasil = buat_turunan_gaya(data, {"alamat_kapital", "jenis_aset_judul", "zonasi_kecil",
                                    "pemberi_tugas_judul", "desa_cap", "tidak_ada_kapital",
                                    "nilai_pasar_kalimat_cap"})
    assert hasil == {
        "alamat_kapital": "JALAN RAYA CIMANGGU",
        "jenis_aset_judul": "Rumah Tinggal",
        "zonasi_kecil": "kawasan pemukiman",
        "pemberi_tugas_judul": "PT ABCtech Investments",     # singkatan tidak dirusak
    }


def test_template_baku_terisi_lewat_mode_placeholder():
    from report_maker.terbilang import generate_auto_terbilang

    doc = Document()
    doc.add_paragraph("{{alamat_kapital}} · Rp {{nilai_pasar}} ({{nilai_pasar_kalimat_cap}})")
    out = BytesIO()
    doc.save(out)
    data = {"alamat": "Jl. Mawar", "nilai_pasar": "151500000"}
    ph = {"alamat_kapital", "nilai_pasar", "nilai_pasar_kalimat_cap"}
    auto, _ = generate_auto_terbilang(data, ph)
    data = {**data, **auto, **buat_turunan_gaya({**data, **auto}, ph)}
    _, teks, sisa = isi_dokumen(out.getvalue(), data)
    assert teks == "JL. MAWAR · Rp 151.500.000,00 (SERATUS LIMA PULUH SATU JUTA LIMA RATUS RIBU RUPIAH)"
    assert sisa == []


def test_daftar_template_pustaka_label_dan_contoh(tmp_path):
    from report_maker.katalog import EntriTemplate, Katalog, daftar_template_pustaka

    for nama in ["LP-SPI-Agunan.docx", "LP-POJK-Properti.docx", "Lain.docx", "~$Lain.docx",
                 "Contoh lembar kerja LP.xlsx", "Contoh lembar kerja LP-SPI-Agunan.xlsx",
                 "kamus.xlsx"]:
        (tmp_path / nama).write_bytes(b"x")
    katalog = Katalog(
        [EntriTemplate("SPI", "lp-spi-agunan.docx", "Laporan agunan", 1, {}, "", "Aktif", ""),
         EntriTemplate("D", "Lain.docx", "Draf", 1, {}, "", "Draft", "")],
        {}, [],
    )
    hasil = {t.nama: t for t in daftar_template_pustaka(tmp_path, katalog)}

    assert set(hasil) == {"LP-SPI-Agunan.docx", "LP-POJK-Properti.docx", "Lain.docx"}
    assert hasil["LP-SPI-Agunan.docx"].label == "Laporan agunan — LP-SPI-Agunan.docx"
    assert hasil["LP-SPI-Agunan.docx"].contoh.name == "Contoh lembar kerja LP-SPI-Agunan.xlsx"
    assert hasil["LP-POJK-Properti.docx"].contoh.name == "Contoh lembar kerja LP.xlsx"
    assert hasil["Lain.docx"].label == "Lain.docx"           # entri Draft tidak dipakai labelnya
    assert hasil["Lain.docx"].contoh is None


def test_daftar_template_pustaka_bawaan_punya_contoh():
    from pathlib import Path
    from report_maker.katalog import daftar_template_pustaka, muat_katalog

    folder = Path(__file__).resolve().parent.parent / "pustaka"
    katalog = muat_katalog((folder / "katalog_template.xlsx").read_bytes())
    hasil = daftar_template_pustaka(folder / "template", katalog)
    assert hasil and all(t.contoh is not None for t in hasil)
    assert all(" — " in t.label for t in hasil)
    assert daftar_template_pustaka(folder / "tidak-ada") == []


def test_template_nonaktif_disembunyikan_dari_pustaka(tmp_path):
    from report_maker.katalog import EntriTemplate, Katalog, daftar_template_pustaka

    for nama in ["Lama.docx", "Induk.docx"]:
        (tmp_path / nama).write_bytes(b"x")
    katalog = Katalog(
        [EntriTemplate("L", "Lama.docx", "Lama", 1, {}, "", "Nonaktif", ""),
         EntriTemplate("I", "Induk.docx", "Induk", 1, {}, "", "Aktif", "")],
        {}, [],
    )
    assert [t.nama for t in daftar_template_pustaka(tmp_path, katalog)] == ["Induk.docx"]


def test_agunan_dan_lelang_lama_diganti_induk():
    from report_maker.katalog import daftar_template_pustaka, muat_katalog

    akar = Path(__file__).resolve().parents[1] / "pustaka"
    katalog = muat_katalog((akar / "katalog_template.xlsx").read_bytes())
    nama = {t.nama for t in daftar_template_pustaka(akar / "template", katalog)}
    assert "LP-Induk-Aset.docx" in nama
    assert not nama & {"LP-SPI-Agunan.docx", "LP-SPI-Lelang.docx"}
