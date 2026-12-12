"""Formulir lembar kerja per template dan pengisiannya dengan Claude (Claude ditiru)."""
from io import BytesIO
from pathlib import Path

import openpyxl
import pytest

from report_maker import isi_ai
from report_maker.formulir import (
    DROPDOWN,
    OPSIONAL,
    OTOMATIS,
    PENENTU,
    WAJIB,
    IsianTerisi,
    baca_contoh_sheet,
    buat_formulir,
    kebutuhan_template,
    susun_formulir,
)
from report_maker.frasa import muat_frasa
from report_maker.katalog import muat_kamus

AKAR = Path(__file__).resolve().parent.parent / "pustaka"


@pytest.fixture(scope="module")
def lelang():
    kamus = muat_kamus((AKAR / "kamus_data.xlsx").read_bytes())
    frasa = muat_frasa((AKAR / "frasa.xlsx").read_bytes())
    tpl = {"LP-SPI-Lelang.docx": (AKAR / "template" / "LP-SPI-Lelang.docx").read_bytes()}
    contoh = baca_contoh_sheet((AKAR / "template" / "Contoh lembar kerja LP-SPI-Lelang.xlsx").read_bytes())
    baris = susun_formulir(kebutuhan_template(tpl, frasa), kamus, contoh)
    return {b.kunci: b for b in baris}, baris, contoh


def test_status_isian(lelang):
    per, _, _ = lelang
    assert per["nomor_laporan"].status == WAJIB
    assert per["pendekatan_penilaian"].status == PENENTU
    assert per["debitur_nama"].status == PENENTU
    assert per["bangunan1_dinding"].status == OPSIONAL
    assert per["tanggal_inspeksi"].status == OTOMATIS
    assert per["pemilik_nama"].status == OTOMATIS          # lelang: = klien_nama
    assert per["reviewer_nama"].status == DROPDOWN
    assert per["klien_nama"].status == DROPDOWN


def test_kunci_turunan_tidak_diketik_dan_komponen_ditambah(lelang):
    per, _, _ = lelang
    for k in ("nilai_pasar_ribuan", "rincian_nilai", "nilai_pasar_kalimat_cap", "alamat_kapital"):
        assert k not in per
    assert {"np_tanah", "np_bangunan", "np_sarana", "nl_tanah"} <= set(per)
    assert "np_peralatan" in per            # template lelang memuat bagian mesin dan peralatan
    assert not any(k.startswith("frasa_") for k in per)


def test_semua_kunci_contoh_tercakup(lelang):
    per, _, contoh = lelang
    assert set(contoh) - set(per) <= {"klien_singkatan"}   # tidak dipakai template lelang


def test_pilihan_dan_label(lelang):
    per, _, _ = lelang
    assert "pendekatan pasar (market approach)" in per["pendekatan_penilaian"].pilihan
    assert per["bangunan1_kondisi"].pilihan[:2] == ["Sangat baik", "Baik"]
    assert per["luas_tanah"].label and per["luas_tanah"].contoh == "72,00"


def test_excel_formulir(lelang):
    _, baris, contoh = lelang
    terisi = {"luas_tanah": IsianTerisi("72,00", "SHM.pdf", "hal. 1", "rendah", "buram")}
    wb = openpyxl.load_workbook(BytesIO(buat_formulir(baris, "uji", terisi)))
    ws = wb["Laporan"]
    assert [c.value for c in ws[1]][:2] == ["Key", "Nilai"]
    assert ws.cell(2, 2).number_format == "@"
    baris_luas = next(r for r in ws.iter_rows(min_row=2) if r[0].value == "luas_tanah")
    assert baris_luas[1].value == "72,00" and baris_luas[7].value == "SHM.pdf"
    assert wb["Pilihan"].sheet_state == "hidden"
    assert ws.data_validations.dataValidation          # dropdown untuk isian berpilihan
    assert {"Laporan", "Petunjuk", "Pilihan"} == set(wb.sheetnames)
    # Formulir kosong: kolom Nilai kosong, contoh di kolom terpisah
    kosong = openpyxl.load_workbook(BytesIO(buat_formulir(baris, "uji")))["Laporan"]
    assert all(r[1].value is None for r in kosong.iter_rows(min_row=2))
    assert any(r[5].value == contoh["luas_tanah"] for r in kosong.iter_rows(min_row=2))


def test_isi_formulir_ai_memeriksa_sel_lembar_kerja(monkeypatch, lelang):
    _, baris, _ = lelang
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rekap"
    ws["B2"], ws["C2"] = "Nilai tanah", 68040000
    buf = BytesIO()
    wb.save(buf)

    diminta = {}

    def palsu(client, system, konten, skema, effort="high", progres=None):
        diminta["konten"] = konten
        return {"isian": [
            {"key": "np_tanah", "nilai": "68.400.000", "sumber": "lk.xlsx", "lokasi": "Rekap!C2",
             "keyakinan": "tinggi", "catatan": ""},
            {"key": "luas_tanah", "nilai": "72,00", "sumber": "SHM.PDF", "lokasi": "hal. 1",
             "keyakinan": "tinggi", "catatan": ""},
            {"key": "tidak_ada", "nilai": "x", "sumber": "", "lokasi": "", "keyakinan": "rendah", "catatan": ""},
            {"key": "alamat", "nilai": "", "sumber": "", "lokasi": "", "keyakinan": "rendah", "catatan": ""},
        ], "catatan": "ok"}

    monkeypatch.setattr(isi_ai, "minta_json", palsu)
    hasil, catatan = isi_ai.isi_formulir_ai(
        None, baris, {"luas_tanah": "seluas {{luas_tanah}} m²"},
        [("lk.xlsx", buf.getvalue()), ("SHM.pdf", b"%PDF-1.4"), ("foto.jpg", b"x")],
    )
    assert catatan == "ok"
    assert set(hasil) == {"np_tanah", "luas_tanah"}
    assert hasil["np_tanah"].nilai == "68.040.000"            # isi sel, bukan salinan AI
    assert "Diganti dengan isi sel Rekap!C2" in hasil["np_tanah"].catatan
    assert hasil["luas_tanah"].sumber == "SHM.pdf"            # nama file dicocokkan
    jenis = [b["type"] for b in diminta["konten"]]
    assert jenis[:4] == ["text", "document", "text", "image"]  # foto diberi judul nama file
    assert "seluas {{luas_tanah}} m²" in diminta["konten"][-1]["text"]
    # simpan / muat hasil (pekerjaan latar belakang)
    assert isi_ai.isian_dari_dict(isi_ai.isian_ke_dict(hasil, catatan)) == (hasil, catatan)


def test_normal_kunci_ai():
    assert isi_ai.normal_kunci("`tanggal_penilaian`") == "tanggal_penilaian"
    assert isi_ai.normal_kunci(" {{Tanggal_Penilaian}} ") == "tanggal_penilaian"
