"""Blok berulang {{#ulang awalan}} … {{/ulang}} dan sheet tabel untuk lembar kerja."""
from io import BytesIO
from pathlib import Path

import openpyxl
from docx import Document

from report_maker.docx_engine import isi_dokumen, pindai_kondisi, placeholders_dari_bytes, template_setelah_kondisi
from report_maker.kondisi import jumlah_ulang
from report_maker.lembar_kerja import baca_tabel_ulang

INDUK = Path(__file__).resolve().parents[1] / "pustaka" / "template" / "LP-Induk-Aset.docx"


def _docx(*paragraf, tabel=None) -> bytes:
    doc = Document()
    for t in paragraf:
        doc.add_paragraph(t)
    if tabel:
        sel = doc.add_table(rows=1, cols=1).cell(0, 0)
        sel.paragraphs[0].text = tabel[0]
        for t in tabel[1:]:
            sel.add_paragraph(t)
    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _teks(docx: bytes) -> list[str]:
    doc = Document(BytesIO(docx))
    return [p.text for p in doc.paragraphs] + [p.text for t in doc.tables for c in t._cells for p in c.paragraphs]


TPL = _docx("Awal", "{{#ulang bangunan}}", "{{bangunan_no}}. {{bangunan_nama}}",
            "{{#jika bangunan_luas}}", "Luas {{bangunan_luas}} m²", "{{/jika}}", "{{/ulang}}", "Akhir")


def test_salinan_sebanyak_data_dan_kunci_berindeks():
    data = {"bangunan1_nama": "Gudang", "bangunan1_luas": "100", "bangunan2_nama": "Kantor",
            "bangunan4_nama": "Pos jaga"}
    out, _, sisa = isi_dokumen(TPL, data, (), kondisi=True)
    assert _teks(out) == ["Awal", "1. Gudang", "Luas 100 m²", "2. Kantor", "3. {{bangunan3_nama}}", "4. Pos jaga",
                          "Akhir"]
    assert sisa == ["bangunan3_nama"]                 # indeks kosong di tengah tetap disalin
    assert jumlah_ulang("bangunan", data) == 4 and jumlah_ulang("bangunan", {**data, "jumlah_bangunan": "2"}) == 2
    out, _, _ = isi_dokumen(TPL, {}, (), kondisi=True)
    assert _teks(out) == ["Awal", "Akhir"]


def test_pindai_dan_evaluasi_sebagian():
    assert placeholders_dari_bytes(TPL) == {"bangunan1_nama", "bangunan1_luas"}     # {{bangunan_no}} = nomor
    assert {k.syarat for k in pindai_kondisi(TPL).kondisi} == {"bangunan1_luas"}
    assert pindai_kondisi(TPL).galat == []
    # profil: hanya blok yang jumlahnya ditentukan
    tetap = template_setelah_kondisi(TPL, {"x": "1"}, {"x"})
    assert "{{#ulang bangunan}}" in _teks(tetap)
    tiga = template_setelah_kondisi(TPL, {"jumlah_bangunan": "3"}, {"jumlah_bangunan"})
    assert [t for t in _teks(tiga) if "nama" in t] == ["1. {{bangunan1_nama}}", "2. {{bangunan2_nama}}",
                                                      "3. {{bangunan3_nama}}"]


def test_ulang_di_sel_tabel_dan_galat():
    tpl = _docx(tabel=["{{#ulang sarana}}", "{{sarana_nama}}", "{{/ulang}}"])
    out, _, _ = isi_dokumen(tpl, {"sarana1_nama": "Pagar", "sarana2_nama": "Kanopi"}, (), kondisi=True)
    assert [t for t in _teks(out) if t] == ["Pagar", "Kanopi"]
    out, _, _ = isi_dokumen(tpl, {}, (), kondisi=True)
    assert Document(BytesIO(out)).tables[0].cell(0, 0).paragraphs      # sel tetap punya paragraf
    assert pindai_kondisi(_docx("{{#ulang a}}", "x")).galat


def test_sheet_tabel_jadi_kunci_berindeks():
    wb = openpyxl.Workbook()
    wb.active.title = "Laporan"
    ws = wb.create_sheet("Bangunan")
    ws.append(["nama", "Luas", "bangunan_kondisi"])
    ws.append(["Gudang", 1200, "Baik"])
    ws.append([None, None, None])
    ws.append(["Kantor", 250.5, None])
    wb.create_sheet("Lain").append(["nama"])
    buf = BytesIO()
    wb.save(buf)
    hasil = baca_tabel_ulang(buf.getvalue(), {"bangunan", "sarana"})
    assert hasil["bangunan1_nama"] == "Gudang" and hasil["bangunan1_kondisi"] == "Baik"
    assert hasil["bangunan2_nama"] == "Kantor" and "bangunan2_kondisi" not in hasil
    assert hasil["bangunan1_luas"] and hasil["bangunan2_luas"]
    assert not any(k.startswith("lain") for k in hasil)


def test_induk_tanpa_batas_bangunan_dan_sarana():
    data = {"luas_bangunan": "1.000", "obyek_judul": "gudang"}
    data |= {f"bangunan{i}_nama": f"Gedung Contoh {i}" for i in range(1, 6)}
    data |= {f"sarana{i}_nama": f"Sarana Contoh {i}" for i in range(1, 7)}
    out, _, _ = isi_dokumen(INDUK.read_bytes(), data, (), kondisi=True)
    teks = "\n".join(_teks(out))
    assert all(f"Gedung Contoh {i}" in teks for i in range(1, 6))
    assert all(f"Sarana Contoh {i}" in teks for i in range(1, 7))
    assert "{{#ulang" not in teks and "{{/ulang" not in teks


TPL_BERSARANG = _docx("{{#ulang obyek}}", "Obyek {{obyek_no}}: {{obyek_nama}}", "{{#ulang obyek_bangunan}}",
                      "{{obyek_no}}.{{obyek_bangunan_no}} {{obyek_bangunan_nama}}", "{{/ulang}}", "{{/ulang}}")


def test_ulang_bersarang():
    data = {"obyek1_nama": "Rumah", "obyek1_bangunan1_nama": "Rumah induk", "obyek1_bangunan2_nama": "Paviliun",
            "obyek2_nama": "Gudang", "obyek2_bangunan1_nama": "Gudang utama"}
    out, _, sisa = isi_dokumen(TPL_BERSARANG, data, (), kondisi=True)
    assert [t for t in _teks(out) if t] == ["Obyek 1: Rumah", "1.1 Rumah induk", "1.2 Paviliun", "Obyek 2: Gudang",
                                            "2.1 Gudang utama"]
    assert sisa == []
    assert placeholders_dari_bytes(TPL_BERSARANG) == {"obyek1_nama", "obyek1_bangunan1_nama"}
    assert pindai_kondisi(TPL_BERSARANG).galat == []
    # profil: blok luar diperluas, blok dalam (jumlahnya per obyek) dibiarkan
    dua = _teks(template_setelah_kondisi(TPL_BERSARANG, {"jumlah_obyek": "2"}, {"jumlah_obyek"}))
    assert "{{#ulang obyek1_bangunan}}" in dua and "{{#ulang obyek2_bangunan}}" in dua


def test_sheet_bangunan_per_obyek():
    wb = openpyxl.Workbook()
    wb.active.title = "Obyek"
    wb.active.append(["nama", "obyek_alamat"])
    wb.active.append(["Rumah", "Jl. Contoh 1"])
    wb.active.append(["Gudang", "Jl. Contoh 2"])
    ws = wb.create_sheet("Bangunan")
    ws.append(["obyek", "nama"])
    ws.append([1, "Rumah induk"])
    ws.append([2, "Gudang utama"])
    ws.append([1, "Paviliun"])
    ws.append([None, "Tanpa obyek"])
    buf = BytesIO()
    wb.save(buf)
    hasil = baca_tabel_ulang(buf.getvalue(), {"bangunan", "obyek"})
    assert hasil == {"obyek1_nama": "Rumah", "obyek1_alamat": "Jl. Contoh 1", "obyek2_nama": "Gudang",
                     "obyek2_alamat": "Jl. Contoh 2", "obyek1_bangunan1_nama": "Rumah induk",
                     "obyek1_bangunan2_nama": "Paviliun", "obyek2_bangunan1_nama": "Gudang utama"}
