from io import BytesIO

import pytest
from docx import Document

from report_maker.docx_engine import (
    bandingkan_format,
    isi_dokumen,
    pindai_kondisi,
    placeholders_dari_bytes,
    template_setelah_kondisi,
)
from report_maker.kondisi import evaluasi, kunci_syarat, terapkan_sebaris, terisi


def _docx(*paragraf, sel=None, header=None) -> bytes:
    """Tiap paragraf: str, atau list run (agar penanda bisa terpecah)."""
    doc = Document()
    for p in paragraf:
        para = doc.add_paragraph()
        for run in ([p] if isinstance(p, str) else p):
            para.add_run(run)
    if sel:
        t = doc.add_table(rows=1, cols=1)
        c = t.cell(0, 0)
        c.paragraphs[0].text = sel[0]
        for teks in sel[1:]:
            c.add_paragraph(teks)
    if header:
        doc.sections[0].header.paragraphs[0].text = header
    out = BytesIO()
    doc.save(out)
    return out.getvalue()


def _par(docx_bytes: bytes) -> list[str]:
    return [p.text for p in Document(BytesIO(docx_bytes)).paragraphs]


@pytest.mark.parametrize("nilai,hasil", [
    ("126,00", True), ("0", False), ("0,00", False), ("Rp 0", False), ("", False),
    ("-", False), ("Tidak", False), ("SHM", True), ("0 m²", False), ("2", True),
])
def test_terisi(nilai, hasil):
    assert terisi(nilai) is hasil


def test_evaluasi_syarat():
    data = {"jenis_hak": "SHM", "luas_bangunan": "126,00", "Tujuan": "Penjaminan Utang"}
    assert evaluasi("jenis_hak = shm", data)
    assert evaluasi("jenis_hak = SHGB; SHM", data)
    assert not evaluasi("jenis_hak != SHGB; SHM", data)
    assert evaluasi("luas_bangunan & jenis_hak = SHM", data)
    assert not evaluasi("luas_tanah", data)                     # tidak ada → kosong
    assert evaluasi("tujuan = penjaminan  utang", data)          # huruf & spasi diabaikan
    assert evaluasi("*", data) and evaluasi("", data)
    assert kunci_syarat("a = x; y & b & c != 1") == ["a", "b", "c"]


def test_sebaris_pada_teks():
    teks = "Hak {{#jika jenis_hak = SHM}}milik{{#lain}}guna bangunan{{/jika}} atas tanah."
    assert terapkan_sebaris(teks, {"jenis_hak": "SHM"}) == "Hak milik atas tanah."
    assert terapkan_sebaris(teks, {"jenis_hak": "SHGB"}) == "Hak guna bangunan atas tanah."
    bersarang = "A{{#jika x}}B{{#jika_tidak y}}C{{/jika}}{{/jika}}D"
    assert terapkan_sebaris(bersarang, {"x": "1"}) == "ABCD"
    assert terapkan_sebaris(bersarang, {"x": "1", "y": "1"}) == "ABD"
    assert terapkan_sebaris(bersarang, {}) == "AD"


def test_blok_dengan_lain_dan_placeholder():
    src = _docx(
        "Pembuka {{nama}}.",
        "{{#jika luas_bangunan}}",
        "Bangunan seluas {{luas_bangunan}} m².",
        "{{#lain}}",
        "Objek berupa tanah kosong.",
        "{{/jika}}",
        "Penutup.",
    )
    assert placeholders_dari_bytes(src) == {"nama", "luas_bangunan"}
    lap = pindai_kondisi(src)
    assert [k.syarat for k in lap.kondisi] == ["luas_bangunan"] and not lap.galat

    ada, _, sisa = isi_dokumen(src, {"nama": "A", "luas_bangunan": "126,00"}, kondisi=True)
    assert _par(ada) == ["Pembuka A.", "Bangunan seluas 126,00 m².", "Penutup."] and not sisa

    kosong, _, sisa = isi_dokumen(src, {"nama": "A", "luas_bangunan": "0"}, kondisi=True)
    assert _par(kosong) == ["Pembuka A.", "Objek berupa tanah kosong.", "Penutup."] and not sisa


def test_blok_bersarang_dan_jika_tidak():
    src = _docx(
        "{{#jika a}}", "A1", "{{#jika_tidak b}}", "tanpa B", "{{/jika}}", "A2", "{{/jika}}", "Z",
    )
    assert _par(isi_dokumen(src, {"a": "ya"}, kondisi=True)[0]) == ["A1", "tanpa B", "A2", "Z"]
    assert _par(isi_dokumen(src, {"a": "ya", "b": "ya"}, kondisi=True)[0]) == ["A1", "A2", "Z"]
    assert _par(isi_dokumen(src, {"b": "ya"}, kondisi=True)[0]) == ["Z"]


def test_blok_di_sel_tabel_dan_sebaris_terpecah_run():
    src = _docx(
        ["Sertifikat hak {{#jika jenis_", "hak = SHM}}milik{{#lain}}guna ", "bangunan{{/jika}}."],
        sel=["{{#jika catatan}}", "Catatan: {{catatan}}", "{{/jika}}"],
    )
    hasil, _, sisa = isi_dokumen(src, {"jenis_hak": "SHGB"}, kondisi=True)
    doc = Document(BytesIO(hasil))
    assert doc.paragraphs[0].text == "Sertifikat hak guna bangunan."
    # Sel kosong tetap punya satu paragraf (syarat Word)
    assert [p.text for p in doc.tables[0].cell(0, 0).paragraphs] == [""]
    assert not sisa


def test_format_dibanding_template_setelah_kondisi():
    src = _docx("{{#jika x}}", "Isi {{x}}", "{{/jika}}", "Akhir")
    data = {"x": "ada"}
    hasil, _, _ = isi_dokumen(src, data, kondisi=True)
    assert bandingkan_format(src, hasil)                       # paragraf memang berkurang
    assert not bandingkan_format(template_setelah_kondisi(src, data), hasil)
    tanpa = _docx("Isi {{x}}")
    assert template_setelah_kondisi(tanpa, data) == tanpa      # tanpa penanda: tidak disentuh


def test_galat_penulisan_dilaporkan_dan_jadi_sisa():
    src = _docx("{{#jika a}}", "isi", "Teks {{#jika b}} tanpa tutup", "{{/jika}}", "{{/jika}}")
    lap = pindai_kondisi(src)
    assert any("tanpa {{#jika" in g for g in lap.galat)
    assert any("tidak lengkap" in g for g in lap.galat)
    _, _, sisa = isi_dokumen(src, {"a": "1"}, kondisi=True)
    assert "#jika b" in sisa


def test_tanpa_opsi_kondisi_penanda_tidak_disentuh():
    src = _docx("{{#jika a}}", "isi {{a}}", "{{/jika}}")
    hasil, _, sisa = isi_dokumen(src, {"a": "X"})
    assert _par(hasil) == ["{{#jika a}}", "isi X", "{{/jika}}"]
    assert sisa == []


def test_operator_berisi():
    data = {"pendekatan_penilaian": "pendekatan pasar dan pendekatan biaya"}
    assert evaluasi("pendekatan_penilaian ~ biaya", data)
    assert evaluasi("pendekatan_penilaian ~ pendapatan; PASAR", data)
    assert not evaluasi("pendekatan_penilaian ~ pendapatan", data)
    assert kunci_syarat("pendekatan_penilaian ~ pasar & luas_tanah") == ["pendekatan_penilaian", "luas_tanah"]


def test_nilai_beberapa_baris_jadi_daftar_paragraf_dan_pindah_baris():
    doc = Document()
    doc.add_paragraph("Dokumen:")
    p = doc.add_paragraph(style="List Number")
    p.add_run("{{daftar_")
    p.add_run("dokumen}}").bold = True
    doc.add_paragraph("Alamat: {{alamat}}.")
    out = BytesIO()
    doc.save(out)
    src = out.getvalue()
    data = {"daftar_dokumen": "SHGB No. 1,\r\n\nSHGB No. 2, dan\nPBB", "alamat": "Jl. A\nJakarta"}

    hasil, teks, sisa = isi_dokumen(src, data, kondisi=True)
    d = Document(BytesIO(hasil))
    assert [x.text for x in d.paragraphs] == ["Dokumen:", "SHGB No. 1,", "SHGB No. 2, dan", "PBB", "Alamat: Jl. A\nJakarta."]
    assert all(x.style.name == "List Number" for x in d.paragraphs[1:4])
    assert not sisa
    # Struktur sama dengan template yang sudah diperbanyak; pindah baris dianggap isi teks
    assert bandingkan_format(src, hasil)
    assert not bandingkan_format(template_setelah_kondisi(src, data), hasil)


def test_sebaris_mempertahankan_format_run_di_dalamnya():
    """Teks cabang terpakai tetap di run aslinya: miring/tebal tidak ikut lebur ke run pertama."""
    doc = Document()
    para = doc.add_paragraph()
    para.add_run("nilai pasar{{#jika lik}} dan nilai likuidasi (")
    para.add_run("liquidation value").italic = True
    para.add_run("){{#lain}} (")
    para.add_run("saja").bold = True
    para.add_run("){{/jika}} dari Obyek.")
    out = BytesIO()
    doc.save(out)
    src = out.getvalue()

    hasil, _, sisa = isi_dokumen(src, {"lik": "ada"}, kondisi=True)
    p = Document(BytesIO(hasil)).paragraphs[0]
    assert p.text == "nilai pasar dan nilai likuidasi (liquidation value) dari Obyek." and not sisa
    assert [r.text for r in p.runs if r.italic] == ["liquidation value"]
    assert not any(r.bold and r.text for r in p.runs)

    hasil, _, _ = isi_dokumen(src, {"lik": ""}, kondisi=True)
    p = Document(BytesIO(hasil)).paragraphs[0]
    assert p.text == "nilai pasar (saja) dari Obyek."
    assert [r.text for r in p.runs if r.bold] == ["saja"] and not any(r.italic and r.text for r in p.runs)
