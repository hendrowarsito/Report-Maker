"""Template induk aset (SPI): satu file untuk jaminan utang dan lelang, opsi nilai US$, profil laporan."""
import re
from io import BytesIO
from pathlib import Path

import openpyxl
import pytest
from docx import Document

from report_maker.docx_engine import (bandingkan_format, collect_placeholders, isi_dokumen, pindai_kondisi,
                                      template_setelah_kondisi)
from report_maker.formulir import (Profil, data_profil, kebutuhan_template, susun_formulir, tambah_baris_profil,
                                   terapkan_profil)
from report_maker.frasa import isi_frasa, muat_frasa
from report_maker.isian import lengkapi_otomatis, periksa_isian
from report_maker.katalog import muat_kamus, periksa_placeholder
from report_maker.kondisi import terapkan_sebaris
from report_maker.terbilang import buat_turunan_gaya, format_nilai, generate_auto_terbilang, pecah_turunan

PUSTAKA = Path(__file__).resolve().parents[1] / "pustaka"
T = PUSTAKA / "template"
INDUK = T / "LP-Induk-Aset.docx"
_GAYA = re.compile(r"_(kapital|judul|kecil|awal)$")


def _sheet(berkas: str, sheet: str) -> dict[str, str]:
    ws = openpyxl.load_workbook(T / berkas)[sheet]
    return {format_nilai(k): format_nilai(v, format_nilai(k)) for k, v in ws.iter_rows(min_row=2, max_col=2,
                                                                                         values_only=True)
            if k and v not in (None, "")}


def _isi(tpl: bytes, data: dict) -> tuple[list[str], list[str]]:
    ph = collect_placeholders(Document(BytesIO(tpl)))
    dibutuhkan = ph | {_GAYA.sub("", p) for p in ph} | {d for p in ph if (d := pecah_turunan(p)[0])}
    d = dict(data)
    d.update({k: t.nilai for k, t in lengkapi_otomatis(d, dibutuhkan, format_spi=True).items()})
    tb, _ = generate_auto_terbilang(d, ph)
    d.update(tb)
    d.update(buat_turunan_gaya(d, ph))
    d.update(isi_frasa(muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes()),
                       {p for p in ph if p.startswith("frasa_")}, d).nilai)
    out, _, sisa = isi_dokumen(tpl, d, (), kondisi=True)
    doc = Document(BytesIO(out))
    baris = [p.text for p in doc.paragraphs] + [" | ".join(c.text for c in r.cells) for t in doc.tables
                                                 for r in t.rows]
    baris += [p.text for s in doc.sections for p in s.footer.paragraphs]
    assert bandingkan_format(template_setelah_kondisi(tpl, d), out) == []
    teks = "\n".join(baris)
    assert "{{" not in teks and not re.search(r"(?<!\{)\{[^{}]*\}(?!\})", teks)
    return [b for b in baris if b.strip()], sisa


def test_semua_placeholder_induk_ada_di_kamus():
    ph = collect_placeholders(Document(INDUK))
    df = periksa_placeholder(ph, muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes()))
    assert df["Status"].str.startswith("✅").all(), df[~df["Status"].str.startswith("✅")]
    assert pindai_kondisi(INDUK.read_bytes()).galat == []


@pytest.mark.parametrize("lama, sheet, tambah", [
    ("LP-SPI-Agunan", "Laporan", {}),
    ("LP-SPI-Agunan", "Laporan gudang", {}),
    ("LP-SPI-Lelang", "Laporan", {"tujuan_penugasan": "lelang"}),
    ("LP-SPI-Lelang", "Laporan tanah", {"tujuan_penugasan": "lelang"}),
    ("LP-SPI-Lelang", "Laporan hotel", {"tujuan_penugasan": "lelang"}),
])
def test_induk_identik_dengan_template_lama(lama, sheet, tambah):
    """Selama template lama masih ada: teks hasil induk harus sama persis."""
    if not (T / f"{lama}.docx").exists():
        pytest.skip("template lama sudah dihapus")
    data = _sheet(f"Contoh lembar kerja {lama}.xlsx", sheet)
    hasil_lama, _ = _isi((T / f"{lama}.docx").read_bytes(), data)
    hasil_induk, sisa = _isi(INDUK.read_bytes(), {**data, **tambah})
    assert hasil_induk == hasil_lama
    assert not sisa


def test_contoh_induk_jaminan_lelang_dan_usd():
    contoh = "Contoh lembar kerja LP-Induk-Aset.xlsx"
    jaminan, sisa = _isi(INDUK.read_bytes(), _sheet(contoh, "Laporan"))
    teks = "\n".join(jaminan)
    assert not sisa
    assert "indikasi nilai likuidasi" in teks and "EKS DEBITUR" not in teks
    assert "RUANG LINGKUP PENUGASAN" in teks and "dinyatakan dalam mata uang Rupiah" in teks
    assert "US$ " not in teks.replace("1 US$ =", "")

    lelang, sisa = _isi(INDUK.read_bytes(), _sheet(contoh, "Laporan lelang"))
    teks = "\n".join(lelang)
    assert not sisa
    assert "EKS DEBITUR" in teks and "RUANG LINGKUP PENILAIAN" in teks
    assert "indikasi nilai likuidasi" not in teks.lower() and "(*liquidation value*)" not in teks
    assert "liquidation value" in teks and "indicative" not in teks

    usd, sisa = _isi(INDUK.read_bytes(), _sheet(contoh, "Laporan US$"))
    teks = "\n".join(usd)
    assert not sisa
    assert "dinyatakan dalam mata uang Dollar Amerika Serikat" in teks
    assert "US$ 1.593.000,00" in teks and "SATU JUTA LIMA RATUS SEMBILAN PULUH TIGA RIBU DOLLAR AMERIKA SERIKAT" in teks
    assert "US$ 1.593.000,00 atau setara dengan Rp 26.118.600.000,00" in teks
    assert "Setara dalam US$\t1.593.000\t1.035.450" in teks
    assert "jika dinyatakan dalam mata uang Rupiah, setara dengan:" in teks


def test_usd_tidak_sepadan_dengan_rupiah_ditandai():
    data = {"nilai_pasar": "26118600000", "nilai_pasar_usd": "1500000", "kurs_usd": "16.392,00"}
    judul = [h.judul for h in periksa_isian(data, data)]
    assert any("tidak saling cocok" in j for j in judul)
    data["nilai_pasar_usd"] = "1593000"
    assert not any("tidak saling cocok" in h.judul for h in periksa_isian(data, data))


def test_evaluasi_sebagian_hanya_kunci_profil():
    doc = Document()
    doc.add_paragraph("{{#jika a}}X{{#jika b}}Y{{/jika}}{{#lain}}Z{{/jika}} {{#jika a & b}}AB{{/jika}}")
    doc.add_paragraph("{{#jika_tidak a}}")
    doc.add_paragraph("hilang")
    doc.add_paragraph("{{/jika}}")
    buf = BytesIO()
    doc.save(buf)
    hasil = Document(BytesIO(template_setelah_kondisi(buf.getvalue(), {"a": "ya"}, {"a"})))
    assert [p.text for p in hasil.paragraphs] == ["X{{#jika b}}Y{{/jika}} {{#jika a & b}}AB{{/jika}}"]
    assert terapkan_sebaris("{{#jika a}}A{{#lain}}-{{/jika}}", {}) == "-"
    tpl = INDUK.read_bytes()
    syarat = {k.syarat for k in pindai_kondisi(tpl).kondisi}
    data, hanya, isian = data_profil(Profil(tujuan="lelang"), syarat)
    assert "tujuan_penugasan" in hanya and isian == {"tujuan_penugasan": "lelang"}
    hasil = template_setelah_kondisi(tpl, data, hanya)
    sisa = {" ".join(k.syarat.split()) for k in pindai_kondisi(hasil).kondisi}
    assert not any("tujuan_penugasan" in s for s in sisa)
    assert "debitur_nama" in sisa and "luas_tanah" in sisa          # bukan kunci profil: tetap bersyarat


def _formulir(profil: Profil) -> dict:
    tpl = {"LP-Induk-Aset.docx": INDUK.read_bytes()}
    frasa = muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes())
    keb = kebutuhan_template(tpl, frasa)
    _, _, isian = data_profil(profil, keb.syarat)
    keb2 = kebutuhan_template(terapkan_profil(tpl, profil, keb.syarat), frasa)
    baris = tambah_baris_profil(susun_formulir(keb2, muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes())), isian)
    return {b.kunci: b for b in baris}


def test_profil_menyaring_formulir():
    jaminan = _formulir(Profil(tujuan="jaminan", bangunan=1, sarana=2))
    assert "debitur_nama" not in jaminan and "kreditur_asal" not in jaminan
    assert jaminan["tujuan_penugasan"].nilai == "jaminan"
    assert "nilai_pasar_usd" not in jaminan and "diskon_likuidasi" in jaminan
    assert "sarana2_nama" in jaminan and "sarana3_nama" not in jaminan
    assert "bangunan1_nama" in jaminan and "bangunan2_nama" not in jaminan
    assert jaminan["pemilik_nama"].status != "Otomatis bila kosong"

    lelang = _formulir(Profil(tujuan="lelang", likuidasi=False, usd=True, bangunan=0, sarana=0))
    assert lelang["tujuan_penugasan"].nilai == "lelang"
    assert "debitur_nama" in lelang and "keterangan_lelang" in lelang
    assert lelang["pemilik_nama"].status == "Otomatis bila kosong"
    assert "nilai_pasar_usd" in lelang and "diskon_likuidasi" not in lelang
    assert lelang["kurs_usd"].status == "Wajib" and jaminan["kurs_usd"].status != "Wajib"
    assert not any(k.startswith(("bangunan", "sarana")) for k in lelang)
    assert "np_bangunan" not in lelang and "np_sarana" not in lelang and "np_tanah" in lelang
