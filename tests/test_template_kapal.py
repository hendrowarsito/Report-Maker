"""Template laporan kapal (SPI, penjaminan): nilai US$ + padanan Rupiah, atau Rupiah saja."""
import re
from io import BytesIO
from pathlib import Path

import openpyxl
from docx import Document

from report_maker.docx_engine import bandingkan_format, collect_placeholders, isi_dokumen, template_setelah_kondisi
from report_maker.formulir import kebutuhan_template, susun_formulir
from report_maker.frasa import isi_frasa, muat_frasa
from report_maker.isian import lengkapi_otomatis
from report_maker.katalog import muat_kamus, periksa_placeholder
from report_maker.terbilang import buat_turunan_gaya, generate_auto_terbilang, pecah_turunan

PUSTAKA = Path(__file__).resolve().parents[1] / "pustaka"
TEMPLATE = PUSTAKA / "template" / "LP-SPI-Kapal.docx"
CONTOH = PUSTAKA / "template" / "Contoh lembar kerja LP-SPI-Kapal.xlsx"
_GAYA = re.compile(r"_(kapital|judul|kecil|awal)$")


def _contoh(sheet: str) -> dict[str, str]:
    from report_maker.terbilang import format_nilai
    ws = openpyxl.load_workbook(CONTOH)[sheet]
    return {format_nilai(k): format_nilai(v, format_nilai(k)) for k, v in ws.iter_rows(min_row=2, values_only=True)
            if k and v not in (None, "")}


def _isi(data: dict) -> tuple[str, set[str]]:
    tpl = TEMPLATE.read_bytes()
    ph = collect_placeholders(Document(BytesIO(tpl)))
    dibutuhkan = ph | {_GAYA.sub("", p) for p in ph} | {d for p in ph if (d := pecah_turunan(p)[0])}
    d = dict(data)
    d.update({k: t.nilai for k, t in lengkapi_otomatis(d, dibutuhkan, format_spi=False).items()})
    tb, _ = generate_auto_terbilang(d, ph)
    d.update(tb)
    d.update(buat_turunan_gaya(d, ph))
    d.update(isi_frasa(muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes()),
                       {p for p in ph if p.startswith("frasa_")}, d).nilai)
    out, _, sisa = isi_dokumen(tpl, d, (), kondisi=True)
    doc = Document(BytesIO(out))
    teks = "\n".join(p.text for p in doc.paragraphs)
    teks += "\n" + "\n".join(p.text for s in doc.sections for p in s.footer.paragraphs)
    assert bandingkan_format(template_setelah_kondisi(tpl, d), out) == []
    assert "{{#" not in teks and not re.search(r"(?<!\{)\{[^{}]*\}(?!\})", teks)
    return teks, sisa


def test_semua_placeholder_template_ada_di_kamus():
    ph = collect_placeholders(Document(TEMPLATE))
    df = periksa_placeholder(ph, muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes()))
    assert df["Status"].str.startswith("✅").all(), df[~df["Status"].str.startswith("✅")]


def test_kapal_dalam_usd_dengan_padanan_rupiah():
    teks, sisa = _isi(_contoh("Laporan"))
    assert not sisa
    assert "US$ 2.450.000,00" in teks and "DUA JUTA EMPAT RATUS LIMA PULUH RIBU DOLLAR AMERIKA SERIKAT" in teks
    # Rupiah = US$ × kurs; likuidasi = 65% nilai pasar
    assert "Rp 40.160.400.000,00" in teks and "US$ 1.592.500,00" in teks and "Rp 26.104.260.000,00" in teks
    assert "dinyatakan dalam mata uang Dollar Amerika Serikat" in teks
    assert "1 US$ = Rp 16.392" in teks
    assert "KAPAL BULK CARRIER" in teks and "MV CONTOH SAMUDRA" in teks and "(eks Example Pioneer)" in teks
    assert "grosse akta No. 1234 tanggal 1 Maret 2020" in teks
    assert "SERTIFIKAT STATUTORY DAN KLASIFIKASI" in teks
    assert "sedang berada di perairan Pelabuhan Contoh, Jawa Timur dengan koordinat" in teks
    assert "Penilaian Aset Milik/Atas Nama PT Contoh Pelayaran Nusantara" in teks
    assert "2.450.000\t40.160.400\t1.592.500\t26.104.260" in teks


def test_kapal_dalam_rupiah_tanpa_data_opsional():
    teks, sisa = _isi(_contoh("Laporan tug boat"))
    assert not sisa
    assert "US$ " not in teks.replace("1 US$ =", "") and "1 US$ = Rp 16.392" in teks
    assert "dinyatakan dalam mata uang Rupiah" in teks
    assert "Rp 8.750.000.000,00" in teks and "Rp 5.687.500.000,00" in teks
    assert "pada tanggal 28 November 2026," in teks          # lanjut ke kalimat likuidasi
    assert "IMO" not in teks and "DWT" not in teks and "STATUTORY" not in teks and "eks" not in teks.lower().split()
    assert "8.750.000\t5.687.500" in teks


def test_nilai_pasar_saja_tanpa_likuidasi():
    data = {k: v for k, v in _contoh("Laporan").items() if k != "diskon_likuidasi"}
    teks, _ = _isi(data)
    assert "likuidasi" not in teks.lower()
    assert "Rp 40.160.400.000,00" in teks


def test_formulir_kapal():
    tpl = TEMPLATE.read_bytes()
    keb = kebutuhan_template({"k": tpl}, muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes()))
    baris = {b.kunci: b for b in susun_formulir(keb, muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes()))}
    assert baris["nilai_pasar"].status.startswith("Otomatis")
    assert baris["nilai_likuidasi_usd"].status.startswith("Otomatis")
    assert baris["pemilik_nama"].status.startswith("Otomatis")
    assert baris["kapal_kondisi"].pilihan
    assert "nilai_pasar_usd_resume" not in baris and "nilai_pasar_ribuan" not in baris
