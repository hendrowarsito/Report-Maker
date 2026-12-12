"""Template laporan lengkap agunan (SPI): kamus lengkap dan bagian bersyarat benar."""
import re
from io import BytesIO
from pathlib import Path

import openpyxl
from docx import Document

from report_maker.docx_engine import bandingkan_format, collect_placeholders, isi_dokumen, template_setelah_kondisi
from report_maker.frasa import isi_frasa, muat_frasa
from report_maker.katalog import muat_kamus, periksa_placeholder
from report_maker.terbilang import buat_turunan_gaya, generate_auto_terbilang

PUSTAKA = Path(__file__).resolve().parents[1] / "pustaka"
TEMPLATE = PUSTAKA / "template" / "LP-SPI-Agunan.docx"

DASAR = {
    "klien_nama": "PT Bank Contoh Tbk", "klien_sebutan": "Bank", "klien_alamat": "Jl. Contoh No. 1, Jakarta",
    "pemilik_nama": "PT Debitur Contoh", "pemilik_singkatan": "DC", "pemilik_hubungan": "yang dikuasai oleh",
    "obyek_judul": "gudang", "obyek_uraian": "gudang di atas tanah seluas 1.000,00 m²",
    "alamat": "Jl. Gudang No. 2", "desa": "Kelurahan A", "kecamatan": "Kecamatan B", "kabupaten": "Kota C",
    "provinsi": "Provinsi D", "tanggal_penilaian": "1 Desember 2026",
    "pendekatan_penilaian": "pendekatan biaya yang di dalamnya termasuk pendekatan pasar",
    "komponen_biaya": "bangunan", "luas_tanah": "1.000,00", "nilai_pasar": "2000000000",
    "bangunan1_nama": "Gudang Utama", "bangunan1_tipe": "Gudang",
}


def _isi(data: dict) -> tuple[str, list[str]]:
    tpl = TEMPLATE.read_bytes()
    ph = collect_placeholders(Document(BytesIO(tpl)))
    tb, _ = generate_auto_terbilang(data, ph)
    d = {**data, **tb}
    d.update(buat_turunan_gaya(d, ph))
    d.update(isi_frasa(muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes()),
                       {p for p in ph if p.startswith("frasa_")}, d).nilai)
    out, _, sisa = isi_dokumen(tpl, d, (), kondisi=True)
    doc = Document(BytesIO(out))
    teks = "\n".join(p.text for p in doc.paragraphs)
    teks += "\n" + "\n".join(p.text for s in doc.sections for p in s.footer.paragraphs)
    assert bandingkan_format(template_setelah_kondisi(tpl, d), out) == []
    assert not any(s.startswith(("#", "/")) for s in sisa) and "{{#" not in teks
    # kurung kurawal tunggal = penanda yang rusak saat pembuatan template
    assert not re.search(r"(?<!\{)\{[^{}]*\}(?!\})", teks)
    return teks, sisa


def test_semua_placeholder_template_ada_di_kamus():
    ph = collect_placeholders(Document(TEMPLATE))
    frasa = openpyxl.load_workbook(PUSTAKA / "frasa.xlsx")["Frasa"]
    for baris in frasa.iter_rows(min_row=2, values_only=True):
        ph |= set(re.findall(r"\{\{\s*([^#/{}]+?)\s*\}\}", str(baris[2] or "")))
    df = periksa_placeholder(ph, muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes()))
    assert df["Status"].str.startswith("✅").all(), df[~df["Status"].str.startswith("✅")]


def test_agunan_dengan_likuidasi_dan_asumsi_khusus():
    teks, _ = _isi({**DASAR, "nilai_likuidasi": "1300000000",
                    "asumsi_khusus": "Hak atas tanah dianggap telah diperpanjang.\nNilai tidak berlaku bila tidak.",
                    "asumsi_khusus_ringkas": "dengan asumsi khusus bahwa hak atas tanah telah diperpanjang",
                    "form_order_nomor": "FO-1", "form_order_tanggal": "1 November 2026"})
    assert "indikasi nilai likuidasi (indicative liquidation value)" in teks
    assert "SATU MILIAR TIGA RATUS JUTA RUPIAH" in teks
    assert "Asumsi dan Asumsi Khusus" in teks and "Hak atas tanah dianggap telah diperpanjang." in teks
    assert "pada tanggal 1 Desember 2026 dengan asumsi khusus bahwa hak atas tanah telah diperpanjang, dan:" in teks
    assert "form order No. FO-1 tanggal 1 November 2026 dan proposal" in teks
    assert "Penilaian Properti yang Dikuasai oleh PT Debitur Contoh" in teks
    assert "Nilai Pasar = BPB – (BPB × Penyusutan/Depresiasi) + Nilai Pasar Tanah" in teks
    assert "Gudang Utama" in teks and "Pendekatan Pasar (Market Approach)" in teks


def test_nilai_pasar_saja_tanpa_likuidasi_dan_milik_sendiri():
    teks, _ = _isi({**DASAR, "pemilik_hubungan": "milik", "pendekatan_penilaian": "pendekatan biaya"})
    assert "likuidasi" not in teks.lower()
    assert "Asumsi-Asumsi dan Kondisi Pembatas" in teks and "Asumsi dan Asumsi Khusus" not in teks
    assert "Penilaian Properti Milik PT Debitur Contoh" in teks
    assert "pada tanggal 1 Desember 2026." in teks
    assert "Pendekatan Pasar (Market Approach)" not in teks and "form order" not in teks
    assert "dipilih mengingat bahwa inspeksi" in teks


def test_bangunan_dan_sarana_pelengkap_opsional():
    teks, _ = _isi({**DASAR, "bangunan2_nama": "Kantor Gudang", "sarana1_nama": "Pagar Keliling",
                    "sarana1_tipe": "Bata", "sarana1_panjang": "100,00"})
    assert "Kantor Gudang" in teks and "SARANA PELENGKAP LAINNYA" in teks and "Panjang efektif" in teks
    tanpa, _ = _isi({k: v for k, v in DASAR.items() if not k.startswith("bangunan")})
    assert "Gudang Utama" not in tanpa and "SARANA PELENGKAP LAINNYA" not in tanpa
    assert "Sangat baik" not in tanpa and "Kondisi*)" not in tanpa
