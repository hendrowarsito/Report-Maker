"""Template laporan lengkap POJK di pustaka/template: kamus lengkap dan bagian bersyarat benar."""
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
TEMPLATE = PUSTAKA / "template" / "LP-POJK-Properti.docx"

UMUM = {
    "nomor_laporan": "00001/2.0059-02/PI/01/0001/1/I/2027", "tanggal_laporan": "5 Januari 2027",
    "klien_nama": "PT Contoh Abadi Tbk", "klien_singkatan": "CAT", "klien_sebutan": "Perseroan",
    "klien_alamat_1": "Jl. Contoh No. 1", "klien_alamat_2": "Kebayoran", "klien_kota": "Jakarta",
    "klien_kode_pos": "12000", "klien_up": "Direksi", "klien_alamat": "Jl. Contoh No. 1, Jakarta",
    "nomor_proposal": "XA/P-0001/I/2027", "tanggal_proposal": "1 Desember 2026",
    "tanggal_penilaian": "31 Desember 2026", "tanggal_inspeksi": "3 Januari 2027", "kurs_usd": "16.000",
    "maksud_penilaian": "untuk keperluan transaksi", "tujuan_penilaian": "nilai pasar",
    "penilai_publik_nama": "Penilai Contoh", "penilai_publik_izin": "P-0.00.00000",
    "penilai_publik_sttd": "STTD-0", "penilai_publik_sttd_tanggal": "1 Januari 2026",
    "penilai_publik_kualifikasi": "Penilai Properti", "penilai_publik_mappi": "00-S-00000",
    "penilai_publik_jabatan": "Rekan", "penilai_publik_inisial": "XA", "inisial_pengetik": "ab",
    "reviewer_nama": "Reviewer Contoh", "reviewer_mappi": "00-T-00001",
    "pemilik_nama": "PT Pemilik Contoh", "pemilik_singkatan": "PPC",
    "alamat": "Jl. Obyek No. 2", "desa": "Desa A", "kecamatan": "Kecamatan B",
    "kabupaten": "Kabupaten C", "provinsi": "Provinsi D",
    "hbu_ringkas": "Industri", "nilai_pasar": "1500000000", "nilai_pasar_ribuan": "1.500.000",
    "rincian_nilai": "Tanah\t1.500.000", "daftar_data": "Sertifikat;\nGambar situasi;\nData pasar.",
    "rdg_tanggal": "1 Desember 2026", "rdg_keputusan": "mempertahankan", "bi_rate": "5%",
    "ekonomi_periode": "triwulan III 2026", "pertumbuhan_ekonomi": "5%", "inflasi_periode": "November 2026",
    "inflasi": "2%",
}
TANAH = {
    **UMUM, "obyek_judul": "tanah", "obyek_uraian": "2 bidang tanah", "pendekatan_penilaian": "pendekatan pasar",
    "luas_tanah": "2.000", "jumlah_bidang": "2", "jumlah_sertifikat": "2", "jenis_sertifikat": "SHGB",
    "daftar_sertifikat": "SHGB No. 1 seluas 1.000 m²;\nSHGB No. 2 seluas 1.000 m²", "zonasi": "industri",
    "hbu_penggunaan": "industri", "bentuk_tanah": "Persegi", "kontur_tanah": "Datar", "sifat_tanah": "Darat",
    "kdb": "60%",
}
BANGUNAN = {
    **UMUM, "obyek_judul": "bangunan", "obyek_uraian": "bangunan gedung", "obyek_komponen": "bangunan",
    "pendekatan_penilaian": "pendekatan biaya", "tipe_bangunan": "Gedung kantor", "tahun_dibangun": "2020",
    "penilai_publik_email": "penilai@contoh.test", "reviewer2_nama": "Reviewer Dua",
}


def _isi(data: dict) -> tuple[str, list[str], list[str]]:
    tpl = TEMPLATE.read_bytes()
    ph = collect_placeholders(Document(BytesIO(tpl)))
    tb, _ = generate_auto_terbilang(data, ph)
    d = {**data, **tb}
    d.update(buat_turunan_gaya(d, ph | {"obyek_judul_awal"}))
    d.update(isi_frasa(muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes()),
                       {p for p in ph if p.startswith("frasa_")}, d).nilai)
    out, _, sisa = isi_dokumen(tpl, d, (), kondisi=True)
    doc = Document(BytesIO(out))
    teks = "\n".join(p.text for p in doc.paragraphs)
    teks += "\n".join(p.text for s in doc.sections for p in s.first_page_header.paragraphs)
    teks += "\n".join(c.text for s in doc.sections for t in s.first_page_header.tables for c in t._cells)
    return teks, sisa, bandingkan_format(template_setelah_kondisi(tpl, d), out)


def test_semua_placeholder_template_ada_di_kamus():
    ph = collect_placeholders(Document(TEMPLATE))
    frasa = openpyxl.load_workbook(PUSTAKA / "frasa.xlsx")["Frasa"]
    for baris in frasa.iter_rows(min_row=2, values_only=True):
        ph |= set(re.findall(r"\{\{\s*([^#/{}]+?)\s*\}\}", str(baris[2] or "")))
    df = periksa_placeholder(ph, muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes()))
    assert df["Status"].str.startswith("✅").all(), df[~df["Status"].str.startswith("✅")]


def test_varian_tanah_pendekatan_pasar():
    teks, sisa, beda = _isi(TANAH)
    assert "Uji Aspek Hukum" in teks and "Pendekatan pasar (market approach)" in teks
    assert "Nilai Pasar = (BPB" not in teks and "BANGUNAN" not in teks
    assert "SHGB No. 2 seluas 1.000 m²" in teks
    assert "Kami tidak melakukan penyelidikan atas kondisi tanah" in teks
    assert "Reviewer Dua" not in teks
    assert "Koefisien Dasar Bangunan (KDB)" in teks and "Koefisien Lantai Bangunan" not in teks
    assert "SERATUS JUTA" not in teks and "SATU MILIAR LIMA RATUS JUTA RUPIAH" in teks
    # data uji sengaja minimal: placeholder kosong boleh tersisa, penanda bersyarat tidak
    assert not any(s.startswith(("#", "/")) for s in sisa) and "{{#" not in teks and beda == []


def test_varian_bangunan_pendekatan_biaya():
    teks, sisa, beda = _isi(BANGUNAN)
    assert "Nilai Pasar = (BPB" in teks and "Gedung kantor" in teks
    assert "Uji Aspek Hukum" not in teks and "Pendekatan pasar (market approach)" not in teks
    assert "Kami tidak melakukan penyelidikan atas kondisi tanah" not in teks
    assert "Reviewer Dua" in teks and "penilai@contoh.test" in teks
    # tanpa pengguna laporan terpisah → identitas pemberi tugas dipakai; kejadian penting → kalimat baku
    assert "tidak terdapat kejadian penting" in teks
    # data uji sengaja minimal: placeholder kosong boleh tersisa, penanda bersyarat tidak
    assert not any(s.startswith(("#", "/")) for s in sisa) and "{{#" not in teks and beda == []
