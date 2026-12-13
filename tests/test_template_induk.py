"""Template induk aset (SPI): satu file untuk jaminan utang dan lelang, opsi nilai US$, profil laporan."""
import re
from io import BytesIO
from pathlib import Path

import openpyxl
import pytest
from docx import Document

from report_maker.docx_engine import (bandingkan_format, collect_placeholders, isi_dokumen, pindai_kondisi,
                                      placeholders_dari_bytes, template_setelah_kondisi)
from report_maker.formulir import (Profil, data_profil, kebutuhan_template, susun_formulir, tambah_baris_profil,
                                   terapkan_profil)
from report_maker.frasa import isi_frasa, kebutuhan_frasa, muat_frasa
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
    frasa = muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes())
    ph |= kebutuhan_frasa(frasa, {p for p in ph if p.startswith("frasa_")})     # placeholder di dalam frasa
    dibutuhkan = ph | {_GAYA.sub("", p) for p in ph} | {d for p in ph if (d := pecah_turunan(p)[0])}
    d = dict(data)
    # aturan aplikasi (halaman/placeholder.py): format SPI bila template memakai resume likuidasi
    fmt = "nilai_likuidasi_ribuan" in dibutuhkan
    d.update({k: t.nilai for k, t in lengkapi_otomatis(d, dibutuhkan, format_spi=fmt).items()})
    tb, _ = generate_auto_terbilang(d, ph)
    d.update(tb)
    d.update(buat_turunan_gaya(d, ph))
    d.update(isi_frasa(frasa, {p for p in ph if p.startswith("frasa_")}, d).nilai)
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
    ph = placeholders_dari_bytes(INDUK.read_bytes())          # blok ulang dibaca sebagai bangunan1_…
    df = periksa_placeholder(ph, muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes()))
    assert df["Status"].str.startswith("✅").all(), df[~df["Status"].str.startswith("✅")]
    assert pindai_kondisi(INDUK.read_bytes()).galat == []


@pytest.mark.parametrize("lama, sheet, tambah", [
    ("LP-SPI-Agunan", "Laporan", {}),
    ("LP-SPI-Agunan", "Laporan gudang", {}),
    ("LP-SPI-Lelang", "Laporan", {"tujuan_penugasan": "lelang"}),
    ("LP-SPI-Lelang", "Laporan tanah", {"tujuan_penugasan": "lelang"}),
    ("LP-SPI-Lelang", "Laporan hotel", {"tujuan_penugasan": "lelang"}),
    ("LP-POJK-Properti", "Laporan", {"standar_laporan": "SPI + POJK"}),
    ("LP-POJK-Properti", "Laporan bangunan", {"standar_laporan": "SPI + POJK"}),
    ("LP-SPI-Kapal", "Laporan", {"jenis_obyek": "kapal"}),
    ("LP-SPI-Kapal", "Laporan tug boat", {"jenis_obyek": "kapal"}),
])
def test_induk_identik_dengan_template_lama(lama, sheet, tambah):
    """Selama template lama masih ada: teks hasil induk harus sama persis."""
    if not (T / f"{lama}.docx").exists():
        pytest.skip("template lama sudah dihapus")
    contoh = {"LP-POJK-Properti": "LP-POJK"}.get(lama, lama)
    data = _sheet(f"Contoh lembar kerja {contoh}.xlsx", sheet)
    hasil_lama, sisa_lama = _isi((T / f"{lama}.docx").read_bytes(), data)
    hasil_induk, sisa = _isi(INDUK.read_bytes(), {**data, **tambah})
    assert hasil_induk == hasil_lama
    assert not sisa
    jumlah_seksi = lambda tpl, d: len(Document(BytesIO(isi_dokumen(tpl, d, (), kondisi=True)[0])).sections)  # noqa: E731
    assert jumlah_seksi(INDUK.read_bytes(), {**data, **tambah}) == jumlah_seksi((T / f"{lama}.docx").read_bytes(), data)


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
    assert "tujuan_penugasan" in hanya
    assert isian == {"tujuan_penugasan": "lelang", "jenis_obyek": "properti", "standar_laporan": "SPI"}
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


# ----------------------------------------------------------------------------- Tahap 2
CONTOH = "Contoh lembar kerja LP-Induk-Aset.xlsx"


def test_nilai_wajar_untuk_pelaporan_keuangan():
    baris, sisa = _isi(INDUK.read_bytes(), _sheet(CONTOH, "Laporan nilai wajar"))
    teks = "\n".join(baris)
    assert not sisa
    assert "Opini Nilai (Nilai Wajar)" in teks and "PSAK) 113" in teks
    assert "dikategorikan dalam Level 2 hierarki nilai wajar" in teks
    assert "atas nilai wajar (fair value) dari properti" in teks
    assert "likuidasi" not in teks.lower()
    # "nilai pasar" hanya tersisa di kalimat definisi yang memang menyebutnya
    sisa_np = [b for b in baris if "nilai pasar" in b.lower()]
    assert sisa_np and all("Dasar Nilai Selain Nilai Pasar" in b or "konsisten dengan nilai pasar" in b
                           for b in sisa_np), sisa_np


def test_pendapatan_dcf_dan_rekonsiliasi():
    baris, sisa = _isi(INDUK.read_bytes(), _sheet(CONTOH, "Laporan pendapatan"))
    teks = "\n".join(baris)
    assert not sisa
    assert "PENILAIAN DENGAN PENDEKATAN PENDAPATAN" in teks and "Pendekatan Pendapatan (Income Approach)" in teks
    assert "metode arus kas terdiskonto (discounted cash flow)" in teks
    assert "selama 10 (sepuluh) tahun dan didiskontokan ke tanggal penilaian dengan tingkat diskonto sebesar 11,5%" in teks
    assert "tingkat kapitalisasi akhir (terminal capitalization rate) sebesar 9%" in teks
    assert "Tingkat Kapitalisasi\n" not in teks + "\n"
    assert "REKONSILIASI NILAI" in teks and "Pendekatan biaya: 60%" in teks and "Pendekatan pendapatan: 40%" in teks


def test_pendapatan_saja_kapitalisasi_langsung_dengan_likuidasi():
    data = {**_sheet(CONTOH, "Laporan"), "pendekatan_penilaian": "pendekatan pendapatan (income approach)",
            "metode_pendapatan": "kapitalisasi langsung", "tingkat_kapitalisasi": "8,5%"}
    baris, sisa = _isi(INDUK.read_bytes(), data)
    teks = "\n".join(baris)
    assert not sisa
    assert "metode kapitalisasi langsung (direct capitalization)" in teks
    assert "Tingkat kapitalisasi yang digunakan dalam penilaian ini adalah sebesar 8,5%." in teks
    assert "Nilai Pasar = Pendapatan Operasional Bersih ÷ Tingkat Kapitalisasi" in teks
    assert "Mengumpulkan Data Penawaran/Transaksi Properti Pembanding" not in teks    # tanpa pendekatan pasar
    assert "Pendekatan yang digunakan dalam penilaian ini adalah pendekatan pasar" not in teks
    assert teks.count("Indikasi Nilai Likuidasi\n") >= 1                              # butir likuidasi tetap ada
    assert "REKONSILIASI" not in teks


def test_mesin_dan_kendaraan_tanpa_likuidasi():
    baris, sisa = _isi(INDUK.read_bytes(), _sheet(CONTOH, "Laporan mesin kendaraan"))
    teks = "\n".join(baris)
    assert not sisa
    assert "PENILAIAN MESIN DAN PERALATAN" in teks and "umur ekonomis (15 tahun)" in teks
    assert "PENILAIAN KENDARAAN" in teks and "Mobil boks Contoh 1.5, tahun 2022, B 9002 CTH" in teks
    assert "4.\tMesin dan Peralatan\t1.850.000" in teks and "5.\tKendaraan\t640.000" in teks
    assert "\t-\n" not in teks + "\n" and "likuidasi" not in teks.lower()


def test_periksa_tujuan_dan_pendapatan():
    judul = {h.judul: h for h in periksa_isian(
        {"tujuan_penugasan": "asuransi", "pendekatan_penilaian": "pendekatan pendapatan"}, {})}
    isi = " ".join(" ".join(h.rincian) for h in judul.values())
    assert "`tujuan_penugasan` = “asuransi”" in isi and "`tingkat_kapitalisasi`" in isi


def test_profil_kendaraan_dan_pendapatan_di_formulir():
    tanpa = _formulir(Profil(tujuan="transaksi", likuidasi=False))
    assert "rincian_kendaraan" not in tanpa and "np_kendaraan" not in tanpa and "diskon_likuidasi" not in tanpa
    dengan = _formulir(Profil(tujuan="pelaporan keuangan", likuidasi=False, kendaraan=True, peralatan=True,
                              pendekatan="pendekatan pasar (market approach) dan pendekatan pendapatan (income approach)"))
    assert {"rincian_kendaraan", "np_kendaraan", "rincian_peralatan", "np_peralatan"} <= set(dengan)
    assert {"metode_pendapatan", "tingkat_kapitalisasi", "tingkat_diskonto", "hierarki_nilai_wajar"} <= set(dengan)
    assert dengan["tujuan_penugasan"].nilai == "pelaporan keuangan"


# ----------------------------------------------------------------------------- POJK & kapal di induk
def test_profil_kapal_dan_pojk():
    properti = _formulir(Profil())
    assert properti["jenis_obyek"].nilai == "properti" and properti["standar_laporan"].nilai == "SPI"
    assert "kapal_nama" not in properti and "klien_nama_kapital" not in properti

    kapal = _formulir(Profil(jenis_obyek="kapal", usd=True, bangunan=0))
    assert kapal["jenis_obyek"].nilai == "kapal"
    assert "kapal_nama" in kapal and "grosse_akta_nomor" in kapal and "luas_tanah" not in kapal
    assert kapal["pemilik_nama"].status == "Otomatis bila kosong"

    pojk = _formulir(Profil(standar="SPI + POJK"))
    assert pojk["standar_laporan"].nilai == "SPI + POJK"
    assert "klien_nama_kapital" in pojk or "klien_bidang_usaha" in pojk
    assert "kapal_nama" not in pojk


def test_isian_otomatis_mengikuti_jenis_dan_standar():
    dib = {"jenis_obyek", "standar_laporan", "pemilik_nama", "kapal_nama", "rincian_nilai", "nilai_pasar"}
    data = {"klien_nama": "PT Contoh", "np_tanah": "1000000", "luas_tanah": "100"}
    properti = lengkapi_otomatis({**data, "jenis_obyek": "properti"}, dib)
    assert "pemilik_nama" not in properti                         # induk properti: pemilik tidak disalin
    assert properti["rincian_nilai"].nilai.startswith("-\tTanah (100 m²)")
    kapal = lengkapi_otomatis({**data, "jenis_obyek": "kapal"}, dib)
    assert kapal["pemilik_nama"].nilai == "PT Contoh"
    pojk = lengkapi_otomatis({**data, "standar_laporan": "SPI + POJK"}, dib)
    assert pojk["rincian_nilai"].nilai == "Tanah\t1.000"              # format POJK: tanpa nomor & luas
    judul = [b for h in periksa_isian({"jenis_obyek": "kapal", "standar_laporan": "SPI + POJK"}, {}) for b in h.rincian]
    assert any("format POJK hanya untuk properti" in b for b in judul)


def test_pemisah_seksi_ikut_dibuang_bila_tata_letaknya_sama():
    from docx.enum.section import WD_SECTION
    doc = Document()
    doc.add_paragraph("satu")
    doc.add_paragraph("{{#jika x}}")
    doc.add_paragraph("seksi khusus")
    doc.add_section(WD_SECTION.NEW_PAGE)        # pemisah: paragraf terakhir sebelum section baru
    doc.add_paragraph("{{/jika}}")
    doc.add_paragraph("dua")
    buf = BytesIO()
    doc.save(buf)
    ada = Document(BytesIO(isi_dokumen(buf.getvalue(), {"x": "ya"}, (), kondisi=True)[0]))
    tanpa = Document(BytesIO(isi_dokumen(buf.getvalue(), {}, (), kondisi=True)[0]))
    assert len(ada.sections) == 2 and len(tanpa.sections) == 1
    assert [p.text for p in tanpa.paragraphs if p.text] == ["satu", "dua"]


# ----------------------------------------------------------------------------- Sewa (nilai sewa pasar)
def test_sewa_metode_tingkat_pengembalian():
    baris, sisa = _isi(INDUK.read_bytes(), _sheet(CONTOH, "Laporan sewa"))
    teks = "\n".join(baris)
    assert not sisa
    assert "dasar nilai yang digunakan dalam penilaian ini adalah nilai sewa pasar (*market rent*)" in teks.replace(
        "(market rent)", "(*market rent*)")
    assert "Rp 2.089.488.000,00 per tahun" in teks and "RIBU RUPIAH PER TAHUN )" in teks
    assert "Opini Nilai (Nilai Sewa Pasar)" in teks and "PENENTUAN NILAI SEWA PASAR" in teks
    assert "Nilai Sewa = Nilai Properti × Tingkat Pengembalian Sewa" in teks and "Rp 26.118.600.000,00" in teks
    # uraian pendekatan tetap menghitung nilai pasar properti
    assert "Nilai Pasar = BPB – (BPB × Penyusutan/Depresiasi) + Nilai Pasar Tanah" in teks
    assert "likuidasi" not in teks.lower()


def test_sewa_metode_perbandingan_data_sewa():
    data = {**_sheet(CONTOH, "Laporan sewa"), "metode_sewa": "perbandingan data sewa",
            "pendekatan_penilaian": "pendekatan pasar (market approach)"}
    baris, sisa = _isi(INDUK.read_bytes(), data)
    teks = "\n".join(baris)
    assert not sisa
    assert "melalui perbandingan data sewa" in teks and "Nilai Sewa = Nilai Properti" not in teks
    assert "Tempel ringkasan perhitungan nilai sewa pasar tanah (data pembanding)" in teks


def test_profil_dan_periksa_sewa():
    sewa = _formulir(Profil(tujuan="sewa", likuidasi=False))
    assert sewa["tujuan_penugasan"].nilai == "sewa" and sewa["periode_sewa"].status == "Wajib"
    assert "metode_sewa" in sewa and "diskon_likuidasi" not in sewa and "hierarki_nilai_wajar" not in sewa
    assert "metode_sewa" not in _formulir(Profil())
    rincian = [b for h in periksa_isian({"tujuan_penugasan": "sewa", "diskon_likuidasi": "30%",
                                          "nilai_likuidasi": "1"}, {}) for b in h.rincian]
    assert any("periode_sewa" in b for b in rincian) and any("tingkat_pengembalian_sewa" in b for b in rincian)
    assert any("Tujuan sewa" in b and "likuidasi" in b for b in rincian)


def test_evaluasi_sebagian_dan_yang_pasti_salah():
    doc = Document()
    doc.add_paragraph("A{{#jika t ~ sewa & m ~ banding}}B{{/jika}}C{{#jika t ~ jual & m}}D{{/jika}}")
    buf = BytesIO()
    doc.save(buf)
    hasil = Document(BytesIO(template_setelah_kondisi(buf.getvalue(), {"t": "jual"}, {"t"})))
    assert hasil.paragraphs[0].text == "AC{{#jika t ~ jual & m}}D{{/jika}}"


# ----------------------------------------------------------------------------- Tanaman
def test_tanaman_pendekatan_biaya_dan_resume():
    baris, sisa = _isi(INDUK.read_bytes(), _sheet(CONTOH, "Laporan tanaman"))
    teks = "\n".join(baris)
    assert not sisa
    assert "PENILAIAN TANAMAN" in teks and "akumulasi biaya pembangunan tanaman" in teks
    assert "umur ekonomisnya (25 tahun)" in teks and "arus kas bersih" not in teks
    assert "Durian, tahun tanam 2018, 25 pohon, kondisi baik" in teks and "\nTANAMAN" in "\n" + teks
    assert "2.\tTanaman\t62.500\t40.625" in teks


def test_tanaman_pendekatan_pendapatan_dan_profil():
    data = {**_sheet(CONTOH, "Laporan tanaman"), "metode_tanaman": "pendekatan pendapatan",
            "harga_komoditas": "Rp 30.000/kg", "tingkat_diskonto_tanaman": "12%"}
    teks = "\n".join(_isi(INDUK.read_bytes(), data)[0])
    assert "nilai kini arus kas bersih" in teks and "(Rp 30.000/kg)" in teks and "sebesar 12%" in teks
    assert "akumulasi biaya pembangunan" not in teks
    ada = _formulir(Profil(tanaman=True))
    assert "rincian_tanaman" in ada and "np_tanaman" in ada and "metode_tanaman" in ada
    tanpa = _formulir(Profil())
    assert "rincian_tanaman" not in tanpa and "np_tanaman" not in tanpa
    rincian = [b for h in periksa_isian({"rincian_tanaman": "Durian", "metode_tanaman": "pendapatan"}, {})
               for b in h.rincian]
    assert any("np_tanaman" in b for b in rincian) and any("tingkat_diskonto_tanaman" in b for b in rincian)


# ----------------------------------------------------------------------------- Blok ulang (tahap 3)
def test_profil_bangunan_dan_sarana_tanpa_batas():
    f = _formulir(Profil(bangunan=5, sarana=6))
    assert "bangunan5_nama" in f and "bangunan6_nama" not in f
    assert "sarana6_nama" in f and "sarana7_nama" not in f
    assert f["bangunan5_nama"].status == "Wajib"
    assert not any(k.startswith(("bangunan_", "sarana_", "jumlah_bangunan", "jumlah_sarana")) for k in f)
