"""Laporan POJK multi obyek: bab I. Uraian Umum, lalu satu bab per obyek (II, III, …) berisi A–D."""
from report_maker.formulir import Profil, data_profil, kebutuhan_template, susun_formulir, terapkan_profil
from report_maker.frasa import muat_frasa
from report_maker.isian import periksa_isian, romawi
from report_maker.katalog import muat_kamus
from report_maker.terbilang import generate_auto_terbilang
from tests.test_multi_obyek import INDUK, PUSTAKA, _render, _sheet

SHEET = "Laporan hotel POJK multi"


def test_contoh_pojk_multi_bab_per_obyek():
    baris, sisa, d, temuan = _render(_sheet(SHEET))
    teks = "\n".join(baris)
    assert sisa == [] and "{{" not in teks
    # sampul & surat
    assert "KABUPATEN BEKASI, PROVINSI JAWA BARAT DAN KOTA CONTOH TIMUR, PROVINSI JAWA TENGAH" in baris
    assert "Nilai tersebut merupakan jumlah nilai pasar 3 (tiga) obyek dengan rincian sebagai berikut:" in baris
    assert "1. Hotel: dilengkapi dengan 1 (satu) buah dokumen kepemilikan tanah yaitu:" in baris
    # bab I lalu satu bab per obyek, masing-masing A–D
    assert "I.\tURAIAN UMUM" in baris
    bab = [b for b in baris if "\tPENILAIAN " in b and b.endswith(" DI")]
    assert bab == ["II.\tPENILAIAN HOTEL DI", "III.\tPENILAIAN HOTEL DI", "IV.\tPENILAIAN TANAH DI"]
    for judul in ("A.\tRINGKASAN EKSEKUTIF", "B.\tPENDEKATAN DAN PROSEDUR PENILAIAN", "C.\tURAIAN PENILAIAN",
                  "D.\tURAIAN OBYEK PENILAIAN"):
        assert baris.count(judul) == 3, judul
    # daftar isi & daftar obyek
    assert "IV.\tPenilaian Tanah" in teks
    assert "Tanah di Kabupaten Bekasi, Provinsi Jawa Barat." in baris
    # tiap bab memakai data & nilai obyeknya sendiri
    i2, i3, i4 = (baris.index(b) for b in bab)
    assert "Hotel memiliki kamar berjumlah 150 unit" in "\n".join(baris[i2:i3])
    assert "Hotel memiliki kamar berjumlah 96 unit" in "\n".join(baris[i3:i4])
    assert "Total\t\t100%\tRp 120.200.000.000,00" in baris[i3:i4]
    tanah = baris[i4:]
    assert "Pendekatan yang digunakan dalam penilaian ini adalah pendekatan pasar (market approach)." in tanah
    assert not any("WACC" in b or "kamar" in b for b in tanah)
    assert "Rp 27.000.000.000,00" in tanah
    # isian umum diwarisi per obyek; satu WACC untuk dua hotel
    assert d["obyek1_tingkat_diskonto"] == d["obyek2_tingkat_diskonto"] == "12,03%"
    assert d["obyek3_pendekatan_penilaian"] == "pendekatan pasar (market approach)"
    assert (d["obyek1_bab"], d["obyek3_bab"], d.get("obyek1_lanjut"), d["obyek2_lanjut"]) == ("II", "IV", None, "ya")
    assert not any("Angka" in str(h) or "jumlah_kamar" in str(h) or "multi obyek" in str(h) for h in temuan)


def test_nomor_daftar_mulai_ulang_per_bab():
    from docx import Document
    from docx.oxml.ns import qn
    from io import BytesIO
    from tests.test_multi_obyek import _render_bytes
    doc = Document(BytesIO(_render_bytes(_sheet(SHEET))))
    bab, ids = None, {}
    for p in doc.paragraphs:
        if p.text.endswith(" DI") and "\tPENILAIAN " in p.text:
            bab = p.text.split(".")[0]
        n = p._p.find(".//" + qn("w:numId"))
        if bab and n is not None:
            ids.setdefault(bab, set()).add(n.get(qn("w:val")))
    assert set(ids) == {"II", "III", "IV"}
    assert not (ids["II"] & ids["III"]) and not (ids["II"] & ids["IV"]) and not (ids["III"] & ids["IV"])


def test_romawi_dan_jumlah_obyek_bukan_rupiah():
    assert [romawi(n) for n in (1, 2, 4, 9, 14, 40)] == ["I", "II", "IV", "IX", "XIV", "XL"]
    tb, _ = generate_auto_terbilang({"jumlah_obyek": "3", "jumlah_obyek_kalimat": "3 (tiga)"},
                                    {"jumlah_obyek_kalimat"})
    assert "jumlah_obyek_kalimat" not in tb


def test_periksa_hotel_multi_per_obyek():
    data = {"multi_obyek": "ya", "jenis_obyek": "hotel", "standar_laporan": "SPI + POJK",
            "pendekatan_penilaian": "pendekatan pendapatan dan pendekatan biaya",
            "obyek1_np_tanah": "1", "obyek1_jumlah_kamar": "100", "obyek2_np_tanah": "1",
            "obyek3_np_tanah": "1", "obyek3_pendekatan_penilaian": "pendekatan pasar"}
    temuan = " ".join(str(h) for h in periksa_isian(data, data))
    assert "untuk obyek 2 " in temuan and "obyek 3" not in temuan and "hanya untuk properti" not in temuan


def test_formulir_pojk_multi():
    tpl = {"induk": INDUK.read_bytes()}
    frasa = muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes())
    kamus = muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes())
    keb = kebutuhan_template(tpl, frasa)
    profil = Profil(obyek=2, standar="SPI + POJK", jenis_obyek="hotel")
    data, _, _ = data_profil(profil, keb.syarat)
    assert data["multi_obyek"] == "ya" and data["jumlah_obyek"] == "2"
    keb2 = kebutuhan_template(terapkan_profil(tpl, profil, keb.syarat), frasa)
    f = {b.kunci: b for b in susun_formulir(keb2, kamus)}
    assert {"obyek1_uraian", "obyek2_uraian", "obyek2_hbu_ringkas", "obyek2_jumlah_kamar", "obyek2_np_tanah",
            "obyek2_np_ffe"} <= set(f)
    assert not {"obyek1_bab", "obyek2_lanjut", "daftar_obyek"} & set(f)
    assert f["obyek2_rf"].status.startswith("Otomatis") and "isian umum" in f["obyek2_rf"].petunjuk
    assert "rf" in f


def test_kunci_tak_terpakai_per_obyek():
    from report_maker.isian import kunci_tak_terpakai
    data = ["obyek1_alamat", "obyek2_alamat", "obyek3_np_tanah", "obyek2_indikasi_biaya", "bobot_pendapatan",
            "obyek2_salah_ketik", "kunci_lain"]
    assert kunci_tak_terpakai(data, {"obyek1_alamat", "alamat"}) == ["kunci_lain", "obyek2_salah_ketik"]


def test_judul_sampul_hotel():
    """Semua obyek hotel → LAPORAN PENILAIAN HOTEL; ada obyek lain (tanah kosong) → LAPORAN PENILAIAN PROPERTI."""
    def judul(data):
        return [b for b in _render(data)[0] if b.startswith("LAPORAN PENILAIAN")]
    assert judul(_sheet("Laporan hotel")) == ["LAPORAN PENILAIAN HOTEL"]
    assert judul(_sheet("Laporan hotel POJK")) == ["LAPORAN PENILAIAN HOTEL"]
    multi = _sheet(SHEET)
    assert judul(multi) == ["LAPORAN PENILAIAN PROPERTI"]
    dua_hotel = {k: v for k, v in multi.items() if not k.startswith("obyek3_")} | {"jumlah_obyek": "2"}
    assert judul(dua_hotel) == ["LAPORAN PENILAIAN HOTEL"]
    assert judul(_sheet("Laporan POJK")) == ["LAPORAN PENILAIAN PROPERTI"]
    assert judul(_sheet("Laporan mesin saja")) == ["LAPORAN PENILAIAN MESIN DAN PERALATAN"]


def test_hal_dan_footer_hotel():
    """Hal & footer ikut judul: Penilaian Hotel bila semua obyek hotel."""
    from docx import Document
    from io import BytesIO
    from tests.test_multi_obyek import _render_bytes

    def hal_footer(data):
        d = Document(BytesIO(_render_bytes(data)))
        ps = [p.text for p in d.paragraphs]
        hal = next(t for t in ps if t.startswith("Hal\t"))
        kaki = {p.text.split("\t")[0] for s in d.sections for p in s.footer.paragraphs if p.text.strip()}
        return hal, kaki
    assert hal_footer(_sheet("Laporan hotel")) == (
        "Hal\t:\tPenilaian Hotel yang Dikuasai oleh", {"Penilaian Hotel yang Dikuasai oleh PT Contoh Graha Wisata"})
    assert hal_footer(_sheet("Laporan hotel POJK")) == (
        "Hal\t:\tPenilaian Hotel Milik/Atas Nama", {"Penilaian Hotel Milik/Atas Nama PT Contoh Graha Wisata"})
    assert hal_footer(_sheet(SHEET)) == (
        "Hal\t:\tPenilaian Properti Milik/Atas Nama", {"Penilaian Properti Milik/Atas Nama PT Contoh Graha Wisata"})
