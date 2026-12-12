from io import BytesIO
from pathlib import Path

import openpyxl
import pytest

from report_maker.checks import build_placeholder_check
from report_maker.frasa import isi_frasa, kebutuhan_frasa, muat_frasa

PUSTAKA = Path(__file__).resolve().parents[1] / "pustaka"


def _xlsx(baris, kolom=("Kunci", "Syarat", "Teks", "Catatan")) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Frasa"
    ws.append(list(kolom))
    for b in baris:
        ws.append(list(b))
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


FRASA = muat_frasa(_xlsx([
    ("frasa_objek", "luas_bangunan", "Tanah {{luas_tanah}} m² dan bangunan {{luas_bangunan}} m² di {{frasa_lokasi}}.", ""),
    ("frasa_objek", "", "Tanah kosong {{luas_tanah}} m² di {{frasa_lokasi}}.", "bawaan"),
    ("frasa_lokasi", "", "{{alamat}}, {{kota}}", ""),
    ("frasa_hak", "jenis_hak = SHM", "Hak Milik", ""),
    ("frasa_hak", "jenis_hak = SHGB; HGB & kreditur", "Hak Guna Bangunan (dijaminkan)", ""),
    ("frasa_lantai", "luas_bangunan", "Bangunan{{#jika jumlah_lantai}} {{jumlah_lantai}} lantai{{/jika}}.", ""),
    ("frasa_lantai", "*", "(kosong)", ""),
    ("", "", "baris tanpa kunci diabaikan", ""),
]))


def test_muat_dan_kebutuhan():
    assert list(FRASA) == ["frasa_objek", "frasa_lokasi", "frasa_hak", "frasa_lantai"]
    assert FRASA["frasa_lantai"][1].teks == ""
    assert kebutuhan_frasa(FRASA, {"frasa_objek", "frasa_hak", "frasa_lantai", "nama"}) == {
        "luas_tanah", "luas_bangunan", "alamat", "kota", "jenis_hak", "kreditur", "jumlah_lantai",
    }


def test_pilih_baris_pertama_yang_cocok_dan_frasa_bersarang():
    data = {"luas_tanah": "250", "luas_bangunan": "0", "alamat": "Jl. Contoh 1", "kota": "Kota Contoh"}
    h = isi_frasa(FRASA, {"frasa_objek", "frasa_lantai"}, data)
    assert h.nilai["frasa_objek"] == "Tanah kosong 250 m² di Jl. Contoh 1, Kota Contoh."
    assert h.keterangan["frasa_objek"] == "Dari pustaka frasa (bawaan)"
    assert h.nilai["frasa_lantai"] == ""
    assert h.placeholder["frasa_objek"] == {"luas_tanah", "alamat", "kota"}

    data |= {"luas_bangunan": "126,00", "jumlah_lantai": "2"}
    h = isi_frasa(FRASA, {"frasa_objek", "frasa_lantai"}, data)
    assert h.nilai["frasa_objek"].startswith("Tanah 250 m² dan bangunan 126,00 m²")
    assert h.keterangan["frasa_objek"] == "Dari pustaka frasa (syarat: luas_bangunan)"
    assert h.nilai["frasa_lantai"] == "Bangunan 2 lantai."


def test_syarat_majemuk_tidak_cocok_dan_placeholder_kosong_dibiarkan():
    h = isi_frasa(FRASA, {"frasa_hak"}, {"jenis_hak": "HGB"})
    assert h.tidak_cocok == ["frasa_hak"] and "frasa_hak" not in h.nilai
    h = isi_frasa(FRASA, {"frasa_hak"}, {"jenis_hak": "hgb", "kreditur": "PT Bank Contoh"})
    assert h.nilai["frasa_hak"] == "Hak Guna Bangunan (dijaminkan)"
    h = isi_frasa(FRASA, {"frasa_objek"}, {"luas_tanah": "250"})
    assert h.nilai["frasa_objek"] == "Tanah kosong 250 m² di {{alamat}}, {{kota}}."


def test_kolom_wajib():
    with pytest.raises(ValueError, match="Teks"):
        muat_frasa(_xlsx([("a", "", "")], kolom=("Kunci", "Syarat", "Isi")))


def test_pustaka_bawaan_terbaca_dan_terdaftar_di_kamus():
    from report_maker.katalog import muat_kamus

    frasa = muat_frasa((PUSTAKA / "frasa.xlsx").read_bytes())
    kamus = muat_kamus((PUSTAKA / "kamus_data.xlsx").read_bytes())
    assert frasa and set(frasa) <= set(kamus.entri)
    # Setiap kunci punya baris bawaan, sehingga selalu ada kalimat yang terpilih
    for k, baris in frasa.items():
        assert baris[-1].syarat in ("", "*"), k
    # Placeholder di dalam frasa memakai nama baku kamus (atau akhiran gayanya)
    for ph in kebutuhan_frasa(frasa, set(frasa)):
        assert kamus.kunci_dasar(ph), ph


def test_status_frasa_sengaja_kosong():
    df = build_placeholder_check(
        {"frasa_lantai": ["a.docx"]}, {}, {"frasa_lantai": ""}, {},
        sumber_lain={"frasa_lantai": "Dari pustaka frasa (bawaan)"},
    )
    assert df.iloc[0]["Status"] == "✅ Dari pustaka frasa (bawaan) — sengaja kosong"
