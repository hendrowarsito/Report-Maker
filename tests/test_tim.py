from io import BytesIO

import pandas as pd
import pytest

from report_maker.tim import baca_master_tim, cari_inisial, data_peran, peran_dipakai


def _xlsx(baris: list[dict]) -> bytes:
    out = BytesIO()
    with pd.ExcelWriter(out) as w:
        pd.DataFrame({"catatan": ["sheet lain"]}).to_excel(w, sheet_name="Info", index=False)
        pd.DataFrame(baris).to_excel(w, sheet_name="Tim", index=False)
    return out.getvalue()


TIM = [
    {"Nama Lengkap": "Penilai Contoh A", "Inisial": "xa", "Jabatan": "Penilai Publik",
     "No. MAPPI": "00-S-00001", "No RMK": "RMK-0000.00001", "No. Izin": "P-0.00.00001"},
    {"Nama Lengkap": "Surveyor Contoh B", "Inisial": "XB", "Jabatan": "Surveyor",
     "No. MAPPI": "00-T-00002", "No RMK": None, "No. Izin": None},
    {"Nama Lengkap": "surveyor contoh b", "Inisial": "XB2"},   # ganda → diabaikan
    {"Nama Lengkap": None, "Inisial": "ZZ"},                   # tanpa nama → diabaikan
]


def test_baca_master_dengan_sinonim_kolom():
    tim = baca_master_tim(_xlsx(TIM), "tim.xlsx")
    assert [a.nama for a in tim] == ["Penilai Contoh A", "Surveyor Contoh B"]
    assert tim[0].data == {
        "nama": "Penilai Contoh A", "inisial": "xa", "jabatan": "Penilai Publik",
        "mappi": "00-S-00001", "rmk": "RMK-0000.00001", "izin": "P-0.00.00001",
    }
    assert tim[1].label == "Surveyor Contoh B (XB · Surveyor)"


def test_csv_tanpa_kolom_nama():
    with pytest.raises(ValueError, match="nama"):
        baca_master_tim("orang,mappi\nA,1\n".encode(), "tim.csv")


def test_peran_dan_data_peran():
    ph = {"reviewer_nama", "reviewer_mappi_kapital", "surveyor1_rmk", "penilai_publik_izin",
          "klien_nama", "surveyor3_nama"}
    assert peran_dipakai(ph) == ["penilai_publik", "reviewer", "surveyor1"]
    tim = baca_master_tim(_xlsx(TIM), "tim.xlsx")
    assert data_peran("surveyor1", tim[1]) == {
        "surveyor1_nama": "Surveyor Contoh B", "surveyor1_inisial": "XB",
        "surveyor1_jabatan": "Surveyor", "surveyor1_mappi": "00-T-00002",
    }
    assert data_peran("reviewer", None) == {}


def test_cari_inisial_dari_nomor_proposal():
    from report_maker.klien import pecah_nomor

    tim = baca_master_tim(_xlsx(TIM), "tim.xlsx")
    inisial = pecah_nomor("260101.001/SRR-JK/SPN-A/KCA/XA")["inisial"]
    assert cari_inisial(tim, inisial) == 0
    assert cari_inisial(tim, "QQ") is None and cari_inisial(tim, "") is None


def test_kamus_memuat_semua_peran():
    from pathlib import Path

    from report_maker.katalog import muat_kamus
    from report_maker.tim import PERAN

    kamus = muat_kamus((Path(__file__).resolve().parents[1] / "pustaka" / "kamus_data.xlsx").read_bytes())
    for p in PERAN:
        assert f"{p}_nama" in kamus.entri, p
