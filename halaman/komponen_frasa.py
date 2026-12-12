"""Pustaka frasa yang sedang dipakai: bawaan pustaka/frasa.xlsx, atau versi uji dari Pustaka template."""
from pathlib import Path

import streamlit as st

from report_maker.frasa import Frasa, muat_frasa

FILE_FRASA = Path(__file__).resolve().parent.parent / "pustaka" / "frasa.xlsx"
_KUNCI = "frasa_uji"   # (nama file, isi) — kunci non-widget: bertahan antar halaman


@st.cache_data(show_spinner=False)
def _muat(isi: bytes) -> Frasa:
    return muat_frasa(isi)


def simpan_frasa_uji(nama: str, isi: bytes) -> None:
    st.session_state[_KUNCI] = (nama, isi)


def hapus_frasa_uji() -> None:
    st.session_state.pop(_KUNCI, None)


def frasa_aktif() -> tuple[Frasa, str, str | None]:
    """(frasa, keterangan sumber, galat). Bila versi uji rusak, kembali ke bawaan."""
    if uji := st.session_state.get(_KUNCI):
        nama, isi = uji
        try:
            return _muat(isi), f"versi uji `{nama}`", None
        except Exception as e:  # noqa: BLE001 — tampilkan, pakai bawaan
            galat = f"Frasa versi uji `{nama}` tidak bisa dibaca ({e}); memakai bawaan."
    else:
        galat = None
    try:
        return _muat(FILE_FRASA.read_bytes()), "bawaan `pustaka/frasa.xlsx`", galat
    except Exception as e:  # noqa: BLE001
        return {}, "", f"Pustaka frasa tidak bisa dibaca: {e}"
