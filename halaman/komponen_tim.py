"""
Komponen bersama: master tim penilai dan pemilihan anggota per peran.

Sumber (urutan prioritas):
1. File/link yang dimuat di Pustaka template → Tim penilai (berlaku untuk sesi ini).
2. `DAFTAR_TIM_URL` di .streamlit/secrets.toml (dimuat otomatis, cache 1 jam).
"""
from __future__ import annotations

import streamlit as st

from report_maker.klien import unduh_google_sheet
from report_maker.tim import PERAN, Anggota, baca_master_tim, cari_inisial, data_peran

_KUNCI_SESI = "master_tim"  # bukan kunci widget: tetap ada saat pindah halaman


@st.cache_data(ttl=3600, show_spinner="Mengunduh master tim…")
def unduh_tim(url: str) -> bytes:
    return unduh_google_sheet(url)


@st.cache_data(show_spinner=False)
def _baca(isi: bytes, nama_file: str) -> list[Anggota]:
    return baca_master_tim(isi, nama_file)


def url_tim_tersimpan() -> str:
    try:
        return str(st.secrets.get("DAFTAR_TIM_URL", "")).strip()
    except Exception:  # secrets.toml tidak ada
        return ""


def simpan_tim(isi: bytes, nama_file: str, keterangan: str) -> None:
    st.session_state[_KUNCI_SESI] = {"isi": isi, "nama": nama_file, "keterangan": keterangan}


def hapus_tim() -> None:
    st.session_state.pop(_KUNCI_SESI, None)


def daftar_tim() -> tuple[list[Anggota] | None, str]:
    """(anggota, keterangan sumber). None bila belum ada sumber atau gagal dibaca."""
    if sumber := st.session_state.get(_KUNCI_SESI):
        try:
            return _baca(sumber["isi"], sumber["nama"]), sumber["keterangan"]
        except Exception as e:
            return None, f"Master tim tidak bisa dibaca: {e}"
    if url := url_tim_tersimpan():
        try:
            return _baca(unduh_tim(url), "tim.csv"), "Google Sheet (secrets)"
        except Exception as e:
            return None, f"Google Sheet tim di secrets tidak bisa dibuka: {e}"
    return None, ""


def pilih_tim(
    daftar: list[Anggota], peran: list[str], kunci: str, inisial_proposal: str = ""
) -> dict[str, str]:
    """
    Satu dropdown per peran. Penilai Publik disarankan dari inisial di nomor
    proposal (segmen terakhir) bila ada anggota dengan inisial itu.
    """
    data: dict[str, str] = {}
    kolom = st.columns(min(len(peran), 4) or 1)
    saran = cari_inisial(daftar, inisial_proposal)
    for i, p in enumerate(peran):
        bawaan = saran if p == "penilai_publik" else None
        pilih = kolom[i % len(kolom)].selectbox(
            PERAN.get(p, p),
            range(len(daftar)),
            index=bawaan,
            format_func=lambda j: daftar[j].label,
            placeholder="Pilih anggota…",
            # Kunci ikut saran: ganti proposal → saran baru berlaku
            key=f"{kunci}_{p}_{inisial_proposal if p == 'penilai_publik' else ''}",
            help=(f"Disarankan dari inisial {inisial_proposal} di nomor proposal."
                  if p == "penilai_publik" and saran is not None else None),
        )
        if pilih is not None:
            data |= data_peran(p, daftar[pilih])
    return data
