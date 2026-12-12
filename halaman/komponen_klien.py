"""
Komponen bersama: memuat daftar proposal dan memilih klien + proposal.

Sumber (urutan prioritas):
1. File/link yang dimuat di Pustaka template → Data klien (berlaku untuk sesi ini).
2. `DAFTAR_PROPOSAL_URL` di .streamlit/secrets.toml (dimuat otomatis, cache 1 jam).
"""
from __future__ import annotations

import streamlit as st

from report_maker.klien import (
    Klien,
    baca_daftar_proposal,
    susun_klien,
    unduh_google_sheet,
)

_KUNCI_SESI = "daftar_proposal"  # bukan kunci widget: tetap ada saat pindah halaman


@st.cache_data(ttl=3600, show_spinner="Mengunduh daftar proposal…")
def unduh(url: str) -> bytes:
    return unduh_google_sheet(url)


@st.cache_data(show_spinner=False)
def susun(isi: bytes, nama_file: str) -> list[Klien]:
    return susun_klien(baca_daftar_proposal(isi, nama_file))


def url_tersimpan() -> str:
    try:
        return str(st.secrets.get("DAFTAR_PROPOSAL_URL", "")).strip()
    except Exception:  # secrets.toml tidak ada
        return ""


def simpan_sumber(isi: bytes, nama_file: str, keterangan: str) -> None:
    st.session_state[_KUNCI_SESI] = {"isi": isi, "nama": nama_file, "keterangan": keterangan}


def hapus_sumber() -> None:
    st.session_state.pop(_KUNCI_SESI, None)


def daftar_klien() -> tuple[list[Klien] | None, str]:
    """(daftar klien, keterangan sumber). None bila belum ada sumber atau gagal dibaca."""
    sumber = st.session_state.get(_KUNCI_SESI)
    if sumber:
        try:
            return susun(sumber["isi"], sumber["nama"]), sumber["keterangan"]
        except Exception as e:
            return None, f"Daftar proposal tidak bisa dibaca: {e}"
    url = url_tersimpan()
    if url:
        try:
            return susun(unduh(url), "daftar.csv"), "Google Sheet (secrets)"
        except Exception as e:
            return None, f"Google Sheet di secrets tidak bisa dibuka: {e}"
    return None, ""


def pilih_klien(daftar: list[Klien], kunci: str) -> tuple[Klien | None, dict[str, str]]:
    """Dropdown klien lalu proposal (default terbaru). Mengembalikan data placeholder."""
    c1, c2 = st.columns([2, 3])
    i_klien = c1.selectbox(
        "Klien",
        range(len(daftar)),
        index=None,
        format_func=lambda i: (f"{daftar[i].nama} ({daftar[i].singkatan})"
                               if daftar[i].singkatan else daftar[i].nama),
        placeholder=f"Pilih dari {len(daftar)} klien…",
        key=f"{kunci}_klien",
    )
    if i_klien is None:
        c2.selectbox("Proposal", [], placeholder="Pilih klien dulu", disabled=True,
                     key=f"{kunci}_proposal_kosong")
        return None, {}
    klien = daftar[i_klien]
    i_prop = c2.selectbox(
        "Proposal",
        range(len(klien.proposal)),
        format_func=lambda i: klien.proposal[i].label + (
            f" ({klien.proposal[i].revisi} revisi)" if klien.proposal[i].revisi > 1 else ""),
        key=f"{kunci}_proposal_{i_klien}",
        help="Alamat, UP, nomor dan tanggal diambil dari revisi terakhir proposal ini.",
    )
    return klien, klien.data(klien.proposal[i_prop])
