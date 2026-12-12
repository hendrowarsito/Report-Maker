"""
Master tim penilai: satu baris per orang, dipilih per peran di Mode placeholder.

Kolom (judul bebas huruf besar/kecil): nama (wajib), inisial, mappi, rmk, dan
kolom lain apa pun (mis. jabatan, izin). Setiap kolom menjadi placeholder
<peran>_<kolom>: memilih Reviewer = "Nama A" mengisi {{reviewer_nama}},
{{reviewer_mappi}}, {{reviewer_rmk}}, {{reviewer_jabatan}}, ….

Data orang sungguhan TIDAK disimpan di repo: master dimuat dari Google Sheet
(secret DAFTAR_TIM_URL) atau file yang di-upload di Pustaka template.
"""
import io
import re
from dataclasses import dataclass, field

import pandas as pd

from .klien import _nama_kolom, _teks

# Peran yang dikenali (urutan tampil). Tambahkan di sini bila template memakai peran baru.
PERAN = {
    "penilai_publik": "Penilai Publik",
    "reviewer": "Reviewer",
    "reviewer2": "Reviewer 2",
    "reviewer3": "Reviewer 3",
    "surveyor1": "Surveyor 1",
    "surveyor2": "Surveyor 2",
}

# Judul kolom yang sering dipakai → nama kolom baku
_SINONIM = {
    "nama_lengkap": "nama", "nama_penilai": "nama",
    "no_mappi": "mappi", "nomor_mappi": "mappi", "mappi_no": "mappi", "no_anggota_mappi": "mappi",
    "no_rmk": "rmk", "nomor_rmk": "rmk", "no_register": "rmk", "register": "rmk",
    "no_izin": "izin", "nomor_izin": "izin", "izin_penilai": "izin", "no_izin_penilai": "izin",
    "kode": "inisial", "singkatan": "inisial",
    "no_sttd": "sttd", "nomor_sttd": "sttd", "sttd_no": "sttd", "tanggal_sttd": "sttd_tanggal",
    "e_mail": "email", "alamat_email": "email",
}


@dataclass
class Anggota:
    nama: str
    data: dict[str, str] = field(default_factory=dict)   # kolom → nilai (termasuk nama)

    @property
    def inisial(self) -> str:
        return self.data.get("inisial", "")

    @property
    def label(self) -> str:
        tambahan = [x for x in (self.inisial, self.data.get("jabatan", "")) if x]
        return f"{self.nama} ({' · '.join(tambahan)})" if tambahan else self.nama


def baca_master_tim(isi: bytes, nama_file: str = "tim.csv") -> list[Anggota]:
    if nama_file.lower().endswith((".xlsx", ".xlsm", ".xls")):
        semua = pd.read_excel(io.BytesIO(isi), sheet_name=None, dtype=object)
        df = next(
            (d for d in semua.values() if "nama" in {_baku(c) for c in d.columns}),
            next(iter(semua.values())),
        )
    else:
        df = pd.read_csv(io.BytesIO(isi), dtype=object, encoding="utf-8-sig")
    df = df.rename(columns=_baku)
    if "nama" not in df.columns:
        raise ValueError("Kolom 'nama' tidak ditemukan. Kolom yang ada: " + ", ".join(map(str, df.columns)))
    df = df.loc[:, [c for c in df.columns if c and not c.startswith("unnamed")]]
    df = df.loc[:, ~df.columns.duplicated()]
    hasil, dilihat = [], set()
    for _, r in df.iterrows():
        data = {k: _teks(v) for k, v in r.items()}
        nama = data.get("nama", "")
        if not nama or nama.casefold() in dilihat:
            continue
        dilihat.add(nama.casefold())
        hasil.append(Anggota(nama, {k: v for k, v in data.items() if v}))
    return hasil


def _baku(judul) -> str:
    k = _nama_kolom(judul)
    return _SINONIM.get(k, k)


def peran_dipakai(placeholders) -> list[str]:
    """Peran yang placeholdernya ada di template: {{reviewer_nama}} → reviewer."""
    pola = re.compile(r"^(%s)_[a-z0-9_]+$" % "|".join(sorted(map(re.escape, PERAN), key=len, reverse=True)))
    ada = {m.group(1) for ph in placeholders if (m := pola.match(ph.lower()))}
    return [p for p in PERAN if p in ada]


def data_peran(peran: str, anggota: Anggota | None) -> dict[str, str]:
    if anggota is None:
        return {}
    return {f"{peran}_{k}": v for k, v in anggota.data.items() if v}


def cari_inisial(daftar: list[Anggota], inisial: str) -> int | None:
    """Indeks anggota dengan inisial tersebut (mis. dari segmen akhir nomor proposal)."""
    if not inisial:
        return None
    for i, a in enumerate(daftar):
        if a.inisial and a.inisial.casefold() == inisial.casefold():
            return i
    return None
