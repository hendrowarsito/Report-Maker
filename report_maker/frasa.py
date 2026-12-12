"""
Pustaka frasa (pustaka/frasa.xlsx, sheet "Frasa"): kalimat baku yang dipakai
banyak template, dirawat di satu tempat.

Satu kunci boleh punya beberapa baris. Baris pertama (dari atas) yang syaratnya
terpenuhi yang dipakai; Syarat kosong / "*" = bawaan. Teks boleh berisi
{{placeholder}} dan {{#jika …}}…{{/jika}} sebaris, bahkan {{frasa lain}}.

    Kunci          | Syarat            | Teks
    frasa_objek    | luas_bangunan     | Tanah seluas {{luas_tanah}} m² berikut bangunan …
    frasa_objek    |                   | Sebidang tanah kosong seluas {{luas_tanah}} m².
"""
import re
from dataclasses import dataclass
from io import BytesIO

import pandas as pd

from .kondisi import evaluasi, kunci_syarat, terapkan_sebaris

_POLA = re.compile(r"\{\{([^{}#/]+?)\}\}")
_KEDALAMAN = 5
# Tulis "(kosong)" di kolom Teks bila kalimatnya memang tidak perlu ada
KOSONG = "(kosong)"


@dataclass
class BarisFrasa:
    kunci: str
    syarat: str
    teks: str
    catatan: str = ""


Frasa = dict[str, list[BarisFrasa]]


def _sel(v) -> str:
    return "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v).strip()


def muat_frasa(xlsx: bytes) -> Frasa:
    df = pd.read_excel(BytesIO(xlsx), sheet_name="Frasa", dtype=object)
    df.columns = [_sel(c).casefold() for c in df.columns]
    for kolom in ("kunci", "teks"):
        if kolom not in df.columns:
            raise ValueError(f"Sheet Frasa harus punya kolom '{kolom.title()}'.")
    hasil: Frasa = {}
    for _, r in df.iterrows():
        kunci, teks = _sel(r["kunci"]), _sel(r["teks"])
        if not kunci or not teks:
            continue
        if teks.casefold() == KOSONG:
            teks = ""
        hasil.setdefault(kunci, []).append(BarisFrasa(
            kunci, _sel(r.get("syarat")), teks, _sel(r.get("catatan")),
        ))
    return hasil


def kebutuhan_frasa(frasa: Frasa, dipakai: set[str]) -> set[str]:
    """
    Semua nama data yang MUNGKIN dibutuhkan frasa yang dipakai template:
    placeholder di setiap barisnya dan kunci di syaratnya (termasuk frasa di dalam frasa).
    """
    hasil: set[str] = set()
    antre, dilihat = [k for k in dipakai if k in frasa], set()
    while antre:
        k = antre.pop()
        if k in dilihat:
            continue
        dilihat.add(k)
        for b in frasa[k]:
            if b.syarat not in ("", "*"):
                hasil.update(kunci_syarat(b.syarat))
            for m in re.finditer(r"\{\{\s*#(?:jika_tidak|jika)\s+([^{}]+?)\s*\}\}", b.teks):
                hasil.update(kunci_syarat(m.group(1)))
            for ph in _POLA.findall(b.teks):
                ph = ph.strip()
                if ph in frasa:
                    antre.append(ph)
                else:
                    hasil.add(ph)
    return hasil


def pilih_baris(frasa: Frasa, kunci: str, data: dict) -> BarisFrasa | None:
    for b in frasa.get(kunci, []):
        if evaluasi(b.syarat, data):
            return b
    return None


def _render(teks: str, frasa: Frasa, data: dict, kedalaman: int, dipakai: set[str]) -> str:
    teks = terapkan_sebaris(teks, data)

    def ganti(m: re.Match) -> str:
        nama = m.group(1).strip()
        if nama in frasa and kedalaman < _KEDALAMAN:
            b = pilih_baris(frasa, nama, data)
            return _render(b.teks, frasa, data, kedalaman + 1, dipakai) if b else m.group(0)
        dipakai.add(nama)
        nilai = data.get(nama, "")
        return str(nilai) if str(nilai) != "" else m.group(0)

    return _POLA.sub(ganti, teks)


@dataclass
class HasilFrasa:
    nilai: dict[str, str]              # kunci frasa → teks jadi
    keterangan: dict[str, str]         # kunci frasa → "Dari pustaka frasa (…)"
    tidak_cocok: list[str]             # kunci frasa tanpa baris yang syaratnya terpenuhi
    placeholder: dict[str, set[str]]   # kunci frasa → placeholder di teks terpilih


def isi_frasa(frasa: Frasa, kunci: set[str] | list[str], data: dict) -> HasilFrasa:
    """
    Pilih dan isi frasa untuk kunci yang dipakai template. Placeholder yang
    datanya kosong dibiarkan {{…}} agar terlihat sebagai sisa di dokumen.
    """
    hasil = HasilFrasa({}, {}, [], {})
    for k in sorted(kunci):
        if k not in frasa:
            continue
        b = pilih_baris(frasa, k, data)
        if b is None:
            hasil.tidak_cocok.append(k)
            continue
        dipakai: set[str] = set()
        hasil.nilai[k] = _render(b.teks, frasa, data, 0, dipakai)
        hasil.placeholder[k] = dipakai
        syarat = "bawaan" if b.syarat in ("", "*") else f"syarat: {b.syarat}"
        hasil.keterangan[k] = f"Dari pustaka frasa ({syarat})"
    return hasil
