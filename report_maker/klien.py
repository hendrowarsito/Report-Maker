"""
Data master klien dari daftar proposal (Google Sheet / Excel / CSV).

Satu baris daftar proposal = satu file proposal (DR00, DR01, … FR01). Modul ini
mengelompokkan baris per pemberi tugas, memilih revisi terakhir tiap nomor
proposal, dan menghasilkan nilai placeholder baku: {{klien_nama}},
{{klien_singkatan}}, {{klien_alamat}}, {{nomor_proposal}}, dst.

Kolom fee sengaja tidak dibaca: data master klien tidak membutuhkannya.
"""
from __future__ import annotations

import io
import re
import urllib.request
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime

import pandas as pd

# Kolom daftar proposal yang dipakai (nama kolom dinormalkan: huruf kecil, spasi → _)
KOLOM_DIPAKAI = (
    "pembuatan_file", "nama_file", "no_proposal", "tanggal_proposal", "pemberi_tugas",
    "alamat_1", "alamat_2", "kota", "kode_pos", "up", "penugasan",
)
KOLOM_WAJIB = ("no_proposal", "pemberi_tugas")

# Huruf kode jasa pada nomor proposal: .../SPN-AB/... = penilaian aset + bisnis
KODE_JASA = {
    "A": "Penilaian aset",
    "B": "Penilaian bisnis",
    "F": "Pendapat kewajaran",
    "S": "Studi kelayakan",
}

# Placeholder yang diisi dari daftar proposal (urutan tampilan)
KUNCI_KLIEN = (
    "klien_nama", "klien_singkatan", "klien_alamat", "klien_alamat_1", "klien_alamat_2",
    "klien_kota", "klien_kode_pos", "klien_up", "nomor_proposal", "tanggal_proposal",
    "penugasan_jasa",
)

_BULAN = {
    "januari": 1, "februari": 2, "maret": 3, "april": 4, "mei": 5, "juni": 6, "juli": 7,
    "agustus": 8, "september": 9, "oktober": 10, "november": 11, "desember": 12,
}


# ---------------------------------------------------------------------------
# Membaca sumber
# ---------------------------------------------------------------------------
def url_ekspor_csv(url: str) -> str:
    """Link Google Sheet (edit / share / publish) → link unduh CSV."""
    url = url.strip()
    if "/spreadsheets/d/e/" in url:  # "Publikasikan ke web"
        dasar = re.sub(r"/pub(html)?.*$", "", url.split("?")[0])
        gid = re.search(r"[?&#]gid=(\d+)", url)
        return f"{dasar}/pub?output=csv" + (f"&gid={gid.group(1)}" if gid else "")
    m = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", url)
    if not m:
        raise ValueError("Bukan link Google Sheet (harus memuat /spreadsheets/d/...).")
    gid = re.search(r"[?&#]gid=(\d+)", url)
    return (f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=csv"
            + (f"&gid={gid.group(1)}" if gid else ""))


def unduh_google_sheet(url: str, timeout: int = 30) -> bytes:
    """Unduh daftar proposal sebagai CSV. Sheet harus bisa dibuka lewat link."""
    req = urllib.request.Request(url_ekspor_csv(url), headers={"User-Agent": "report-maker"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        isi = resp.read()
        jenis = resp.headers.get("Content-Type", "")
    if "text/html" in jenis or isi.lstrip()[:15].lower().startswith((b"<!doctype", b"<html")):
        raise ValueError(
            "Google mengembalikan halaman login, bukan data. Sheet belum bisa dibuka "
            "lewat link — atur berbagi ke 'Siapa saja yang memiliki link: Viewer', "
            "atau unduh sebagai .xlsx lalu upload."
        )
    return isi


def _nama_kolom(nama) -> str:
    return re.sub(r"[^a-z0-9]+", "_", str(nama).strip().lower()).strip("_")


def baca_daftar_proposal(isi: bytes, nama_file: str = "daftar.csv") -> pd.DataFrame:
    """CSV/XLSX daftar proposal → DataFrame berisi KOLOM_DIPAKAI (semua teks)."""
    if nama_file.lower().endswith((".xlsx", ".xlsm", ".xls")):
        semua = pd.read_excel(io.BytesIO(isi), sheet_name=None, dtype=object)
        df = next(
            (d for d in semua.values() if {_nama_kolom(c) for c in d.columns} >= set(KOLOM_WAJIB)),
            next(iter(semua.values())),
        )
    else:
        df = pd.read_csv(io.BytesIO(isi), dtype=object, encoding="utf-8-sig")
    df = df.rename(columns=_nama_kolom)
    kurang = [k for k in KOLOM_WAJIB if k not in df.columns]
    if kurang:
        raise ValueError(
            f"Kolom {', '.join(kurang)} tidak ditemukan. Kolom yang ada: "
            + ", ".join(map(str, df.columns))
        )
    df = df[[k for k in KOLOM_DIPAKAI if k in df.columns]].copy()
    for k in KOLOM_DIPAKAI:
        if k not in df.columns:
            df[k] = ""
    return df.map(_teks)[list(KOLOM_DIPAKAI)]


def _teks(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():  # kode pos 12190.0 dari Excel
        return str(int(v))
    if isinstance(v, (datetime, pd.Timestamp)):
        return tanggal_indonesia(v.date())
    if isinstance(v, date):
        return tanggal_indonesia(v)
    return re.sub(r"\s+", " ", str(v)).strip()


# ---------------------------------------------------------------------------
# Tanggal & nomor
# ---------------------------------------------------------------------------
def tanggal_indonesia(d: date) -> str:
    nama = [b.capitalize() for b in _BULAN]
    return f"{d.day} {nama[d.month - 1]} {d.year}"


def baca_tanggal(teks: str) -> date | None:
    """'7 Januari 2025' / '03 Februari 2026' / '2025-01-07' → date."""
    teks = (teks or "").strip()
    m = re.fullmatch(r"(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", teks)
    if m and m.group(2).lower() in _BULAN:
        try:
            return date(int(m.group(3)), _BULAN[m.group(2).lower()], int(m.group(1)))
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2}).*", teks)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def pecah_nomor(nomor: str) -> dict[str, str]:
    """'250107.001/SRR-JK/SPN-AB/GEAR/OR' → kode_jasa AB, singkatan GEAR, inisial OR."""
    bagian = [b.strip() for b in (nomor or "").split("/")]
    if len(bagian) < 5:
        return {"kode_jasa": "", "singkatan": "", "inisial": ""}
    jasa = re.sub(r"^SPN-?", "", bagian[2].upper())
    return {"kode_jasa": jasa, "singkatan": bagian[3].upper(), "inisial": bagian[4].upper()}


def kunci_nama(nama: str) -> str:
    """
    Kunci pengelompokan nama pemberi tugas. Tanda baca, 'PT', 'Tbk' dan 'Persero'
    diabaikan: 'PT. Contoh (Persero) Tbk.' = 'PT CONTOH' = 'CONTOH TBK'.
    """
    kata = re.sub(r"[^A-Z0-9&]+", " ", (nama or "").upper()).split()
    return " ".join(k for k in kata if k not in {"PT", "TBK", "PERSERO"})


# ---------------------------------------------------------------------------
# Struktur data
# ---------------------------------------------------------------------------
@dataclass
class Proposal:
    nomor: str
    tanggal: str
    pemberi_tugas: str
    alamat_1: str = ""
    alamat_2: str = ""
    kota: str = ""
    kode_pos: str = ""
    up: str = ""
    penugasan: str = ""
    judul: str = ""          # dari nama file, mis. "Penilaian Tanah Cianjur"
    revisi: int = 1          # jumlah baris (DR/FR) dengan nomor ini
    _urut: tuple = field(default=(), repr=False)

    @property
    def kode_jasa(self) -> str:
        return pecah_nomor(self.nomor)["kode_jasa"]

    @property
    def label(self) -> str:
        isi = self.judul or self.penugasan
        return f"{self.nomor} · {self.tanggal}" + (f" · {isi}" if isi else "")

    @property
    def alamat(self) -> str:
        akhir = " ".join(x for x in (self.kota, self.kode_pos) if x)
        return ", ".join(x for x in (self.alamat_1, self.alamat_2, akhir) if x)


@dataclass
class Klien:
    nama: str
    singkatan: str
    proposal: list[Proposal]  # terbaru lebih dulu

    @property
    def terbaru(self) -> Proposal:
        return self.proposal[0]

    def data(self, proposal: Proposal | None = None) -> dict[str, str]:
        """Nilai placeholder dari klien + proposal yang dipilih (default: terbaru)."""
        p = proposal or self.terbaru
        nilai = {
            "klien_nama": self.nama,
            "klien_singkatan": self.singkatan,
            "klien_alamat": p.alamat,
            "klien_alamat_1": p.alamat_1,
            "klien_alamat_2": p.alamat_2,
            "klien_kota": p.kota,
            "klien_kode_pos": p.kode_pos,
            "klien_up": p.up,
            "nomor_proposal": p.nomor,
            "tanggal_proposal": p.tanggal,
            "penugasan_jasa": p.penugasan,
        }
        return {k: v for k, v in nilai.items() if v}


def _judul_dari_file(nama_file: str) -> str:
    """'250305.002-SPN-A-Bank X-Penilaian Tanah Cianjur-OR-SPI-DR01.pdf' → 'Penilaian Tanah Cianjur'."""
    bagian = re.sub(r"\.pdf$", "", nama_file or "", flags=re.I).split("-")
    return bagian[4].strip() if len(bagian) >= 6 else ""


def susun_klien(df: pd.DataFrame) -> list[Klien]:
    """DataFrame daftar proposal → daftar klien (urut nama), proposal terbaru dulu."""
    per_klien: dict[str, list[tuple[tuple, dict]]] = {}
    for idx, baris in enumerate(df.to_dict("records")):
        nama, nomor = baris["pemberi_tugas"], baris["no_proposal"]
        if not (nama and nomor):
            continue
        tgl = baca_tanggal(baris["tanggal_proposal"]) or date.min
        dibuat = re.sub(r"\D", "", baris["pembuatan_file"])[:14]
        urut = (tgl, dibuat, idx)
        per_klien.setdefault(kunci_nama(nama), []).append((urut, baris))

    hasil = []
    for baris_klien in per_klien.values():
        baris_klien.sort(key=lambda t: t[0], reverse=True)
        # Satu nomor proposal = beberapa revisi: pakai yang terakhir, hitung revisinya
        per_nomor: dict[str, Proposal] = {}
        for urut, b in baris_klien:
            nomor = re.sub(r"\s+", "", b["no_proposal"])
            if nomor in per_nomor:
                per_nomor[nomor].revisi += 1
                continue
            per_nomor[nomor] = Proposal(
                nomor=nomor, tanggal=b["tanggal_proposal"], pemberi_tugas=b["pemberi_tugas"],
                alamat_1=b["alamat_1"], alamat_2=b["alamat_2"], kota=b["kota"],
                kode_pos=b["kode_pos"], up=b["up"], penugasan=b["penugasan"],
                judul=_judul_dari_file(b["nama_file"]), _urut=urut,
            )
        proposal = sorted(per_nomor.values(), key=lambda p: p._urut, reverse=True)
        # Singkatan yang paling sering dipakai; seri → yang terbaru
        hitung = Counter(s for p in proposal if (s := pecah_nomor(p.nomor)["singkatan"]))
        singkatan = ""
        if hitung:
            tertinggi = max(hitung.values())
            singkatan = next(s for p in proposal
                             if hitung.get(s := pecah_nomor(p.nomor)["singkatan"]) == tertinggi)
        hasil.append(Klien(nama=proposal[0].pemberi_tugas, singkatan=singkatan, proposal=proposal))
    return sorted(hasil, key=lambda k: kunci_nama(k.nama))


def tabel_klien(daftar: list[Klien]) -> pd.DataFrame:
    """Ringkasan untuk ditampilkan / diunduh sebagai master klien."""
    return pd.DataFrame([
        {
            "klien_nama": k.nama,
            "klien_singkatan": k.singkatan,
            "klien_alamat": k.terbaru.alamat,
            "klien_kota": k.terbaru.kota,
            "klien_up": k.terbaru.up,
            "Proposal terakhir": k.terbaru.nomor,
            "Tanggal": k.terbaru.tanggal,
            "Jumlah proposal": len(k.proposal),
        }
        for k in daftar
    ])
