"""
Fase 1 — pustaka template:

- Kamus data baku (pustaka/kamus_data.xlsx): satu daftar nama data untuk SEMUA
  template, beserta nama lamanya (alias) agar template lama bisa dimigrasikan.
- Katalog template (pustaka/katalog_template.xlsx): setiap file template dengan
  kriteria pemakaiannya (klien, tujuan, dasar nilai, jenis aset, standar,
  pendekatan). Dari profil penugasan, sistem memilih satu template per bagian
  laporan — yang paling spesifik.
"""
import re
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path

import pandas as pd

from .docx_engine import isi_dokumen, placeholders_dari_bytes

KRITERIA = ["Klien", "Tujuan", "Dasar nilai", "Jenis aset", "Standar", "Pendekatan"]

# Akhiran gaya yang boleh ditempel ke kunci baku (lihat sheet "Aturan nama")
AKHIRAN_GAYA = ["_kalimat_cap", "_kalimat", "_format", "_kapital", "_judul", "_kecil", "_awal",
                "_terbilang_title", "_terbilang"]


def _sel(v) -> str:
    return "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v).strip()


def _daftar(v) -> list[str]:
    return [x.strip() for x in _sel(v).split(";") if x.strip()]


# =============================================================================
# Kamus data
# =============================================================================

@dataclass
class EntriKamus:
    kunci: str
    label: str
    kelompok: str
    tipe: str
    sumber_utama: str
    alias: list[str] = field(default_factory=list)
    contoh: str = ""
    keterangan: str = ""


@dataclass
class Kamus:
    entri: dict[str, EntriKamus]
    # nama lama (casefold) → nama baku lengkap dengan akhiran gayanya
    alias: dict[str, str]

    def kunci_dasar(self, placeholder: str) -> tuple[str, str] | None:
        """'alamat_kapital' → ('alamat', '_kapital'); bukan nama baku → None."""
        if placeholder in self.entri:
            return placeholder, ""
        for akhiran in AKHIRAN_GAYA:
            if placeholder.lower().endswith(akhiran):
                dasar = placeholder[: -len(akhiran)]
                if dasar in self.entri:
                    return dasar, akhiran
        # Laporan multi obyek: obyek2_alamat → alamat, obyek1_bangunan3_nama → bangunan1_nama, obyek1_nama → obyek_nama
        if m := re.match(r"obyek\d+_(.+)", placeholder):
            dalam = re.sub(r"^(bangunan|sarana)\d+_", r"\g<1>1_", m[1])
            return self.kunci_dasar(dalam) or self.kunci_dasar("obyek_" + m[1])
        return None


def _nama_baku_untuk_alias(kunci: str, alias: str) -> tuple[str, str]:
    """('nilai_pasar', 'NP_kalimat_cap') → ('NP_kalimat_cap', 'nilai_pasar_kalimat_cap')."""
    if "=" in alias:                                   # gaya ditulis eksplisit: nama=_judul
        nama, akhiran = (x.strip() for x in alias.split("=", 1))
        return nama, kunci + akhiran
    rendah = alias.lower()
    for akhiran in ("_kalimat_cap", "_kalimat", "_format"):
        if rendah.endswith(akhiran):
            return alias, kunci + akhiran
    if rendah.endswith("_cap"):
        return alias, kunci + "_kapital"
    return alias, kunci


def muat_kamus(xlsx: bytes) -> Kamus:
    df = pd.read_excel(BytesIO(xlsx), sheet_name="Kamus", dtype=str)
    entri, alias = {}, {}
    for _, r in df.iterrows():
        kunci = _sel(r["Kunci baku"])
        if not kunci:
            continue
        daftar_alias = _daftar(r.get("Nama lama (alias)"))
        entri[kunci] = EntriKamus(
            kunci, _sel(r.get("Label")), _sel(r.get("Kelompok")), _sel(r.get("Tipe")),
            _sel(r.get("Sumber utama")), daftar_alias,
            contoh=_sel(r.get("Contoh nilai")), keterangan=_sel(r.get("Keterangan")),
        )
        for a in daftar_alias:
            nama, baku = _nama_baku_untuk_alias(kunci, a)
            if nama != baku:
                alias[nama.casefold()] = baku
    return Kamus(entri, alias)


def periksa_placeholder(placeholders: set[str], kamus: Kamus) -> pd.DataFrame:
    """
    Status setiap placeholder template terhadap kamus:
      ✅ Baku · 🔁 Nama lama (dengan nama baku penggantinya) · ❌ Tidak ada di kamus.
    """
    rows = []
    for ph in sorted(placeholders, key=str.lower):
        if (dasar := kamus.kunci_dasar(ph)) is not None:
            e = kamus.entri[dasar[0]]
            rows.append((f"{{{{{ph}}}}}", "✅ Baku", "", e.label, e.kelompok))
        elif (baku := kamus.alias.get(ph.casefold())) is not None:
            e = kamus.entri[kamus.kunci_dasar(baku)[0]]
            rows.append((f"{{{{{ph}}}}}", "🔁 Nama lama", f"{{{{{baku}}}}}", e.label, e.kelompok))
        else:
            rows.append((f"{{{{{ph}}}}}", "❌ Tidak ada di kamus", "", "", ""))
    return pd.DataFrame(rows, columns=["Placeholder", "Status", "Nama baku", "Label", "Kelompok"])


def ganti_ke_nama_baku(docx_bytes: bytes, kamus: Kamus) -> tuple[bytes, dict[str, str]]:
    """Ganti placeholder bernama lama dengan nama baku. Format dokumen tidak diubah."""
    peta = {
        ph: f"{{{{{kamus.alias[ph.casefold()]}}}}}"
        for ph in placeholders_dari_bytes(docx_bytes)
        if ph.casefold() in kamus.alias and kamus.kunci_dasar(ph) is None
    }
    if not peta:
        return docx_bytes, {}
    hasil, _, _ = isi_dokumen(docx_bytes, peta)
    return hasil, peta


# =============================================================================
# Katalog template
# =============================================================================

@dataclass
class EntriTemplate:
    kode: str
    nama_file: str
    bagian: str
    urutan: float
    kriteria: dict[str, list[str]]     # kosong / ["*"] = semua
    versi: str
    status: str
    catatan: str

    @property
    def spesifik(self) -> int:
        """Jumlah kriteria yang tidak berlaku umum — makin tinggi makin spesifik."""
        return sum(1 for v in self.kriteria.values() if v and v != ["*"])


@dataclass
class Katalog:
    template: list[EntriTemplate]
    pilihan: dict[str, list[str]]
    bagian: list[tuple[str, bool]]     # (nama bagian, wajib)


def muat_katalog(xlsx: bytes) -> Katalog:
    buku = pd.read_excel(BytesIO(xlsx), sheet_name=None, dtype=str)
    template = []
    for _, r in buku["Katalog"].iterrows():
        if not _sel(r.get("Nama file")):
            continue
        try:
            urutan = float(_sel(r.get("Urutan")) or 99)
        except ValueError:
            urutan = 99.0
        template.append(EntriTemplate(
            kode=_sel(r.get("Kode")), nama_file=_sel(r["Nama file"]), bagian=_sel(r.get("Bagian")),
            urutan=urutan, kriteria={k: _daftar(r.get(k)) for k in KRITERIA},
            versi=_sel(r.get("Versi")), status=_sel(r.get("Status")) or "Aktif",
            catatan=_sel(r.get("Catatan")),
        ))
    pilihan = {
        k: [_sel(v) for v in buku["Pilihan"][k].tolist() if _sel(v)]
        for k in KRITERIA if k in buku["Pilihan"].columns
    }
    bagian = [
        (_sel(r["Bagian"]), _sel(r.get("Kewajiban")).lower() != "opsional")
        for _, r in buku.get("Bagian laporan", pd.DataFrame(columns=["Bagian"])).iterrows()
        if _sel(r["Bagian"])
    ]
    return Katalog(template, pilihan, bagian)


def cocok(t: EntriTemplate, profil: dict[str, object]) -> tuple[bool, list[str]]:
    """
    Apakah template cocok dengan profil? Kembalikan (cocok, alasan per kriteria).
    Kriteria kosong/'*' berlaku semua. Pendekatan (bisa banyak): semua pendekatan
    yang dipilih harus tercakup template.
    """
    alasan = []
    for k in KRITERIA:
        boleh = t.kriteria.get(k) or ["*"]
        nilai = profil.get(k)
        if boleh == ["*"] or nilai in (None, "", []):
            continue
        if isinstance(nilai, (list, tuple, set)):
            kurang = [n for n in nilai if n not in boleh]
            if kurang:
                return False, [f"{k}: {', '.join(kurang)} tidak tercakup"]
            alasan.append(f"{k}: {', '.join(nilai)}")
        elif nilai not in boleh:
            return False, [f"{k}: {nilai} tidak termasuk"]
        else:
            alasan.append(f"{k}: {nilai}")
    return True, alasan or ["Berlaku umum"]


@dataclass
class Pilihan:
    bagian: str
    wajib: bool
    terpilih: EntriTemplate | None
    alasan: str
    kandidat: list[EntriTemplate]
    peringatan: str = ""


def pilih_template(katalog: Katalog, profil: dict[str, object]) -> list[Pilihan]:
    """Satu template per bagian laporan: yang Aktif, cocok, dan paling spesifik."""
    urutan_bagian = [b for b, _ in katalog.bagian]
    wajib = dict(katalog.bagian)
    for t in katalog.template:                      # bagian di katalog tapi tidak di daftar
        if t.bagian not in wajib and t.status.lower() != "nonaktif":
            urutan_bagian.append(t.bagian)
            wajib[t.bagian] = False

    hasil = []
    for bagian in urutan_bagian:
        semua = [t for t in katalog.template if t.bagian == bagian and t.status.lower() != "nonaktif"]
        cocok_semua = [(t, cocok(t, profil)[1]) for t in semua if cocok(t, profil)[0]]
        aktif = sorted(
            [(t, a) for t, a in cocok_semua if t.status.lower() == "aktif"],
            key=lambda x: (-x[0].spesifik, x[0].urutan, x[0].kode),
        )
        kandidat = [t for t, _ in cocok_semua]
        if not aktif:
            if not wajib[bagian] and not kandidat:
                continue                             # bagian opsional yang tidak relevan
            draft = [t.kode for t in kandidat]
            pesan = (f"Hanya ada template Draft ({', '.join(draft)}) — sahkan dulu di katalog"
                     if draft else "Belum ada template untuk kombinasi ini")
            hasil.append(Pilihan(bagian, wajib[bagian], None, "", kandidat, pesan))
            continue
        terpilih, alasan = aktif[0]
        peringatan = ""
        if len(aktif) > 1 and aktif[1][0].spesifik == terpilih.spesifik:
            peringatan = (f"Sama spesifiknya dengan {aktif[1][0].kode} — perjelas kriteria di katalog")
        hasil.append(Pilihan(bagian, wajib[bagian], terpilih, "; ".join(alasan), kandidat, peringatan))
    return sorted(hasil, key=lambda p: urutan_bagian.index(p.bagian))


def nama_file_cocok(nama: str, tersedia: list[str]) -> str | None:
    """Cari file template yang tersedia (abaikan huruf besar/kecil & spasi ganda)."""
    norm = lambda s: re.sub(r"\s+", " ", s).strip().casefold()
    return next((f for f in tersedia if norm(f) == norm(nama)), None)


# =============================================================================
# File template yang tersimpan di pustaka
# =============================================================================

AWALAN_CONTOH = "contoh lembar kerja "


@dataclass
class TemplatePustaka:
    berkas: Path
    label: str
    contoh: Path | None = None          # contoh lembar kerja pasangannya

    @property
    def nama(self) -> str:
        return self.berkas.name


def daftar_template_pustaka(folder: Path, katalog: Katalog | None = None) -> list[TemplatePustaka]:
    """
    Template .docx di folder pustaka, berlabel bagian laporan dari katalog, beserta
    contoh lembar kerjanya: "Contoh lembar kerja X.xlsx" dipasangkan ke template
    yang namanya diawali X (awalan terpanjang menang). Template berstatus
    'Nonaktif' di katalog tidak ditampilkan.
    """
    if not folder.is_dir():
        return []
    contoh = {
        f.stem[len(AWALAN_CONTOH):].casefold(): f
        for f in folder.glob("*.xlsx")
        if f.stem.casefold().startswith(AWALAN_CONTOH)
    }
    tersedia = []
    for f in sorted(folder.glob("*.docx")):
        if f.name.startswith("~$"):                 # file kunci Word
            continue
        semua = [t for t in (katalog.template if katalog else []) if nama_file_cocok(t.nama_file, [f.name])]
        if semua and all(t.status.lower() == "nonaktif" for t in semua):
            continue                                # sudah diganti template lain; file disimpan untuk arsip/tes
        entri = next(
            (t for t in (katalog.template if katalog else [])
             if nama_file_cocok(t.nama_file, [f.name]) and t.status.lower() == "aktif"),
            None,
        )
        label = f"{entri.bagian} — {f.name}" if entri and entri.bagian else f.name
        cocok_contoh = [k for k in contoh if f.stem.casefold().startswith(k)]
        pasangan = contoh[max(cocok_contoh, key=len)] if cocok_contoh else None
        tersedia.append(TemplatePustaka(f, label, pasangan))
    return tersedia
