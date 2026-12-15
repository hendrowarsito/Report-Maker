"""
Mengisi placeholder langsung dari lembar kerja asli — tanpa sheet "Laporan".

Claude memetakan setiap placeholder ke sel lembar kerja (mis. {{alamat}} →
"LK Tanah!C5"). Nilai selalu dibaca dari sel itu, bukan ditulis ulang AI.
Pemetaan bisa disimpan sebagai JSON dan dipakai lagi untuk laporan berikutnya
dengan format lembar kerja yang sama, tanpa memanggil AI.
"""
import datetime
import hashlib
import json
import numbers
import re
from dataclasses import asdict, dataclass, field
from io import BytesIO

import anthropic
import openpyxl

from .ai import minta_json
from .terbilang import format_nilai, format_ribuan, kunci_sumber, pecah_turunan


# =============================================================================
# Membaca sel lembar kerja
# =============================================================================

def format_sel(nilai, number_format: str | None = "General") -> str:
    """
    Teks sel seperti yang terlihat di Excel, bergaya Indonesia:
      0.25 dengan format 0%        → '25%'
      1500000 dengan format #,##0  → '1.500.000'
      lainnya                      → format_nilai (tanggal '28 April 2026', dst.)
    """
    fmt = number_format or "General"
    if isinstance(nilai, bool) or not isinstance(nilai, numbers.Real) \
            or isinstance(nilai, (datetime.date, datetime.time)):
        return format_nilai(nilai)
    desimal = len(m.group(1)) if (m := re.search(r"0\.(0+)", fmt)) else 0
    if "%" in fmt:
        return format_ribuan(nilai * 100, desimal) + "%"
    if "#,##0" in fmt:
        return format_ribuan(nilai, desimal)
    return format_nilai(nilai)


_CACHE_SEL: dict[str, dict[str, str]] = {}     # lembar kerja besar (mis. mesin 10 MB) cukup dibaca sekali


def baca_sel(xlsx_bytes: bytes) -> dict[str, str]:
    """
    {"Sheet!C5": teks} untuk semua sel berisi di semua sheet, berurutan.
    Nilai rumus diambil dari hasil terakhir yang disimpan Excel. Hasil disimpan sementara (4 file terakhir).
    """
    kunci = hashlib.sha256(xlsx_bytes).hexdigest()
    if kunci in _CACHE_SEL:
        return dict(_CACHE_SEL[kunci])
    hasil = _baca_sel(xlsx_bytes)
    _CACHE_SEL[kunci] = hasil
    while len(_CACHE_SEL) > 4:
        _CACHE_SEL.pop(next(iter(_CACHE_SEL)))
    return dict(hasil)


def _baca_sel(xlsx_bytes: bytes) -> dict[str, str]:
    wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=True, read_only=True)
    hasil: dict[str, str] = {}
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    if teks := format_sel(cell.value, cell.number_format):
                        hasil[f"{ws.title}!{cell.coordinate}"] = teks
    finally:
        wb.close()
    return hasil


def baca_tabel_ulang(xlsx_bytes: bytes, awalan: set[str]) -> dict[str, str]:
    """
    Sheet tabel untuk blok berulang: sheet bernama sama dengan awalannya (mis. "Bangunan", "Sarana"),
    baris 1 = nama kolom ("nama", "konstruksi", … atau "bangunan_nama"), satu baris per bangunan.
    Hasilnya kunci berindeks: baris ke-2 sheet Bangunan kolom "nama" → bangunan1_nama.
    Baris kosong dilewati.
    Laporan multi obyek (blok {{#ulang obyek}}): sheet "Obyek" satu baris per obyek (obyek1_alamat, …);
    sheet Bangunan/Sarana dengan kolom "obyek" (nomor obyek) → obyek1_bangunan1_nama, obyek1_bangunan2_nama, …
    """
    hasil: dict[str, str] = {}
    if not awalan:
        return hasil
    wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            a = ws.title.strip().lower().replace(" ", "_")
            if a not in awalan:
                continue
            baris = list(ws.iter_rows(values_only=True))
            if not baris:
                continue
            kolom = [re.sub(rf"^{re.escape(a)}\d*_", "", format_nilai(k).strip().lower().replace(" ", "_"))
                     if k is not None else "" for k in baris[0]]
            per_obyek = "obyek" in kolom and "obyek" in awalan and a != "obyek"
            n: dict[str, int] = {}
            for r in baris[1:]:
                isi = {k: format_nilai(v, f"{a}_{k}") for k, v in zip(kolom, r) if k and v not in (None, "")}
                depan = ""
                if per_obyek:
                    no = re.sub(r"\D", "", str(isi.pop("obyek", "")).split(",")[0].split(".")[0])
                    if not no:
                        continue
                    depan = f"obyek{int(no)}_"
                if not any(str(v).strip() for v in isi.values()):
                    continue
                n[depan] = n.get(depan, 0) + 1
                hasil.update({f"{depan}{a}{n[depan]}_{k}": v for k, v in isi.items()})
    finally:
        wb.close()
    return hasil


# Batas teks lembar kerja dalam satu permintaan Claude (± 670 ribu token; batas konteks 1 juta)
MAKS_KARAKTER_EXCEL = 2_000_000


# Ringkasan sheet panjang (daftar mesin, proyeksi): baris awal & akhir, baris total, dan statistik per kolom
KEPALA_RINGKAS = 30
EKOR_RINGKAS = 10
MAKS_BARIS_TOTAL = 200
RINGKAS_DI_ATAS = 300_000   # karakter: sheet sepanjang ini selalu diringkas (hemat biaya; isinya daftar/proyeksi)
_KATA_TOTAL = re.compile(r"\b(sub ?total|grand ?total|total|jumlah|rekap\w*|ringkasan|nilai pasar|nilai likuidasi|"
                         r"summary|resume)\b", re.IGNORECASE)
_TEKS_ANGKA = re.compile(r"^[-(]?(Rp\s*)?[\d.,]+\)?\s*%?$")


def _angka_sel(teks: str) -> float | None:
    if not _TEKS_ANGKA.match(teks.strip()):
        return None
    from .terbilang import parse_angka
    return parse_angka(teks.strip().strip("()").replace("Rp", "").strip().rstrip("%").strip())


def _rb(n: float) -> str:
    """1234567.5 → '1.234.567,5'; bilangan bulat tanpa desimal."""
    return format_ribuan(n, 0 if float(n).is_integer() else 2)


def _kolom(koord: str) -> str:
    return re.sub(r"\d", "", koord)


def _statistik_kolom(baris: dict[int, list[tuple[str, str]]], nomor: list[int], label: dict[str, str]) -> list[str]:
    """Satu baris per kolom: banyak isian, jumlah/min/maks (angka) atau nilai terbanyak (teks)."""
    per_kolom: dict[str, list[str]] = {}
    for n in nomor:
        for koord, isi in baris[n]:
            per_kolom.setdefault(_kolom(koord), []).append(isi)
    hasil = []
    for kol in sorted(per_kolom, key=lambda k: (len(k), k)):
        nilai = per_kolom[kol]
        angka = [x for v in nilai if (x := _angka_sel(v)) is not None]
        nama = f"{kol} ({label[kol][:40]})" if kol in label else kol
        if len(angka) >= max(1, len(nilai) // 2):
            hasil.append(f"- Kolom {nama}: {_rb(len(nilai))} isian, {_rb(len(angka))} angka; jumlah {_rb(sum(angka))}; "
                         f"min {_rb(min(angka))}; maks {_rb(max(angka))}")
        else:
            hitung: dict[str, int] = {}
            for v in nilai:
                hitung[v[:40]] = hitung.get(v[:40], 0) + 1
            teratas = sorted(hitung.items(), key=lambda x: -x[1])[:5]
            hasil.append(f"- Kolom {nama}: {_rb(len(nilai))} isian, {_rb(len(hitung))} nilai berbeda; terbanyak: "
                         + "; ".join(f"“{v}” {_rb(c)}×" for v, c in teratas))
    return hasil


def _ringkas_sheet(baris: dict[int, list[tuple[str, str]]]) -> list[str] | None:
    """
    Sheet panjang → baris awal (judul kolom), baris total/jumlah, statistik kolom untuk baris yang diringkas
    (dihitung aplikasi), lalu baris akhir. None bila sheet terlalu pendek untuk diringkas.
    """
    nomor = sorted(baris)
    if len(nomor) <= KEPALA_RINGKAS + EKOR_RINGKAS + 10:
        return None
    kepala, ekor = nomor[:KEPALA_RINGKAS], nomor[-EKOR_RINGKAS:]
    tengah = nomor[KEPALA_RINGKAS:-EKOR_RINGKAS]
    total = [n for n in tengah if any(_KATA_TOTAL.search(isi) and _angka_sel(isi) is None for _, isi in baris[n])]
    diringkas = [n for n in tengah if n not in set(total)]
    # judul kolom: baris teks (≥ 3 sel, tanpa angka) terakhir sebelum baris data pertama (≥ 2 angka)
    label: dict[str, str] = {}
    for n in kepala:
        angka = sum(_angka_sel(isi) is not None for _, isi in baris[n])
        if angka >= 2:
            break
        if angka == 0 and len(baris[n]) >= 3:
            label = {_kolom(k): isi for k, isi in baris[n]}
    teks = lambda n: " | ".join(f"{k}: {v}" for k, v in baris[n])  # noqa: E731
    hasil = [teks(n) for n in kepala]
    hasil.append(f"[Diringkas aplikasi: {_rb(len(diringkas))} baris data antara baris {tengah[0]} dan {tengah[-1]} "
                 "tidak dikirim satu per satu. Statistik kolom baris tersebut, dihitung aplikasi dari isi sel:]")
    hasil += _statistik_kolom(baris, diringkas, label)
    if total:
        hasil.append("[Baris total/jumlah/rekap di bagian yang diringkas:]")
        hasil += [teks(n) for n in total[:MAKS_BARIS_TOTAL]]
        if len(total) > MAKS_BARIS_TOTAL:
            hasil.append(f"[… {len(total) - MAKS_BARIS_TOTAL} baris total lain tidak dikirim]")
    hasil.append("[Baris akhir sheet:]")
    hasil += [teks(n) for n in ekor]
    return hasil


def sel_ke_teks(sel: dict[str, str], maks_karakter: int | None = None) -> str:
    """
    Sel dikelompokkan per sheet dan baris: '## Sheet: X\nA1: Luas | B1: 312'.
    Dengan maks_karakter (teks untuk Claude): sheet sangat panjang (daftar mesin, proyeksi) diringkas — baris awal &
    akhir, baris total/jumlah, dan statistik tiap kolom (jumlah, min, maks, nilai terbanyak) dihitung aplikasi.
    Bila total masih melebihi maks_karakter, sheet kecil tetap utuh, sheet besar diringkas, lalu dipotong di akhir.
    """
    per_sheet: dict[str, dict[int, list[tuple[str, str]]]] = {}
    for ref, teks in sel.items():
        sheet, koord = ref.rsplit("!", 1)
        baris = int(re.sub(r"\D", "", koord))
        per_sheet.setdefault(sheet, {}).setdefault(baris, []).append((koord, teks.replace("\n", " / ")))
    # isi[sh] = (judul, baris teks)
    isi = {sh: (f"## Sheet: {sh}", [" | ".join(f"{k}: {v}" for k, v in r) for r in baris.values()])
           for sh, baris in per_sheet.items()}

    def panjang(sh: str) -> int:
        judul, bs = isi[sh]
        return len(judul) + 1 + sum(len(b) + 1 for b in bs)

    def ringkas(sh: str) -> None:
        judul, bs = isi[sh]
        if "(diringkas" not in judul and (r := _ringkas_sheet(per_sheet[sh])):
            isi[sh] = (f"{judul} (diringkas, {_rb(len(bs))} baris)", r)

    if maks_karakter is None:
        return "\n\n".join(j + "\n" + "\n".join(bs) for j, bs in isi.values())
    for sh in isi:
        if panjang(sh) > RINGKAS_DI_ATAS:
            ringkas(sh)
    if sum(panjang(sh) for sh in isi) > maks_karakter:
        # pembagian merata: sheet yang lebih kecil dari bagiannya utuh, sisanya dibagi ke sheet besar
        sisa, antre = maks_karakter, sorted(isi, key=panjang)
        while antre:
            sh = antre.pop(0)
            jatah = max(sisa // (len(antre) + 1), 0)
            if panjang(sh) > jatah:
                ringkas(sh)
            if panjang(sh) > jatah:
                judul, bs = isi[sh]
                ambil, n = [], len(judul) + 1
                for b in bs:
                    if n + len(b) + 1 > jatah - 120:
                        break
                    ambil.append(b)
                    n += len(b) + 1
                ambil.append(f"… ({_rb(len(bs) - len(ambil))} baris berikutnya tidak dikirim karena lembar kerja "
                             "terlalu besar)")
                isi[sh] = (judul, ambil)
            sisa -= panjang(sh)
    return "\n\n".join(j + "\n" + "\n".join(bs) for j, bs in isi.values())


# =============================================================================
# Pemetaan placeholder → sel
# =============================================================================

KEYAKINAN = ["tinggi", "sedang", "rendah", "tidak_ditemukan"]


@dataclass
class Pemetaan:
    sel: list[str] = field(default_factory=list)
    pemisah: str = " "
    keyakinan: str = "tinggi"
    alasan: str = ""


def kebutuhan_kunci(placeholders: set[str]) -> dict[str, str]:
    """
    Key yang harus dicari di lembar kerja beserta jenisnya. Placeholder turunan
    ({{X_TERBILANG}}, {{X_FORMAT}}) tidak dicari sendiri: cukup X, sebagai angka.
    """
    kebutuhan: dict[str, str] = {}
    for ph in sorted(placeholders):
        dasar, _ = pecah_turunan(ph)
        if dasar:
            # {{NP_kalimat_cap}} → cari angka {{NP_nominal}} bila itu yang dipakai template
            kebutuhan[kunci_sumber(dasar, placeholders)] = "angka"
        elif (gaya := next((a for a in ("_kapital", "_judul", "_kecil", "_awal") if ph.lower().endswith(a)
                            and len(ph) > len(a)), None)):
            # {{alamat_kapital}} → cukup cari {{alamat}}; gayanya dibuat aplikasi
            kebutuhan.setdefault(ph[: -len(gaya)], "teks")
        else:
            kebutuhan.setdefault(ph, "teks")
    return kebutuhan


def terapkan_pemetaan(
    pemetaan: dict[str, Pemetaan], sel: dict[str, str]
) -> tuple[dict[str, str], dict[str, str]]:
    """
    Baca nilai tiap key dari selnya. Kembalikan (data, peringatan).
    Key tanpa nilai tidak dimasukkan ke data, agar placeholdernya tetap
    terlihat di laporan alih-alih terhapus diam-diam.
    """
    data: dict[str, str] = {}
    peringatan: dict[str, str] = {}
    for key, p in pemetaan.items():
        hilang = [r for r in p.sel if r not in sel]
        nilai = p.pemisah.join(sel[r] for r in p.sel if r in sel)
        if nilai:
            data[key] = nilai
        if not p.sel:
            peringatan[key] = "Tidak ditemukan di lembar kerja"
        elif hilang:
            peringatan[key] = "Sel kosong/tidak ada: " + ", ".join(hilang)
        elif p.keyakinan == "rendah":
            peringatan[key] = "Keyakinan rendah — cek " + ", ".join(p.sel)
    return data, peringatan


_SKEMA = {
    "type": "object",
    "properties": {
        "pemetaan": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "key": {"type": "string"},
                    "sel": {"type": "array", "items": {"type": "string"}},
                    "pemisah": {"type": "string"},
                    "keyakinan": {"type": "string", "enum": KEYAKINAN},
                    "alasan": {"type": "string"},
                },
                "required": ["key", "sel", "pemisah", "keyakinan", "alasan"],
                "additionalProperties": False,
            },
        },
        "catatan": {"type": "string"},
    },
    "required": ["pemetaan", "catatan"],
    "additionalProperties": False,
}

_SYSTEM = """\
Anda membantu penilai di Kantor Jasa Penilai Publik (KJPP) mengisi template \
laporan penilaian properti dari lembar kerja Excel. Anda menerima isi lembar \
kerja per sel (format "Sheet!C5") dan daftar key placeholder beserta kalimat \
template tempat key itu dipakai.

Untuk setiap key, tentukan sel yang nilainya harus mengisi placeholder itu:
- Pahami arti key dari namanya DAN kalimat konteksnya, lalu cari sel nilai \
yang tepat — biasanya di sebelah atau di bawah sel label yang sesuai \
(mis. label "Alamat" di B5, nilainya di C5). Pilih sel berisi nilai, bukan label.
- Perhatikan sheet: data tanah ada di sheet tanah, data bangunan di sheet \
bangunan, nilai akhir di sheet rekapitulasi/kesimpulan, dst.
- Key berjenis "angka" harus menunjuk ke sel berisi angka (terbilangnya dibuat \
otomatis oleh aplikasi).
- Bila nilai tersusun dari beberapa sel (mis. jalan, kelurahan, kecamatan), \
cantumkan sel-selnya berurutan di "sel" dan isi "pemisah" (mis. ", "). Bila \
satu sel, "pemisah" diisi " ".
- Tulis referensi sel persis seperti di data ("Nama Sheet!C5").
- "keyakinan": tinggi bila jelas; sedang bila ada beberapa kandidat; rendah \
bila ragu; tidak_ditemukan (dengan "sel" kosong) bila tidak ada. Jangan menebak.
- "alasan" singkat dalam bahasa Indonesia, sebut label sel yang dipakai.
- Petakan setiap key yang diminta tepat satu kali.\
"""


def petakan_dengan_ai(
    client: anthropic.Anthropic,
    sel: dict[str, str],
    kebutuhan: dict[str, str],
    konteks: dict[str, str],
) -> tuple[dict[str, Pemetaan], str]:
    """
    Minta Claude memetakan key ke sel. konteks: {placeholder: kalimat template}.
    Kembalikan (pemetaan untuk key yang diminta, catatan).
    """
    def _konteks(key: str) -> str:
        if key in konteks:
            return konteks[key]
        return next((k for ph, k in konteks.items() if pecah_turunan(ph)[0] == key), "")

    daftar = "\n".join(
        f'- `{key}` ({jenis}) — konteks: "{_konteks(key)}"' for key, jenis in kebutuhan.items()
    )
    konten = [
        {
            "type": "text",
            "text": f"# Isi lembar kerja\n\n{sel_ke_teks(sel, MAKS_KARAKTER_EXCEL)}",
            # Lembar kerja yang sama dipakai ulang saat memetakan key berikutnya
            "cache_control": {"type": "ephemeral"},
        },
        {"type": "text", "text": f"# Key yang perlu dipetakan\n\n{daftar}"},
    ]
    data = minta_json(client, _SYSTEM, konten, _SKEMA)
    pemetaan = {
        p["key"]: Pemetaan(
            sel=p["sel"], pemisah=p["pemisah"], keyakinan=p["keyakinan"], alasan=p["alasan"]
        )
        for p in data["pemetaan"]
        if p["key"] in kebutuhan
    }
    return pemetaan, data["catatan"]


# =============================================================================
# Simpan / muat pemetaan
# =============================================================================

def pemetaan_ke_json(pemetaan: dict[str, Pemetaan]) -> str:
    return json.dumps(
        {"versi": 1, "pemetaan": {k: asdict(v) for k, v in sorted(pemetaan.items())}},
        ensure_ascii=False,
        indent=2,
    )


def pemetaan_dari_json(teks: str | bytes) -> dict[str, Pemetaan]:
    """ValueError bila file bukan pemetaan yang valid."""
    try:
        data = json.loads(teks)
        return {
            str(k): Pemetaan(
                sel=[str(r) for r in v.get("sel", [])],
                pemisah=str(v.get("pemisah", " ")),
                keyakinan=str(v.get("keyakinan", "tinggi")),
                alasan=str(v.get("alasan", "")),
            )
            for k, v in data["pemetaan"].items()
        }
    except (KeyError, TypeError, AttributeError, json.JSONDecodeError) as e:
        raise ValueError(f"File pemetaan tidak valid: {e}") from e
