"""
Isi formulir lembar kerja dengan Claude dari dokumen sumber.

User meng-upload proposal, lembar kerja penilaian (Excel perhitungan), dan
dokumen data (sertifikat, IMB/PBG, PBB, KRK, foto dokumen). Claude mengisi
setiap baris formulir beserta sumber dan lokasinya. Nilai dari lembar kerja
Excel dicek ulang terhadap isi selnya, jadi angka hasil perhitungan tidak
bergantung pada salinan AI.
"""
from collections.abc import Callable
from dataclasses import asdict

import anthropic

from .ai import minta_json
from .analisis import _cocokkan_nama, _digit, blok_sumber
from .formulir import BarisFormulir, IsianTerisi
from .terbilang import parse_angka

KEYAKINAN_AI = ["tinggi", "sedang", "rendah"]

_SKEMA = {
    "type": "object",
    "properties": {
        "isian": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "key": {"type": "string"},
                    "nilai": {"type": "string"},
                    "sumber": {"type": "string"},
                    "lokasi": {"type": "string"},
                    "keyakinan": {"type": "string", "enum": KEYAKINAN_AI},
                    "catatan": {"type": "string"},
                },
                "required": ["key", "nilai", "sumber", "lokasi", "keyakinan", "catatan"],
                "additionalProperties": False,
            },
        },
        "catatan": {"type": "string"},
    },
    "required": ["isian", "catatan"],
    "additionalProperties": False,
}

_SYSTEM = """\
Anda membantu penilai di Kantor Jasa Penilai Publik (KJPP) mengisi lembar kerja \
data laporan penilaian properti. Anda menerima dokumen sumber dan daftar isian \
(key) yang dibutuhkan template laporan.

Dokumen sumber biasanya:
- proposal / surat penugasan: pemberi tugas, alamatnya, nomor & tanggal \
proposal, tujuan penilaian, obyek, tanggal penilaian
- lembar kerja penilaian (Excel, per sel "Sheet!C5"): luas, data bangunan, \
BPB, penyusutan, nilai pasar dan nilai likuidasi per komponen, data pembanding
- dokumen data: sertifikat (SHM/SHGB/…), IMB/PBG, PBB, KRK/tata kota, risalah \
lelang, surat keterangan, foto dokumen

Aturan:
1. Isi HANYA dari dokumen. Jangan menebak atau mengarang. Data yang tidak ada \
di dokumen mana pun TIDAK dimasukkan ke "isian".
2. Ikuti format di "Contoh" setiap key: tanggal "1 Desember 2026"; luas \
"72,00"; persen "35%"; Rupiah ditulis angka penuh tanpa "Rp" (68040000 atau \
68.040.000); nomor sertifikat persis seperti di dokumen, termasuk angka nol di depan.
3. Key berpilihan: pakai salah satu pilihan persis bila cocok.
4. Daftar (lebih dari satu butir, mis. daftar sertifikat atau data yang \
diteliti): satu butir per baris, dipisah "\\n".
5. Kalimat uraian (mis. obyek_uraian, posisi_tanah) boleh disusun dari fakta \
di dokumen, mengikuti gaya contoh dan kalimat template; keyakinan "sedang".
6. np_* / nl_* = nilai pasar / likuidasi per komponen (tanah, bangunan, sarana \
pelengkap, mesin dan peralatan) dalam Rupiah penuh, dari lembar kerja.
7. Key berstatus "Otomatis bila kosong" diisi hanya bila dokumen menyebut \
nilainya sendiri (mis. tanggal inspeksi berbeda dari tanggal penilaian).
8. Kondisi bangunan, pendapat penilai, dan asumsi hanya diisi bila tertulis \
di lembar kerja atau dokumen.
9. "sumber" = nama file persis. "lokasi" = halaman PDF ("hal. 2") atau sel \
Excel persis ("Rekap!F12"); bila nilai dari satu sel, tulis tepat sel itu.
10. "keyakinan": tinggi = tertulis jelas; sedang = disusun/disimpulkan dari \
beberapa data; rendah = buram, tulisan tangan, atau sumber saling bertentangan. \
"catatan" singkat: sebut beda antarsumber bila ada, selain itu kosongkan.
11. Setiap key paling banyak satu kali.
"catatan" umum: ringkas dalam bahasa Indonesia, mis. dokumen yang tampaknya \
kurang atau data penting yang tidak ditemukan.\
"""


def _uraian_baris(b: BarisFormulir, konteks: str) -> str:
    bagian = [f"`{b.kunci}` — {b.label} [{b.kelompok}; {b.status}; {b.tipe}]"]
    if b.contoh:
        bagian.append("Contoh: " + b.contoh.replace("\n", " / ")[:160])
    if b.pilihan:
        bagian.append("Pilihan: " + " | ".join(b.pilihan))
    if b.petunjuk:
        bagian.append("Petunjuk: " + b.petunjuk[:200])
    if konteks:
        bagian.append(f'Kalimat template: "{konteks[:220]}"')
    return "- " + ". ".join(bagian)


def normal_kunci(teks: str) -> str:
    """'`tanggal_penilaian`', '{{Tanggal_Penilaian}}' → 'tanggal_penilaian'."""
    return teks.strip().strip("`'\"{} ").strip().casefold()


def isi_formulir_ai(
    client: anthropic.Anthropic,
    baris: list[BarisFormulir],
    konteks: dict[str, str],
    sumber: list[tuple[str, bytes]],
    effort: str = "high",
    progres: Callable[[int], None] | None = None,
) -> tuple[dict[str, IsianTerisi], str]:
    """
    Kembalikan ({key: isian}, catatan). konteks: {placeholder: kalimat template}.
    Key "dropdown" (klien/tim) tetap diminta: proposal biasanya memuatnya.
    """
    konten: list[dict] = []
    sel_per_file: dict[str, dict[str, str]] = {}
    for nama, isi in sumber:
        blok, sel = blok_sumber(nama, isi)
        if blok["type"] == "image":
            konten.append({"type": "text", "text": f"# Foto dokumen: {nama}"})
        konten.append(blok)
        if sel:
            sel_per_file[nama] = sel
    if konten:
        konten[-1]["cache_control"] = {"type": "ephemeral"}

    def _konteks(k: str) -> str:
        return konteks.get(k) or next((v for ph, v in konteks.items() if ph.startswith(k + "_")), "")

    daftar = "\n".join(_uraian_baris(b, _konteks(b.kunci)) for b in baris)
    konten.append({"type": "text", "text": f"# Isian yang dibutuhkan ({len(baris)} key)\n\n{daftar}"})

    data = minta_json(client, _SYSTEM, konten, _SKEMA, effort=effort, progres=progres)

    per_kunci = {b.kunci.casefold(): b for b in baris}
    nama_sumber = [n for n, _ in sumber]
    hasil: dict[str, IsianTerisi] = {}
    for x in data["isian"]:
        b = per_kunci.get(normal_kunci(x["key"]))
        nilai = (x["nilai"] or "").strip()
        if b is None or not nilai or x["key"] in hasil:
            continue
        nama = _cocokkan_nama(x["sumber"], nama_sumber)
        lokasi = x["lokasi"].strip()
        catatan = x["catatan"].strip()
        keyakinan = x["keyakinan"]
        # Lembar kerja: percayai isi sel. Bila angkanya beda dengan salinan AI, pakai sel.
        if (sel := sel_per_file.get(nama)) and lokasi in sel and _digit(sel[lokasi]):
            if _digit(sel[lokasi]) != _digit(nilai) and parse_angka(nilai) is not None:
                catatan = f"Diganti dengan isi sel {lokasi} (AI menulis {nilai}). {catatan}".strip()
                nilai = sel[lokasi]
        hasil[b.kunci] = IsianTerisi(nilai, nama, lokasi, keyakinan, catatan)
    return hasil, data["catatan"]


def isian_ke_dict(isian: dict[str, IsianTerisi], catatan: str) -> dict:
    return {"isian": {k: asdict(v) for k, v in isian.items()}, "catatan": catatan}


def isian_dari_dict(data: dict) -> tuple[dict[str, IsianTerisi], str]:
    return {k: IsianTerisi(**v) for k, v in data["isian"].items()}, data.get("catatan", "")
