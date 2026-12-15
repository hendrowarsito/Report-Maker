"""
Formulir lembar kerja per template.

Aplikasi membaca template, lalu membuat lembar kerja Excel yang hanya berisi
data yang dibutuhkan template itu:
- label dalam bahasa biasa, kelompok, dan status (wajib / opsional / penentu
  bagian / otomatis / dropdown)
- contoh isian dan petunjuk di kolom terpisah, jadi kolom Nilai mulai kosong
- dropdown untuk isian penentu struktur laporan
- kolom Nilai berformat Teks, agar Excel tidak mengubah nomor 00382 → 382 atau 35% → 0,35

Sheet "Laporan" tetap berbentuk key | nilai (kolom A dan B), jadi langsung bisa
dipakai di Mode placeholder.
"""
import re
from dataclasses import dataclass, field
from io import BytesIO

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from .docx_engine import placeholders_dari_bytes, pindai_kondisi, template_setelah_kondisi, ulang_dari_bytes
from .frasa import kebutuhan_frasa
from .isian import BAGIAN, KOMPONEN, WARIS_OBYEK
from .katalog import Kamus
from .klien import KUNCI_KLIEN
from .kondisi import MAKS_ULANG, kunci_syarat
from .terbilang import pecah_turunan
from .tim import PERAN

_GAYA = re.compile(r"_(kapital|judul|kecil|awal|cap)$", re.I)

# =============================================================================
# Data yang dibutuhkan template
# =============================================================================


@dataclass
class KebutuhanTemplate:
    placeholders: set[str]      # semua {{…}} yang tertulis di template
    syarat: set[str]            # syarat {{#jika …}}
    frasa_dipakai: set[str]     # {{frasa_…}} dari pustaka frasa
    efektif: set[str]           # data yang dibutuhkan: placeholder + kunci syarat + kebutuhan frasa
    tanpa_syarat: set[str]      # placeholder yang selalu muncul (di luar bagian bersyarat)


def kebutuhan_template(templates: dict[str, bytes], frasa: dict) -> KebutuhanTemplate:
    ph: set[str] = set()
    syarat: set[str] = set()
    tetap: set[str] = set()
    for isi in templates.values():
        p = placeholders_dari_bytes(isi)
        ph |= p
        s = {kd.syarat for kd in pindai_kondisi(isi).kondisi}
        s |= {f"jumlah_{a}" for a in ulang_dari_bytes(isi)}      # blok {{#ulang bangunan}}: diatur jumlahnya
        syarat |= s
        if not s:
            tetap |= p
            continue
        # Placeholder yang tetap ada, baik semua syarat kosong maupun terisi
        kosong = placeholders_dari_bytes(template_setelah_kondisi(isi, {}))
        terisi = {k: "biaya pasar yang dikuasai oleh milik 1" for x in s for k in kunci_syarat(x)}
        tetap |= kosong & placeholders_dari_bytes(template_setelah_kondisi(isi, terisi))
    frasa_dipakai = {x for x in ph if x in frasa}
    tambahan = kebutuhan_frasa(frasa, frasa_dipakai) | {k for x in syarat for k in kunci_syarat(x)}
    return KebutuhanTemplate(ph, syarat, frasa_dipakai, (ph - frasa_dipakai) | tambahan, tetap)


def kunci_dasar(ph: str) -> str:
    """'nilai_pasar_kalimat_cap' → 'nilai_pasar'; 'alamat_kapital' → 'alamat'."""
    if dasar := pecah_turunan(ph)[0]:
        return dasar
    return _GAYA.sub("", ph)


# =============================================================================
# Baris formulir
# =============================================================================

WAJIB = "Wajib"
OPSIONAL = "Opsional"
PENENTU = "Penentu bagian"
OTOMATIS = "Otomatis bila kosong"
DROPDOWN = "Boleh kosong (dropdown)"
URUTAN_STATUS = [WAJIB, PENENTU, OPSIONAL, OTOMATIS, DROPDOWN]

# Dihitung aplikasi dari data lain; tidak perlu baris di formulir
TIDAK_DIKETIK = {"nilai_pasar_ribuan", "nilai_likuidasi_ribuan", "rincian_nilai",
                 "nilai_pasar_usd_resume", "nilai_likuidasi_usd_resume",
                 "multi_obyek", "lokasi_multi", "rincian_nilai_obyek", "jumlah_obyek_kalimat",
                 "komponen_indeks", "komponen_hotel", "tabel_rekonsiliasi", "bobot_total", "nilai_rekonsiliasi",
                 "nilai_rekonsiliasi_dibulatkan", "daftar_obyek", "semua_hotel"}

# Dihitung per obyek (obyek<i>_…) pada laporan POJK multi obyek; tidak perlu baris
OTOMATIS_PER_OBYEK = {"bab", "lanjut", "komponen", "komponen_biaya", "komponen_indeks", "komponen_hotel",
                      "tabel_rekonsiliasi", "bobot_total", "nilai_rekonsiliasi", "nilai_rekonsiliasi_dibulatkan",
                      "nilai_pasar_ribuan"}

KETERANGAN_OTOMATIS = {
    "nilai_pasar": "Bila kosong = jumlah np_* (nilai pasar per komponen).",
    "nilai_likuidasi": "Bila kosong = jumlah nl_*, atau nilai pasar × (1 − diskon_likuidasi).",
    "jumlah_sertifikat": "Bila kosong = jumlah baris daftar_sertifikat (1 bila hanya 'sertifikat').",
    "jumlah_bidang": "Bila kosong = jumlah_sertifikat.",
    "tanggal_inspeksi": "Bila kosong = tanggal_penilaian.",
    "jumlah_obyek": "Dari profil laporan; bila kosong = banyaknya obyek<i>_ yang terisi.",
    "nilai_likuidasi_usd": "Bila kosong = nilai_pasar_usd × (1 − diskon_likuidasi).",
    "bobot_ekuitas": "Bila kosong = 100% − bobot_utang.",
    "bobot_utang": "Bila kosong = 100% − bobot_ekuitas.",
    "der": "Bila kosong = bobot_utang ÷ bobot_ekuitas.",
    "beta_relevered": "Bila kosong = beta_unlevered × (1 + der).",
    "ke": "Bila kosong = rf + beta_relevered × rpm − rbds.",
    "wacc": "Bila kosong = ke × bobot_ekuitas + kd × bobot_utang.",
    "tingkat_diskonto": "Bila kosong = wacc.",
    "rekonsiliasi_bobot": "Bila kosong = disusun dari bobot_<pendekatan> (bila indikasi_<pendekatan> terisi).",
    "bobot_pendapatan": "Bila kosong = 100% − bobot pendekatan lain.",
    "bobot_biaya": "Bila kosong = 100% − bobot pendekatan lain.",
}
# Laporan dalam US$ (kapal): nilai Rupiah dihitung dari kurs
KETERANGAN_RUPIAH_DARI_USD = {
    "nilai_pasar": "Bila kosong = nilai_pasar_usd × kurs_usd. Laporan dalam Rupiah saja: isi langsung.",
    "nilai_likuidasi": "Bila kosong = nilai_likuidasi_usd × kurs_usd, atau nilai pasar × (1 − diskon_likuidasi).",
}

KONDISI = ["Sangat baik", "Baik", "Cukup", "Sedang", "Buruk", "Sangat buruk"]
TUJUAN = {"Jaminan utang": "jaminan", "Lelang (eks agunan)": "lelang",
          "Pelaporan keuangan (nilai wajar)": "pelaporan keuangan", "Penentuan sewa (nilai sewa pasar)": "sewa",
          "Transaksi / umum": "transaksi"}
TUJUAN_LIKUIDASI = {"jaminan", "lelang"}      # tujuan yang lazim memakai nilai likuidasi
JENIS_OBYEK = {"Properti (tanah & bangunan)": "properti", "Mesin & peralatan (tanpa tanah/bangunan)": "mesin",
               "Hotel (properti operasional)": "hotel", "Kapal": "kapal"}
STANDAR = {"SPI": "SPI", "SPI + POJK (pasar modal)": "SPI + POJK"}

PILIHAN = {
    "pendekatan_penilaian": [
        "pendekatan biaya (cost approach) yang di dalamnya termasuk pendekatan pasar (market approach)",
        "pendekatan pasar (market approach)",
        "pendekatan biaya (cost approach)",
        "pendekatan pasar (market approach) dan pendekatan pendapatan (income approach)",
        "pendekatan pendapatan (income approach)",
        "pendekatan biaya (cost approach) yang di dalamnya termasuk pendekatan pasar (market approach), serta "
        "pendekatan pendapatan (income approach)",
        "pendekatan pendapatan (income approach) dan pendekatan biaya (cost approach) yang di dalamnya termasuk "
        "pendekatan pasar (market approach)",
    ],
    "metode_pendapatan": ["kapitalisasi langsung (direct capitalization)",
                          "arus kas terdiskonto (discounted cash flow/DCF)"],
    "pemilik_hubungan": ["yang dikuasai oleh", "milik"],
    "premis_mesin": ["terpasang dan digunakan di lokasi (in-use/in situ)",
                     "dipindahkan dari lokasi (in-exchange/removal)"],
    "periode_sewa": ["per tahun", "per bulan"],
    "metode_tanaman": ["pendekatan biaya (biaya pembangunan tanaman)",
                       "pendekatan pendapatan (arus kas terdiskonto hasil produksi)"],
    "metode_sewa": ["perbandingan data sewa", "tingkat pengembalian (nilai properti × tingkat pengembalian)"],
    "tujuan_penugasan": list(TUJUAN.values()),
    "jenis_obyek": list(JENIS_OBYEK.values()),
    "standar_laporan": list(STANDAR.values()),
}


# =============================================================================
# Profil laporan — dipilih dulu, lalu formulir hanya memuat bagian yang aktif
# =============================================================================

MAKS_BANGUNAN, MAKS_SARANA = 3, 4      # template lama dengan kunci tetap bangunan1–3, sarana1–4
MAKS_ULANG_PROFIL = 20                  # template dengan {{#ulang bangunan}} / {{#ulang sarana}}


@dataclass
class Profil:
    tujuan: str = "jaminan"           # nilai tujuan_penugasan
    pendekatan: str = ""              # nilai pendekatan_penilaian
    likuidasi: bool = True
    usd: bool = False
    bangunan: int = 1
    sarana: int = 0
    peralatan: bool = False
    kendaraan: bool = False
    tanaman: bool = False
    ffe: bool = False                 # hotel: furniture, fixture, dan peralatan hotel
    kantor: bool = False              # hotel: peralatan kantor
    jenis_obyek: str = "properti"     # nilai jenis_obyek (properti / mesin / hotel / kapal)
    standar: str = "SPI"              # nilai standar_laporan (SPI / SPI + POJK)
    obyek: int = 1                    # jumlah obyek (≥ 2: laporan multi obyek, blok {{#ulang obyek}})


# Kunci tanah yang menjadi syarat bagian laporan — dikosongkan di profil laporan mesin saja
TANAH_PROFIL = {"luas_tanah", "sertifikat", "daftar_sertifikat", "jumlah_sertifikat", "zonasi", "kdb",
                "sumber_tata_kota", "sifat_tanah", "hbu_uraian"}


def kunci_profil(syarat: set[str]) -> set[str]:
    """Kunci profil yang benar-benar mengatur bagian di template (dari syarat {{#jika …}})."""
    ada = {k for s in syarat for k in kunci_syarat(s)}
    calon = {"tujuan_penugasan", "jenis_obyek", "standar_laporan", "pendekatan_penilaian", "nilai_likuidasi", "nilai_pasar_usd", "luas_bangunan",
             "rincian_peralatan", "rincian_kendaraan", "rincian_tanaman", "jumlah_bangunan", "jumlah_sarana",
             "rincian_ffe", "rincian_peralatan_kantor", "jumlah_obyek", "multi_obyek"} | {
        f"{a}{i}_nama" for a in ("bangunan", "sarana") for i in range(1, MAKS_ULANG + 1)}
    return ada & calon


def data_profil(profil: Profil, syarat: set[str]) -> tuple[dict[str, str], set[str], dict[str, str]]:
    """
    (data untuk mengevaluasi template, kunci yang dievaluasi, isian awal formulir).
    Data evaluasi memakai nilai tiruan ("ya") untuk bagian yang aktif; hanya tujuan dan pendekatan
    yang merupakan isian sungguhan (tujuan, jenis obyek, standar, pendekatan).
    """
    ya = lambda b: "ya" if b else ""          # noqa: E731
    data = {"tujuan_penugasan": profil.tujuan, "jenis_obyek": profil.jenis_obyek, "standar_laporan": profil.standar,
            "pendekatan_penilaian": profil.pendekatan,
            "nilai_likuidasi": ya(profil.likuidasi), "nilai_pasar_usd": ya(profil.usd),
            "luas_bangunan": ya(profil.bangunan), "rincian_peralatan": ya(profil.peralatan),
            "rincian_kendaraan": ya(profil.kendaraan), "rincian_tanaman": ya(profil.tanaman),
            "rincian_ffe": ya(profil.ffe), "rincian_peralatan_kantor": ya(profil.kantor),
            "jumlah_bangunan": str(profil.bangunan), "jumlah_sarana": str(profil.sarana)}
    for i in range(1, MAKS_ULANG + 1):
        data[f"bangunan{i}_nama"] = ya(i <= profil.bangunan)
        data[f"sarana{i}_nama"] = ya(i <= profil.sarana)
    hanya = kunci_profil(syarat)
    for a in ("bangunan", "sarana"):           # salinan blok ulang memakai kunci berindeks
        if f"jumlah_{a}" in hanya:
            hanya |= {f"{a}{i}_nama" for i in range(1, MAKS_ULANG + 1)}
    # Multi obyek: obyek1_ … obyekN_, masing-masing dengan jumlah bangunan & sarana yang sama dengan profil
    obyek = profil.obyek if profil.jenis_obyek in ("properti", "hotel") else 1
    data["multi_obyek"] = ya(obyek >= 2)
    if "jumlah_obyek" in hanya:
        data["jumlah_obyek"] = str(obyek)
        for o in range(1, obyek + 1):
            for a, n in (("bangunan", profil.bangunan), ("sarana", profil.sarana)):
                data[f"jumlah_obyek{o}_{a}"] = str(n)
                data |= {f"obyek{o}_{a}{i}_nama": ya(i <= n) for i in range(1, MAKS_ULANG + 1)}
        hanya |= {k for k in data if k.startswith(("jumlah_obyek", "obyek"))}
    if profil.jenis_obyek == "mesin":          # mesin & peralatan saja: bagian tanah & tata kota hilang
        ada = {k for s in syarat for k in kunci_syarat(s)}
        tanah = {k for k in TANAH_PROFIL | {f"obyek1_{k}" for k in TANAH_PROFIL} if k in ada}
        data |= dict.fromkeys(tanah, "")
        hanya |= tanah
    if not profil.pendekatan:
        hanya.discard("pendekatan_penilaian")
    isian = {k: data[k] for k in ("tujuan_penugasan", "jenis_obyek", "standar_laporan", "pendekatan_penilaian",
                                  "jumlah_obyek") if k in hanya and data.get(k)}
    return {k: v for k, v in data.items() if k in hanya}, hanya, isian


def terapkan_profil(templates: dict[str, bytes], profil: Profil, syarat: set[str]) -> dict[str, bytes]:
    """Template dengan bagian profil sudah diselesaikan (syarat lain tetap)."""
    data, hanya, _ = data_profil(profil, syarat)
    if not hanya:
        return templates
    return {n: template_setelah_kondisi(isi, data, hanya) for n, isi in templates.items()}


def tambah_baris_profil(baris: list["BarisFormulir"], isian: dict[str, str]) -> list["BarisFormulir"]:
    """Isian profil sungguhan (tujuan, pendekatan) ikut di formulir dan sudah terisi."""
    ada = {b.kunci: b for b in baris}
    for k, v in isian.items():
        if k in ada:
            ada[k].nilai = v
        else:
            baris.insert(0, BarisFormulir(
                kunci=k, label=_label(k), kelompok="Profil laporan", status=PENENTU, nilai=v,
                petunjuk="Dipilih di profil laporan. Mengatur bagian laporan yang muncul.",
                pilihan=pilihan_untuk(k)))
    return baris


def pilihan_untuk(kunci: str) -> list[str]:
    if re.fullmatch(r"(bangunan|sarana)\d+_kondisi", kunci) or kunci in ("kondisi_bangunan", "kapal_kondisi"):
        return KONDISI
    return PILIHAN.get(kunci, [])


@dataclass
class BarisFormulir:
    kunci: str
    label: str
    kelompok: str
    status: str
    contoh: str = ""
    petunjuk: str = ""
    pilihan: list[str] = field(default_factory=list)
    tipe: str = "teks"
    nilai: str = ""             # isian awal (dari profil laporan)


def _kalimat(teks: str) -> str:
    teks = teks.strip()
    return teks if teks.endswith((".", "!", "?", ")")) else teks + "."


def _label(kunci: str) -> str:
    teks = kunci.replace("_", " ")
    teks = re.sub(r"\b(np|nl)\b", lambda m: {"np": "nilai pasar", "nl": "nilai likuidasi"}[m[1]], teks)
    return teks[:1].upper() + teks[1:]


def _kelompok(kunci: str, kamus: Kamus) -> str:
    if m := _OBYEK_I.match(kunci):
        return f"Obyek {m[1]}"
    if e := kamus.entri.get(kunci):
        return e.kelompok or "Lainnya"
    for pola, nama in (
        (r"bangunan\d+_", "Bangunan"), (r"sarana\d+_", "Sarana pelengkap"), (r"(np|nl)_", "Hasil penilaian"),
        (r"(klien|pengguna)_", "Klien"), (r"(%s)_" % "|".join(PERAN), "Tim penilai"),
    ):
        if re.match(pola, kunci):
            return nama
    return "Lainnya"


def _petunjuk_penentu(kunci: str, syarat: set[str]) -> str:
    bagian = [label for label, s in BAGIAN if s in syarat and kunci_syarat(s) == [kunci]]
    kata = sorted({m[1] for s in syarat for m in re.finditer(rf"^{re.escape(kunci)}\s*~\s*(\w+)", s)})
    teks = []
    if kata:
        teks.append("Memuat kata " + " / ".join(f"'{k}'" for k in kata) + " menentukan uraian yang muncul.")
    if bagian and not kata:
        teks.append("Diisi = muncul: " + "; ".join(bagian) + ". Kosong = bagian itu hilang.")
    elif not kata:
        teks.append("Diisi = bagian bersyaratnya muncul; kosongkan bila tidak ada.")
    return " ".join(teks)


_OBYEK_I = re.compile(r"obyek(\d+)_")


def _hapus_indeks(kunci: str) -> str:
    """bangunan3_nama → bangunan1_nama (entri kamus salinan pertama)."""
    return re.sub(r"^(bangunan|sarana)\d+_", r"\g<1>1_", kunci)


def _entri(kamus: Kamus, kunci: str):
    """Entri kamus; kunci per obyek (obyek2_alamat, obyek1_bangunan2_nama) memakai entri kunci dasarnya."""
    if e := kamus.entri.get(kunci):
        return e
    if m := _OBYEK_I.match(kunci):
        dalam = kunci[m.end():]
        return (kamus.entri.get(dalam) or kamus.entri.get(_hapus_indeks(dalam))
                or kamus.entri.get("obyek_" + dalam))
    return None
# Laporan multi obyek: total dihitung dari data per obyek
KETERANGAN_MULTI = {
    "luas_tanah": "Laporan multi obyek: bila kosong = jumlah obyek<i>_luas_tanah.",
    "luas_bangunan": "Laporan multi obyek: bila kosong = jumlah obyek<i>_luas_bangunan.",
}


def susun_formulir(
    keb: KebutuhanTemplate, kamus: Kamus, contoh: dict[str, str] | None = None,
) -> list[BarisFormulir]:
    """Baris formulir untuk data yang dibutuhkan template, urut per kelompok kamus."""
    contoh = contoh or {}
    dasar = {kunci_dasar(ph) for ph in keb.efektif} - TIDAK_DIKETIK - keb.frasa_dipakai
    dasar = {k for k in dasar if not k.startswith("frasa_")}
    # Isian otomatis per obyek (bab per obyek POJK) tidak perlu baris
    dasar = {k for k in dasar if not ((m := _OBYEK_I.match(k)) and k[m.end():] in OTOMATIS_PER_OBYEK)}
    # Rekonsiliasi berbobot: indikasi & bobot per pendekatan tidak tertulis di template, tetapi dipakai hitungannya
    for k in {kunci_dasar(ph) for ph in keb.efektif}:
        if k.endswith("tabel_rekonsiliasi"):
            a = k[:-len("tabel_rekonsiliasi")]
            dasar |= {a + "indikasi_pendapatan", a + "indikasi_biaya", a + "bobot_pendapatan", a + "bobot_biaya"}
    # POJK multi obyek: isian per obyek yang boleh kosong (= isian umum) — isian umumnya ikut di formulir
    dasar |= {k[m.end():] for k in dasar if (m := _OBYEK_I.match(k)) and k[m.end():] in WARIS_OBYEK}
    tetap = {kunci_dasar(ph) for ph in keb.tanpa_syarat}
    syarat_norm = {" ".join(s.split()) for s in keb.syarat}
    kunci_syarat_semua = {k for s in syarat_norm for k in kunci_syarat(s)}
    ditulis = {kunci_dasar(ph) for ph in keb.placeholders}
    # Saklar: kunci yang mengatur bagian besar laporan, atau hanya dipakai sebagai syarat
    saklar = {k for label, s in BAGIAN if s in syarat_norm for k in kunci_syarat(s)} | {
        k for s in syarat_norm for k in kunci_syarat(s) if "~" in s or "=" in s
    } | (kunci_syarat_semua - ditulis)

    # Komponen nilai untuk menyusun resume (rincian_nilai) otomatis
    ada_rincian = any(kunci_dasar(ph) == "rincian_nilai" for ph in keb.efektif)
    likuidasi = any(kunci_dasar(ph) == "nilai_likuidasi_ribuan" for ph in keb.efektif)
    komponen: list[str] = []
    obyek = sorted({int(m[1]) for k in dasar if (m := _OBYEK_I.match(k))})
    bab_obyek = obyek and any(k.endswith("_bab") or k.endswith("_pendekatan_penilaian") for k in dasar
                              if _OBYEK_I.match(k))
    if ada_rincian and bab_obyek:   # POJK: semua komponen per obyek (bab penilaian per obyek)
        for i in obyek:
            a = f"obyek{i}_"
            syarat_k = {"tanah": {"luas_tanah"}, "bangunan": {"luas_bangunan", "tipe_bangunan", "bangunan1_nama"},
                        "sarana": {"sarana1_nama"}, "peralatan": {"rincian_peralatan"},
                        "kendaraan": {"rincian_kendaraan"}, "ffe": {"rincian_ffe"},
                        "peralatan_kantor": {"rincian_peralatan_kantor"}, "tanaman": {"rincian_tanaman"}}
            for k, _, _ in KOMPONEN:
                if {a + x for x in syarat_k.get(k, set())} & dasar:
                    komponen += [f"{a}np_{k}"] + ([f"{a}nl_{k}"] if likuidasi else [])
    elif ada_rincian and obyek:     # multi obyek: tanah, bangunan, sarana per obyek; lainnya tetap total
        for i in obyek:
            a = f"obyek{i}_"
            for k in ("tanah", "bangunan", "sarana"):
                if k == "bangunan" and not ({a + "luas_bangunan", a + "bangunan1_nama"} & dasar):
                    continue
                if k == "sarana" and not ({a + "sarana1_nama"} & dasar):
                    continue
                komponen += [f"{a}np_{k}"] + ([f"{a}nl_{k}"] if likuidasi else [])
    if ada_rincian and not bab_obyek:
        for k, _, _ in KOMPONEN:
            if obyek and k in ("tanah", "bangunan", "sarana"):
                continue
            if k == "sarana" and not ({"sarana1_nama"} & dasar):
                continue
            if k == "bangunan" and not ({"luas_bangunan", "bangunan1_nama"} & dasar):
                continue
            if k == "tanah" and "luas_tanah" not in dasar:
                continue
            if k == "peralatan" and not ({"rincian_peralatan"} & dasar):
                continue
            if k == "kendaraan" and not ({"rincian_kendaraan"} & dasar):
                continue
            if k == "tanaman" and not ({"rincian_tanaman"} & dasar):
                continue
            if k == "ffe" and "rincian_ffe" not in dasar:
                continue
            if k == "peralatan_kantor" and "rincian_peralatan_kantor" not in dasar:
                continue
            komponen.append(f"np_{k}")
            if likuidasi:
                komponen.append(f"nl_{k}")
    dasar |= set(komponen)

    peran = tuple(f"{p}_" for p in PERAN)
    baris = []
    for k in dasar:
        e = _entri(kamus, k)
        petunjuk = [e.keterangan] if e and e.keterangan else []
        if k in KETERANGAN_RUPIAH_DARI_USD and "nilai_pasar_usd" in dasar:
            status = OTOMATIS
            petunjuk = [KETERANGAN_RUPIAH_DARI_USD[k]]
        elif k in KETERANGAN_OTOMATIS and (k not in ("nilai_pasar", "nilai_likuidasi") or komponen):
            status = OTOMATIS
            petunjuk = [KETERANGAN_OTOMATIS[k]]
        elif obyek and k in KETERANGAN_MULTI:
            status = OTOMATIS
            petunjuk = [KETERANGAN_MULTI[k]]
        elif (m := _OBYEK_I.match(k)) and k[m.end():] in WARIS_OBYEK:
            status = OTOMATIS
            petunjuk = [f"Bila kosong = {k[m.end():]} (isian umum untuk semua obyek); isi bila obyek ini berbeda."]
        elif (m := _OBYEK_I.match(k)) and (d := k[m.end():]) in KETERANGAN_OTOMATIS:
            status = OTOMATIS
            petunjuk = [KETERANGAN_OTOMATIS[d].replace(d.split("_")[0] + "_", f"obyek{m[1]}_" + d.split("_")[0] + "_", 1)]
        elif k == "pemilik_nama" and "debitur_nama" in dasar and "tujuan_penugasan" not in dasar:
            # lelang lama, atau induk yang profilnya lelang (tujuan_penugasan sudah diselesaikan)
            status = OTOMATIS
            petunjuk = ["Bila kosong = klien_nama (pemohon lelang)."]
        elif k == "pemilik_nama" and "kapal_nama" in dasar:
            status = OTOMATIS
            petunjuk = ["Bila kosong = klien_nama. Isi bila pemilik kapal bukan pemberi tugas."]
        elif k == "kurs_usd" and "nilai_pasar_usd" in tetap:
            status = WAJIB      # laporan dalam US$ (profil): padanan Rupiah dihitung dari kurs
            petunjuk = petunjuk or ["Kurs tengah BI pada tanggal penilaian; padanan Rupiah = US$ × kurs."]
        elif k.startswith("nl_") or re.match(r"obyek\d+_nl_", k):
            status = OPSIONAL
            petunjuk = ["Isi hanya bila likuidasi komponen ini tidak memakai diskon_likuidasi."]
        elif k.startswith("np_") or re.match(r"obyek\d+_np_", k):
            status = OPSIONAL
            petunjuk = ["Isi untuk setiap komponen yang dinilai, dalam Rupiah penuh (mis. 68040000). "
                        "Nilai pasar total dan resume dihitung darinya."]
        elif k in KUNCI_KLIEN or k.startswith(peran):
            status = DROPDOWN
            petunjuk.append("Boleh dikosongkan bila dipilih dari daftar proposal / master tim di aplikasi.")
        elif k in saklar:
            status = PENENTU
            petunjuk = petunjuk or [_petunjuk_penentu(k, syarat_norm)]
        elif k in kunci_syarat_semua:
            status = OPSIONAL
            petunjuk = petunjuk or ["Kosong = baris atau kalimatnya hilang dari laporan."]
        elif k in tetap:
            status = WAJIB
        else:
            status = OPSIONAL
        baris.append(BarisFormulir(
            kunci=k,
            label=(e.label if e and e.label else _label(k)) + (f" (obyek {m[1]})" if (m := _OBYEK_I.match(k)) else ""),
            kelompok=_kelompok(k, kamus),
            status=status,
            contoh=contoh.get(k) or (e.contoh if e else ""),
            petunjuk=" ".join(_kalimat(p) for p in petunjuk if p).replace("<TAB>", "⇥"),
            pilihan=pilihan_untuk(k),
            tipe=(e.tipe if e and e.tipe else ("rupiah" if re.match(r"(obyek\d+_)?n[pl]_", k) else "teks")),
        ))

    urutan_kamus = {k: i for i, k in enumerate(kamus.entri)}
    urutan_kelompok: dict[str, int] = {}
    for e in kamus.entri.values():
        urutan_kelompok.setdefault(e.kelompok, len(urutan_kelompok))

    def _urut(b: BarisFormulir):
        m = _OBYEK_I.match(b.kunci)
        dalam = b.kunci[m.end():] if m else b.kunci          # obyek1_bangunan2_nama → bangunan2_nama
        nomor = re.match(r"(bangunan|sarana)(\d+)", dalam)
        return (
            urutan_kelompok.get(b.kelompok, 99), int(m[1]) if m else 0, b.kelompok,
            (dalam.startswith("sarana"), int(nomor[2])) if nomor else (False, 0),
            urutan_kamus.get(dalam, urutan_kamus.get(_hapus_indeks(dalam), 10_000)), b.kunci,
        )
    return sorted(baris, key=_urut)


# =============================================================================
# Tulis ke Excel
# =============================================================================

KOLOM = ["Key", "Nilai", "Label", "Kelompok", "Status", "Contoh isian", "Petunjuk"]
KOLOM_AI = ["Sumber", "Lokasi", "Keyakinan", "Catatan AI"]
_WARNA_KELOMPOK = ["FFFFFF", "F3F6FA"]
_WARNA_STATUS = {WAJIB: "C0392B", PENENTU: "8E44AD", OTOMATIS: "2E7D32", DROPDOWN: "1565C0"}
_TIPIS = Side(style="thin", color="D0D5DD")


@dataclass
class IsianTerisi:
    nilai: str
    sumber: str = ""
    lokasi: str = ""
    keyakinan: str = ""
    catatan: str = ""


def buat_formulir(
    baris: list[BarisFormulir],
    judul: str,
    terisi: dict[str, IsianTerisi] | None = None,
) -> bytes:
    """Excel formulir. terisi: hasil isian (mis. dari AI) beserta sumbernya."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Laporan"
    kolom = KOLOM + (KOLOM_AI if terisi is not None else [])
    ws.append(kolom)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(vertical="center")
    lebar = {"A": 26, "B": 50, "C": 30, "D": 16, "E": 20, "F": 40, "G": 50, "H": 24, "I": 14, "J": 11, "K": 40}
    for huruf, w in lebar.items():
        if ord(huruf) - 64 <= len(kolom):
            ws.column_dimensions[huruf].width = w
    ws.freeze_panes = "C2"

    pilihan_ws = wb.create_sheet("Pilihan")
    pilihan_ws.sheet_state = "hidden"
    daftar_pilihan: dict[tuple[str, ...], str] = {}

    terisi = terisi or {}
    kelompok_lalu, warna = None, 1
    for r, b in enumerate(baris, start=2):
        if b.kelompok != kelompok_lalu:
            kelompok_lalu, warna = b.kelompok, 1 - warna
        isi = terisi.get(b.kunci)
        nilai = [b.kunci, isi.nilai if isi else b.nilai, b.label, b.kelompok, b.status, b.contoh, b.petunjuk]
        if len(kolom) > len(KOLOM):
            nilai += [isi.sumber, isi.lokasi, isi.keyakinan, isi.catatan] if isi else ["", "", "", ""]
        for c, v in enumerate(nilai, start=1):
            sel = ws.cell(r, c, v or None)
            sel.fill = PatternFill("solid", fgColor=_WARNA_KELOMPOK[warna])
            sel.alignment = Alignment(wrap_text=c in (2, 6, 7, 11), vertical="top")
            sel.border = Border(bottom=_TIPIS)
        ws.cell(r, 2).number_format = "@"          # teks: Excel tidak mengubah 00382, 35%, tanggal
        ws.cell(r, 2).fill = PatternFill("solid", fgColor="FFFDE7")
        ws.cell(r, 6).font = Font(italic=True, color="667085")
        ws.cell(r, 7).font = Font(color="475467")
        if b.status in _WARNA_STATUS:
            ws.cell(r, 5).font = Font(bold=b.status == WAJIB, color=_WARNA_STATUS[b.status])
        if isi and isi.keyakinan in ("rendah", "sedang"):
            ws.cell(r, 2).fill = PatternFill("solid", fgColor="FFE0B2" if isi.keyakinan == "rendah" else "FFF3C4")
        if b.pilihan:
            kunci_p = tuple(b.pilihan)
            if kunci_p not in daftar_pilihan:
                col = len(daftar_pilihan) + 1
                for i, p in enumerate(b.pilihan, start=1):
                    pilihan_ws.cell(i, col, p)
                huruf = openpyxl.utils.get_column_letter(col)
                daftar_pilihan[kunci_p] = f"Pilihan!${huruf}$1:${huruf}${len(b.pilihan)}"
            dv = DataValidation(type="list", formula1=f"={daftar_pilihan[kunci_p]}", allow_blank=True,
                                showErrorMessage=False)   # pilihan = saran; teks lain tetap boleh
            ws.add_data_validation(dv)
            dv.add(ws.cell(r, 2))

    p = wb.create_sheet("Petunjuk", 1)
    baris_petunjuk = [
        ("Petunjuk", judul),
        ("Cara mengisi", "Isi kolom Nilai (B). Kolom lain hanya keterangan dan boleh dibiarkan. "
                         "Jangan ubah kolom Key (A)."),
        ("Status", f"{WAJIB}: selalu muncul di laporan. {PENENTU}: isinya menentukan bagian laporan yang "
                   f"muncul. {OPSIONAL}: hanya di bagian bersyarat. {OTOMATIS}: dihitung aplikasi bila "
                   f"kosong. {DROPDOWN}: dipilih dari daftar proposal / master tim di aplikasi."),
        ("Daftar", "Satu butir per baris di dalam sel (Alt+Enter)."),
        ("Tab", "Tab tidak perlu diketik: batas_tanah ditulis 'Sebelah utara : Rumah', satu per baris."),
        ("Angka", "Kolom Nilai berformat Teks agar nomor sertifikat 00382 dan 35% tidak diubah Excel. "
                  "Rupiah boleh ditulis 68040000 atau 68.040.000."),
        ("Dropdown", "Sel berpanah menyediakan pilihan; teks lain tetap boleh diketik."),
        ("Contoh", "Kolom 'Contoh isian' berisi data fiktif sebagai panduan format, bukan untuk disalin."),
    ]
    if terisi:
        baris_petunjuk.append((
            "Diisi AI", "Nilai diisi Claude dari dokumen sumber. Sel oranye = keyakinan rendah, kuning = sedang. "
                        "Periksa setiap nilai terhadap kolom Sumber dan Lokasi sebelum dipakai."))
    for b in baris_petunjuk:
        p.append(b)
    p.column_dimensions["A"].width = 16
    p.column_dimensions["B"].width = 110
    for row in p.iter_rows():
        row[0].font = Font(bold=True)
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    p["B1"].font = Font(bold=True)

    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def baca_contoh_sheet(xlsx_bytes: bytes) -> dict[str, str]:
    """Key | nilai dari sheet pertama contoh lembar kerja (untuk kolom 'Contoh isian')."""
    from .terbilang import format_nilai

    wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb.worksheets[0]
    hasil = {}
    for r in ws.iter_rows(min_row=2, max_col=2, values_only=True):
        if len(r) == 2 and r[0]:
            k = format_nilai(r[0])
            hasil[k] = format_nilai(r[1], k)
    return hasil
