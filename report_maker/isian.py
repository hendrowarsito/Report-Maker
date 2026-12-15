"""
Isian lembar kerja (tanpa AI):

1. Data turunan otomatis — angka ribuan, rincian resume, jumlah sertifikat, dan
   nilai bawaan lain dihitung dari data dasar agar tidak diketik dua kali.
2. Pemeriksaan isian — sisa data contoh fiktif, isian penentu struktur laporan yang
   tidak dikenali, angka yang tidak cocok, titik ganda, nomor sertifikat terpotong.
3. Ringkasan bagian laporan yang muncul / tidak muncul untuk dikonfirmasi user.
"""
import re
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

import openpyxl

from .kondisi import evaluasi
from .pemeriksaan import Hasil
from .terbilang import _terbilang_bilangan, format_nilai, format_ribuan, format_rupiah, parse_angka

# =============================================================================
# 1. Data turunan otomatis
# =============================================================================

# (akhiran kunci, label resume, kunci luas) — np_tanah, nl_tanah, …
KOMPONEN = [
    ("tanah", "Tanah", "luas_tanah"),
    ("bangunan", "Bangunan", "luas_bangunan"),
    ("sarana", "Sarana Pelengkap Lainnya", None),
    ("tanaman", "Tanaman", None),
    ("ffe", "Furniture, Fixture, dan Peralatan Hotel", None),
    ("peralatan", "Mesin dan Peralatan", None),
    ("peralatan_kantor", "Peralatan Kantor", None),
    ("kendaraan", "Kendaraan", None),
]
# Laporan hotel: label resume mengikuti kebiasaan laporan hotel
LABEL_HOTEL = {"peralatan": "Mesin-Mesin", "kendaraan": "Kendaraan Bermotor"}


def komponen_untuk(data: dict) -> list[tuple[str, str, str | None]]:
    """KOMPONEN dengan label sesuai jenis obyek (hotel: Mesin-Mesin, Kendaraan Bermotor)."""
    if _isi(data, "jenis_obyek").lower() != "hotel":
        return KOMPONEN
    return [(k, LABEL_HOTEL.get(k, label), luas) for k, label, luas in KOMPONEN]


@dataclass
class Turunan:
    nilai: str
    asal: str          # keterangan untuk tabel Kelengkapan Data


def _isi(data: dict, k: str) -> str:
    return str(data.get(k, "") or "").strip()


def _angka(data: dict, k: str) -> float | None:
    return parse_angka(_isi(data, k)) if _isi(data, k) else None


def bilangan_kurung(n: int) -> str:
    """2 → '2 (dua)'."""
    return f"{n} ({_terbilang_bilangan(n).lower()})"


def _baris(teks: str) -> list[str]:
    return [b for b in (x.strip() for x in teks.splitlines()) if b]


def rapikan_isian(data: dict[str, str]) -> dict[str, Turunan]:
    """
    Isian yang ditulis dengan cara mudah diubah ke format template:
    - batas_tanah "Sebelah utara : Rumah" → arah Tab : Tab batas (Tab tak bisa diketik di sel Excel)
    - rincian_nilai dengan pemisah "|" → Tab
    """
    hasil: dict[str, Turunan] = {}
    for kunci in [k for k in data if k == "batas_tanah" or re.fullmatch(r"obyek\d+_batas_tanah", str(k))]:
        batas = _isi(data, kunci)
        if batas and "\t" not in batas and ":" in batas:
            baris = [re.sub(r"\s*:\s*", "\t:\t", b, count=1) for b in batas.splitlines()]
            hasil[kunci] = Turunan("\n".join(baris), "dirapikan: ':' jadi kolom bertab")
    rincian = _isi(data, "rincian_nilai")
    if rincian and "|" in rincian:
        baris = ["\t".join(s.strip() for s in b.split("|")) for b in rincian.splitlines()]
        hasil["rincian_nilai"] = Turunan("\n".join(baris), "dirapikan: '|' jadi kolom bertab")
    return hasil


def diskon_pecahan(teks: str) -> float | None:
    """'35%' / '35' / '0,35' → 0.35."""
    a = parse_angka(teks) if teks else None
    if a is None:
        return None
    return a / 100 if ("%" in teks or a >= 1) else a


_OBYEK = re.compile(r"obyek(\d+)_")


def indeks_obyek(data: dict) -> list[int]:
    """Nomor obyek pada laporan multi obyek: dari jumlah_obyek, atau indeks obyek<i>_* yang terisi."""
    j = _isi(data, "jumlah_obyek")
    if j.isdigit():
        return list(range(1, min(int(j), 50) + 1))
    return sorted({int(m.group(1)) for k, v in data.items() if (m := _OBYEK.match(str(k))) and str(v or "").strip()})


def _lokasi_singkat(d: dict, a: str) -> str:
    return ", ".join(x for x in (_isi(d, f"{a}kabupaten"), _isi(d, f"{a}provinsi")) if x)


def gabung_dan(daftar: list[str]) -> str:
    """['A'] → 'A'; ['A', 'B', 'C'] → 'A, B, dan C'."""
    if len(daftar) <= 2:
        return " dan ".join(daftar)
    return ", ".join(daftar[:-1]) + ", dan " + daftar[-1]


def _persen(data: dict, k: str) -> float | None:
    """'7,03%' → 0.0703; '0,0703' (tanpa %) → 0.0703 bila ≤ 1, selain itu dianggap persen."""
    t = _isi(data, k)
    if not t:
        return None
    v = parse_angka(t)
    if v is None:
        return None
    return v / 100 if "%" in t or v > 1 else v


def _fmt_persen(v: float) -> str:
    """0.1203 → '12,03%'; 0.7 → '70%' (tanpa ',00')."""
    t = f"{v * 100:,.2f}".replace(",", "#").replace(".", ",").replace("#", ".")
    return (t[:-3] if t.endswith(",00") else t) + "%"


def _fmt_desimal(v: float) -> str:
    return f"{v:.2f}".replace(".", ",")


def hitung_wacc(data: dict) -> dict[str, Turunan]:
    """
    Tingkat diskonto hotel (CAPM + WACC), hanya untuk isian yang kosong:
    DER = Wd ÷ We; βL = βU × (1 + DER); ke = Rf + βL × RPm − RBDS; WACC = ke × We + kd × Wd.
    """
    hasil: dict[str, Turunan] = {}
    d = dict(data)

    def set_(k, v, asal):
        if not _isi(d, k):
            d[k] = v
            hasil[k] = Turunan(v, asal)

    we, wd = _persen(d, "bobot_ekuitas"), _persen(d, "bobot_utang")
    if we is None and wd is not None:
        set_("bobot_ekuitas", _fmt_persen(1 - wd), "100% − bobot_utang")
    elif wd is None and we is not None:
        set_("bobot_utang", _fmt_persen(1 - we), "100% − bobot_ekuitas")
    we, wd = _persen(d, "bobot_ekuitas"), _persen(d, "bobot_utang")
    if we and wd is not None:
        set_("der", _fmt_persen(wd / we), "bobot_utang ÷ bobot_ekuitas")
    bu, der = _angka(d, "beta_unlevered"), _persen(d, "der")
    if bu is not None and der is not None:
        set_("beta_relevered", _fmt_desimal(bu * (1 + der)), "beta_unlevered × (1 + der)")
    rf, rpm, bl = _persen(d, "rf"), _persen(d, "rpm"), _angka(d, "beta_relevered")
    if rf is not None and rpm is not None and bl is not None:
        # angka yang ditulis (2 desimal) dipakai agar perhitungan di laporan dapat ditelusuri
        ke = rf + bl * rpm - (_persen(d, "rbds") or 0)
        set_("ke", _fmt_persen(ke), "rf + beta_relevered × rpm − rbds")
    ke, kd = _persen(d, "ke"), _persen(d, "kd")
    if ke is not None and kd is not None and we is not None and wd is not None:
        set_("wacc", _fmt_persen(ke * we + kd * wd), "ke × bobot_ekuitas + kd × bobot_utang")
    if _isi(d, "wacc"):
        set_("tingkat_diskonto", _isi(d, "wacc"), "sama dengan wacc")
    return hasil


PENDEKATAN_REKON = [("pendapatan", "Pendekatan Pendapatan"), ("biaya", "Pendekatan Biaya"),
                    ("pasar", "Pendekatan Pasar")]


def hitung_rekonsiliasi(data: dict) -> dict[str, Turunan]:
    """
    Rekonsiliasi berbobot dari indikasi_<pendekatan> dan bobot_<pendekatan> (bila hanya satu bobot yang kosong,
    bobotnya = 100% − bobot lain). Hasil: rekonsiliasi_bobot, tabel_rekonsiliasi, nilai_rekonsiliasi.
    """
    ada = [(k, label, _angka(data, f"indikasi_{k}")) for k, label in PENDEKATAN_REKON
           if _angka(data, f"indikasi_{k}") is not None]
    if len(ada) < 2:
        return {}
    bobot = {k: _persen(data, f"bobot_{k}") for k, _, _ in ada}
    kosong = [k for k, v in bobot.items() if v is None]
    hasil: dict[str, Turunan] = {}
    if len(kosong) == 1:
        sisa = 1 - sum(v for v in bobot.values() if v is not None)
        bobot[kosong[0]] = sisa
        hasil[f"bobot_{kosong[0]}"] = Turunan(_fmt_persen(sisa), "100% − bobot pendekatan lain")
    if any(v is None for v in bobot.values()):
        return hasil
    tertimbang = {k: v * bobot[k] for k, _, v in ada}
    total = sum(tertimbang.values())
    hasil["rekonsiliasi_bobot"] = Turunan(
        "\n".join(f"{label}: {_fmt_persen(bobot[k])}" for k, label, _ in ada), "dari bobot_<pendekatan>")
    hasil["tabel_rekonsiliasi"] = Turunan(
        "\n".join("\t".join([label, format_rupiah(round(v)), _fmt_persen(bobot[k]), format_rupiah(round(tertimbang[k]))])
                  for k, label, v in ada), "indikasi_<pendekatan> × bobot_<pendekatan>")
    hasil["bobot_total"] = Turunan(_fmt_persen(sum(bobot.values())), "jumlah bobot")
    hasil["nilai_rekonsiliasi"] = Turunan(str(round(total)), "Σ indikasi × bobot")
    np_ = _angka(data, "nilai_pasar")
    if np_ is not None and abs(np_ - total) >= 1:
        hasil["nilai_rekonsiliasi_dibulatkan"] = Turunan("ya", "nilai_pasar ≠ nilai_rekonsiliasi (pembulatan)")
    return hasil


def kunci_tak_terpakai(kunci, dipakai: set[str]) -> list[str]:
    """
    Key lembar kerja yang tidak dipakai template maupun hitungan aplikasi. Data per obyek (obyek2_alamat) dianggap
    dipakai bila padanannya dipakai di blok ulang (obyek1_alamat); np_/nl_/indikasi_/bobot_ dipakai hitungan.
    """
    def dasar(k: str) -> str:
        return re.sub(r"^obyek\d+_", "", k)
    pakai = {dasar(k) for k in dipakai} | set(WARIS_OBYEK) | {"diskon_likuidasi"} | {
        f"{a}_{k}" for a in ("np", "nl") for k, _, _ in KOMPONEN} | {
        f"{a}_{k}" for a in ("indikasi", "bobot") for k, _ in PENDEKATAN_REKON}
    return sorted(k for k in set(kunci) if k not in dipakai and dasar(k) not in pakai)


def romawi(n: int) -> str:
    """2 → 'II'; 14 → 'XIV'."""
    hasil = ""
    for nilai, huruf in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"),
                         (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= nilai:
            hasil, n = hasil + huruf, n - nilai
    return hasil


# Laporan POJK multi obyek: isian per obyek (obyek<i>_<kunci>) yang bila kosong memakai isian umum <kunci>
WARIS_OBYEK = (
    "pendekatan_penilaian", "metode_pendapatan", "tanggal_inspeksi", "dasar_satu_pendekatan", "alasan_pendekatan",
    "rf", "tenor_rf", "rpm", "sumber_rpm", "industri_beta", "sumber_beta", "beta_unlevered", "bobot_utang",
    "bobot_ekuitas", "rbds", "kd", "sumber_kd", "pertumbuhan_kekal", "periode_proyeksi", "kenaikan_arr",
    "kenaikan_okupansi", "persen_fnb", "persen_lain", "beban_kamar", "beban_fnb", "beban_lain", "beban_operasional",
    "cadangan_pengganti", "kenaikan_pbb", "kenaikan_asuransi", "management_fee", "bobot_pendapatan", "bobot_biaya",
    "alasan_rekonsiliasi", "keterangan_perhitungan", "prosedur_biaya", "sumber_tata_kota", "tingkat_diskonto",
    "alasan_tingkat_diskonto", "tingkat_kapitalisasi", "alasan_tingkat_kapitalisasi",
)


def lengkapi_otomatis(
    data: dict[str, str], dibutuhkan: set[str], format_spi: bool = True,
) -> dict[str, Turunan]:
    """
    Nilai untuk kunci yang dibutuhkan template tetapi kosong di data.
    Nilai yang sudah diisi user tidak pernah ditimpa.
    format_spi: resume bernomor dengan luas dan kolom likuidasi
    ("1.<Tab>Tanah (72,00 m²)<Tab>NP<Tab>NL"); False = format POJK ("Tanah<Tab>NP").
    """
    d = dict(data)
    komponen_d = komponen_untuk(d)
    hasil: dict[str, Turunan] = {}
    if "pojk" in _isi(d, "standar_laporan").lower():
        format_spi = False      # template induk dengan standar SPI + POJK: resume format POJK

    def set_(k: str, nilai: str, asal: str) -> None:
        if k in dibutuhkan and not _isi(d, k) and nilai:
            d[k] = nilai
            hasil[k] = Turunan(nilai, asal)

    def butuh(k: str) -> bool:
        return k in dibutuhkan or _OBYEK.sub("obyek1_", k) in dibutuhkan

    def set_obyek(k: str, nilai: str, asal: str) -> None:
        if butuh(k) and not _isi(d, k) and nilai:
            d[k] = nilai
            hasil[k] = Turunan(nilai, asal)

    likuidasi = format_spi or "nilai_likuidasi" in dibutuhkan
    diskon = diskon_pecahan(_isi(d, "diskon_likuidasi"))

    # Laporan multi obyek (template dengan blok {{#ulang obyek}}): nilai per obyek → komponen total
    obyek = indeks_obyek(d) if ("multi_obyek" in dibutuhkan or "jumlah_obyek" in dibutuhkan) else []
    multi = len(obyek) >= 2
    # Judul sampul "LAPORAN PENILAIAN HOTEL" bila semua obyek hotel (multi: tiap obyek punya jumlah_kamar atau
    # namanya memuat "hotel"); ada obyek lain (mis. tanah kosong) → tetap "LAPORAN PENILAIAN PROPERTI"
    if _isi(d, "jenis_obyek").lower() == "hotel":
        def hotel_ke(a: str) -> bool:
            return bool(_isi(d, a + "jumlah_kamar")) or "hotel" in _isi(d, a + "nama").lower()
        if not multi or all(hotel_ke(f"obyek{i}_") for i in obyek):
            set_("semua_hotel", "ya", "jenis_obyek hotel dan semua obyek hotel")
    if multi:
        set_("multi_obyek", "ya", f"{len(obyek)} obyek (obyek1_ … obyek{obyek[-1]}_)")
        set_("jumlah_obyek_kalimat", bilangan_kurung(len(obyek)), "banyaknya obyek")
        lokasi = list(dict.fromkeys(x for i in obyek if (x := _lokasi_singkat(d, f"obyek{i}_"))))
        set_("lokasi_multi", gabung_dan(lokasi), "kabupaten/kota & provinsi tiap obyek")
        # POJK multi obyek: daftar obyek di bab I, nomor bab per obyek (II, III, …), isian umum → per obyek
        nama_obyek = []
        for no, i in enumerate(obyek, 1):
            a = f"obyek{i}_"
            nama = _isi(d, a + "nama") or f"Obyek {no}"
            letak = _lokasi_singkat(d, a)
            nama_obyek.append(nama[:1].upper() + nama[1:] + (f" di {letak}" if letak else ""))
            set_obyek(a + "bab", romawi(no + 1), f"nomor bab obyek ke-{no} (bab I = uraian umum)")
            if no >= 2:
                set_obyek(a + "lanjut", "ya", "obyek ke-2 dst. mulai di halaman baru")
            for k in WARIS_OBYEK:
                if _isi(d, k):
                    set_obyek(a + k, _isi(d, k), f"sama dengan {k} (isian umum)")
        set_("daftar_obyek", "\n".join(n + (";" if j < len(nama_obyek) - 2 else "; dan" if j == len(nama_obyek) - 2
                                              else ".") for j, n in enumerate(nama_obyek)),
             "nama & lokasi tiap obyek (obyek<i>_nama)")
        for i in obyek:
            a = f"obyek{i}_"
            if daftar := _baris(_isi(d, a + "daftar_sertifikat")):
                set_obyek(a + "jumlah_sertifikat", bilangan_kurung(len(daftar)), f"jumlah baris {a}daftar_sertifikat")
            elif _isi(d, a + "sertifikat"):
                set_obyek(a + "jumlah_sertifikat", bilangan_kurung(1), "satu sertifikat")
            set_obyek(a + "jumlah_bidang", _isi(d, a + "jumlah_sertifikat"), f"sama dengan {a}jumlah_sertifikat")
            for k, _, _ in komponen_d:
                if likuidasi and diskon is not None and _angka(d, f"{a}np_{k}") is not None \
                        and _angka(d, f"{a}nl_{k}") is None:
                    d[f"{a}nl_{k}"] = str(round(_angka(d, f"{a}np_{k}") * (1 - diskon)))
            for awal, total in (("np", "nilai_pasar"), ("nl", "nilai_likuidasi")):
                ada = [k for k, _, _ in komponen_d if _angka(d, f"{a}{awal}_{k}") is not None]
                if ada and not _isi(d, a + total):
                    d[a + total] = str(round(sum(_angka(d, f"{a}{awal}_{k}") for k in ada)))
                    if butuh(a + total):
                        hasil[a + total] = Turunan(d[a + total], "jumlah " + " + ".join(f"{a}{awal}_{k}" for k in ada))
            # Bab per obyek (POJK): komponen, CAPM/WACC, dan rekonsiliasi dihitung dari isian obyek ini
            hotel = _isi(d, "jenis_obyek").lower() == "hotel"
            ada = [(k, label.lower()) for k, label, _ in komponen_d if _angka(d, f"{a}np_{k}") is not None]
            indeks = {"ffe", "peralatan", "peralatan_kantor"} if hotel else set()
            set_obyek(a + "komponen_biaya", gabung_dan([lb for k, lb in ada if k not in {"tanah", "kendaraan"} | indeks]),
                      f"komponen bernilai {a}np_* selain tanah dan kendaraan")
            set_obyek(a + "komponen", gabung_dan([lb for k, lb in ada if k not in ("tanah", "kendaraan")]),
                      f"komponen bernilai {a}np_* selain tanah dan kendaraan")
            set_obyek(a + "komponen_indeks", gabung_dan([lb for k, lb in ada if k in indeks]),
                      f"FF&E, mesin, dan peralatan kantor bernilai ({a}np_*)")
            set_obyek(a + "komponen_hotel", gabung_dan([lb for k, lb in ada if k != "kendaraan"]),
                      f"komponen bernilai {a}np_* selain kendaraan")
            sub = ({k: d[k] for k in WARIS_OBYEK if _isi(d, k)} | {k[len(a):]: v for k, v in d.items()
                   if k.startswith(a)} | {"jenis_obyek": _isi(d, "jenis_obyek")})
            for k, t in (hitung_wacc(sub) | hitung_rekonsiliasi(sub)).items():
                set_obyek(a + k, t.nilai, f"{a}: {t.asal}")
                sub[k] = t.nilai
        # Komponen total = jumlah komponen semua obyek (np_tanah = obyek1_np_tanah + obyek2_np_tanah + …)
        for awal in ("np", "nl"):
            for k, _, luas in komponen_d:
                isi = [i for i in obyek if _angka(d, f"obyek{i}_{awal}_{k}") is not None]
                if isi and _angka(d, f"{awal}_{k}") is None:
                    d[f"{awal}_{k}"] = str(round(sum(_angka(d, f"obyek{i}_{awal}_{k}") for i in isi)))
        for luas in ("luas_tanah", "luas_bangunan"):
            isi = [v for i in obyek if (v := _angka(d, f"obyek{i}_{luas}")) is not None]
            if isi:
                set_(luas, format_ribuan(sum(isi)), f"jumlah {luas} semua obyek")
    komp = [(k, label, luas) for k, label, luas in komponen_d if _angka(d, f"np_{k}") is not None]
    # Nilai likuidasi per komponen = nilai pasar × (1 − diskon), bila tidak diisi sendiri
    nl_turunan = set()
    if likuidasi and diskon is not None:
        for k, _, _ in komp:
            if _angka(d, f"nl_{k}") is None:
                d[f"nl_{k}"] = str(round(_angka(d, f"np_{k}") * (1 - diskon)))
                nl_turunan.add(k)

    # Nilai total dari komponen (np_tanah + np_bangunan + …)
    for awal, total in (("np", "nilai_pasar"), ("nl", "nilai_likuidasi")):
        ada = [k for k, _, _ in komponen_d if _angka(d, f"{awal}_{k}") is not None]
        if ada:
            jumlah = sum(_angka(d, f"{awal}_{k}") for k in ada)
            asal = "jumlah " + " + ".join(f"{awal}_{k}" for k in ada)
            if awal == "nl" and nl_turunan:
                asal += f" (nl = np × (1 − {_isi(d, 'diskon_likuidasi')}))"
            set_(total, str(round(jumlah)), asal)
    def bernilai(k: str) -> bool:
        return _angka(d, f"np_{k}") is not None or any(_angka(d, f"obyek{i}_np_{k}") is not None
                                                       for i in indeks_obyek(d))

    # Komponen yang dinilai dengan pendekatan biaya (selain tanah): "bangunan dan mesin dan peralatan"
    if "komponen_biaya" in dibutuhkan:
        # hotel: FF&E, mesin, dan peralatan kantor diuraikan terpisah (metode indeks biaya) → tidak ikut BPB m²
        luar = {"tanah", "kendaraan"} | ({"ffe", "peralatan", "peralatan_kantor"} if _isi(d, "jenis_obyek").lower() == "hotel" else set())
        ada = [label.lower() for k, label, _ in komponen_d if k not in luar and bernilai(k)]
        set_("komponen_biaya", gabung_dan(ada), "komponen bernilai selain tanah dan kendaraan (np_<komponen>)"
             + ("; hotel: tanpa FF&E/mesin/peralatan kantor" if luar - {"tanah", "kendaraan"} else ""))
    # Laporan hotel: komponen dengan metode indeks biaya, dan komponen yang tercakup pendekatan pendapatan
    ada = [label.lower() for k, label, _ in komponen_d if k in ("ffe", "peralatan", "peralatan_kantor") and bernilai(k)]
    set_("komponen_indeks", gabung_dan(ada), "FF&E, mesin, dan peralatan kantor yang bernilai (np_<komponen>)")
    ada = [label.lower() for k, label, _ in komponen_d if k != "kendaraan" and bernilai(k)]
    set_("komponen_hotel", gabung_dan(ada), "komponen bernilai selain kendaraan (np_<komponen>)")
    for k, t in hitung_wacc(d).items():
        set_(k, t.nilai, t.asal)
    for k, t in hitung_rekonsiliasi(d).items():
        set_(k, t.nilai, t.asal)
    # Nilai dalam US$ (laporan kapal): likuidasi dari diskon, padanan Rupiah = US$ × kurs
    if diskon is not None and (n := _angka(d, "nilai_pasar_usd")) is not None:
        set_("nilai_likuidasi_usd", str(round(n * (1 - diskon))),
             f"nilai_pasar_usd × (1 − {_isi(d, 'diskon_likuidasi')})")
    if kurs := _angka(d, "kurs_usd"):
        for total in ("nilai_pasar", "nilai_likuidasi"):
            if (n := _angka(d, f"{total}_usd")) is not None:
                set_(total, str(round(n * kurs)), f"{total}_usd × kurs_usd")
    for total in ("nilai_pasar", "nilai_likuidasi"):
        if (n := _angka(d, f"{total}_usd")) is not None:
            set_(f"{total}_usd_resume", format_ribuan(round(n)), f"{total}_usd dengan titik ribuan")

    if diskon is not None and (n := _angka(d, "nilai_pasar")) is not None:
        set_("nilai_likuidasi", str(round(n * (1 - diskon))),
             f"nilai_pasar × (1 − {_isi(d, 'diskon_likuidasi')})")

    # Angka ribuan untuk resume (Rp .000,00)
    for total in ("nilai_pasar", "nilai_likuidasi"):
        if (n := _angka(d, total)) is not None:
            set_(f"{total}_ribuan", format_ribuan(round(n / 1000)), f"{total} ÷ 1.000")

    # Rincian resume: multi obyek dikelompokkan per obyek dengan jumlah per obyek
    if multi:
        def ribu(k: str) -> str:
            v = _angka(d, k)
            return format_ribuan(round(v / 1000)) if v is not None else "-"
        ada_nl = format_spi and any(_angka(d, f"obyek{i}_nl_{k}") is not None for i in obyek for k, _, _ in komponen_d)
        baris, tabel = [], []
        for no, i in enumerate(obyek, 1):
            a = f"obyek{i}_"
            nama = _isi(d, a + "nama") or f"Obyek {no}"
            nama = nama[:1].upper() + nama[1:]
            letak = ", ".join(x for x in (_isi(d, a + "alamat"), _lokasi_singkat(d, a)) if x)
            judul = nama + (f" di {letak}" if letak else "")
            kk = [(k, label, luas) for k, label, luas in komponen_d if _angka(d, f"{a}np_{k}") is not None]
            if format_spi:
                baris.append(f"{no}.\t{judul}")
                for h, (k, label, luas) in enumerate(kk):
                    teks = f"{chr(97 + h)}. {label}" + (f" ({_isi(d, a + luas)} m²)" if luas and _isi(d, a + luas)
                                                        else "")
                    baris.append("\t".join(["", teks, ribu(f"{a}np_{k}")] + ([ribu(f"{a}nl_{k}")] if ada_nl else [])))
                baris.append("\t".join(["", f"Jumlah obyek {no}", ribu(a + "nilai_pasar")]
                                       + ([ribu(a + "nilai_likuidasi")] if ada_nl else [])))
            else:
                baris.append(f"{no}.\t{judul}")
                baris += ["\t".join(["", label, ribu(f"{a}np_{k}")]) for k, label, _ in kk]
                baris.append("\t".join(["", f"Jumlah obyek {no}", ribu(a + "nilai_pasar")]))
            if (np_ := _angka(d, a + "nilai_pasar")) is not None:
                nl_ = _angka(d, a + "nilai_likuidasi")
                tabel.append("\t".join([f"{no}.", nama + (f", {_lokasi_singkat(d, a)}" if _lokasi_singkat(d, a) else ""),
                                        format_rupiah(round(np_))]
                                       + ([format_rupiah(round(nl_))] if ada_nl and nl_ is not None else [])))
        # Komponen di luar obyek (mesin & peralatan, kendaraan, tanaman ditulis sebagai np_* total)
        no = len(obyek)
        for k, label, _ in komponen_d:
            if _angka(d, f"np_{k}") is None or any(_angka(d, f"obyek{i}_np_{k}") is not None for i in obyek):
                continue
            no += 1
            nl_ = [ribu(f"nl_{k}")] if ada_nl else []
            baris.append("\t".join([f"{no}.", label, ribu(f"np_{k}")] + nl_) if format_spi
                         else "\t".join([label, ribu(f"np_{k}")]))
            tabel.append("\t".join([f"{no}.", label, format_rupiah(round(_angka(d, f"np_{k}")))]
                                   + ([format_rupiah(round(_angka(d, f"nl_{k}")))]
                                      if ada_nl and _angka(d, f"nl_{k}") is not None else [])))
        set_("rincian_nilai", "\n".join(baris), "disusun per obyek dari obyek<i>_np_/nl_")
        set_("rincian_nilai_obyek", "\n".join(tabel), "nilai per obyek (obyek<i>_nilai_pasar)")

    # Rincian resume dari komponen
    if komp:
        def ribu(k: str) -> str:
            v = _angka(d, k)
            return format_ribuan(round(v / 1000)) if v is not None else "-"
        baris = []
        ada_nl = any(_angka(d, f"nl_{k}") is not None for k, _, _ in komp)   # tanpa likuidasi: tanpa kolom "-"
        for i, (k, label, luas) in enumerate(komp, 1):
            if format_spi:
                teks = label + (f" ({_isi(d, luas)} m²)" if luas and _isi(d, luas) else "")
                no = f"{i}." if len(komp) > 1 else "-"
                kolom = [no, teks, ribu(f"np_{k}")] + ([ribu(f"nl_{k}")] if ada_nl else [])
                baris.append("\t".join(kolom))
            else:
                baris.append("\t".join([label, ribu(f"np_{k}")]))
        set_("rincian_nilai", "\n".join(baris), "disusun dari np_/nl_ per komponen")

    # Jumlah sertifikat & bidang dari daftar
    if daftar := _baris(_isi(d, "daftar_sertifikat")):
        set_("jumlah_sertifikat", bilangan_kurung(len(daftar)), "jumlah baris daftar_sertifikat")
    elif _isi(d, "sertifikat"):
        set_("jumlah_sertifikat", bilangan_kurung(1), "satu sertifikat")
    set_("jumlah_bidang", _isi(d, "jumlah_sertifikat"), "sama dengan jumlah_sertifikat — isi bila berbeda")

    set_("tanggal_inspeksi", _isi(d, "tanggal_penilaian"), "sama dengan tanggal_penilaian — isi bila berbeda")
    # Laporan lelang: pemohon lelang (pemberi tugas) yang menguasai properti.
    # Template induk memakai tujuan_penugasan; template lelang lama cukup dari adanya debitur_nama.
    if ("tujuan_penugasan" in dibutuhkan and _isi(d, "tujuan_penugasan").lower() == "lelang") or (
            "tujuan_penugasan" not in dibutuhkan and "debitur_nama" in dibutuhkan):
        set_("pemilik_nama", _isi(d, "klien_nama"), "sama dengan klien_nama (pemohon lelang)")
    # Laporan kapal: pemilik kapal umumnya pemberi tugas
    # Template induk: hanya bila jenis_obyek = kapal; template kapal lama: dari adanya kapal_nama.
    if (_isi(d, "jenis_obyek").lower() == "kapal") if "jenis_obyek" in dibutuhkan else "kapal_nama" in dibutuhkan:
        set_("pemilik_nama", _isi(d, "klien_nama"), "sama dengan klien_nama — isi bila pemilik kapal berbeda")
    return hasil


# =============================================================================
# 2. Pemeriksaan isian
# =============================================================================

KONDISI_BANGUNAN = {"sangat baik", "baik", "cukup", "sedang", "buruk", "sangat buruk"}
_NO_SERTIFIKAT = re.compile(r"\b(SHM|SHGB|SHGU|SHP|SHMSRS|HGB|HGU|HM|HP)\s+No\.\s*(\d+)\b")
# Kunci yang nilainya khas per penugasan: sama persis dengan nilai contoh = belum diganti
KHAS_PENUGASAN = {
    "nomor_laporan", "tanggal_laporan", "nomor_proposal", "tanggal_proposal", "tanggal_penilaian",
    "tanggal_inspeksi", "form_order_nomor", "kurs_usd", "koordinat", "alamat", "rt_rw", "desa",
    "nilai_pasar", "nilai_likuidasi", "nilai_pasar_ribuan", "nilai_likuidasi_ribuan", "rincian_nilai",
    "luas_tanah", "luas_bangunan", "sertifikat", "daftar_sertifikat", "bukti_kepemilikan",
    "debitur_nama", "pemilik_nama", "klien_nama", "penilai_publik_nama", "reviewer_nama",
    "surveyor1_nama", "surveyor2_nama", "obyek_uraian",
    "kapal_nama", "kapal_nama_eks", "kapal_nomor_imo", "kapal_call_sign", "grosse_akta_nomor",
    "nilai_pasar_usd", "nilai_likuidasi_usd",
} | {f"{a}_{k}" for a in ("np", "nl") for k, _, _ in KOMPONEN}


def nilai_contoh(folder: Path) -> dict[str, set[str]]:
    """{kunci: nilai di semua 'Contoh lembar kerja *.xlsx'} — untuk mendeteksi contoh yang tertinggal."""
    hasil: dict[str, set[str]] = {}
    for f in sorted(folder.glob("Contoh lembar kerja*.xlsx")):
        try:
            wb = openpyxl.load_workbook(BytesIO(f.read_bytes()), read_only=True, data_only=True)
        except Exception:
            continue
        for ws in wb.worksheets:
            for baris in ws.iter_rows(min_row=2, max_col=2, values_only=True):
                if len(baris) == 2 and baris[0] and baris[1] not in (None, ""):
                    k = format_nilai(baris[0])
                    hasil.setdefault(k, set()).add(format_nilai(baris[1], k).strip())
    return hasil


def kunci_diikuti_titik(teks_template: str) -> set[str]:
    """Placeholder yang di template langsung diikuti satu titik: '{{bangunan1_kondisi}}.'
    (garis titik-titik tanda tangan '{{reviewer_nama}}.....' tidak dihitung)."""
    return set(re.findall(r"\{\{\s*([A-Za-z0-9_]+)\s*\}\}\.(?!\.)", teks_template))


def _rincian_total(rincian: str) -> tuple[float, float | None] | None:
    """Jumlah kolom nilai pasar (dan likuidasi) di rincian_nilai bertab; None bila tak terbaca."""
    np_, nl, ada_nl = 0.0, 0.0, False
    for b in _baris(rincian):
        angka = [parse_angka(x) for x in b.split("\t")[1:]]
        angka = [a for a in angka if a is not None]
        if not angka:
            return None
        if len(angka) >= 2:
            np_, nl, ada_nl = np_ + angka[-2], nl + angka[-1], True
        else:
            np_ += angka[-1]
    return np_, (nl if ada_nl else None)


def periksa_isian(
    data: dict[str, str],
    diisi_user: dict[str, str],
    teks_template: str = "",
    syarat_template: set[str] = frozenset(),
    contoh: dict[str, set[str]] | None = None,
) -> list[Hasil]:
    """
    data: data akhir (termasuk turunan otomatis); diisi_user: yang diketik di lembar kerja.
    teks_template: teks gabungan template (untuk deteksi titik ganda).
    syarat_template: syarat {{#jika}} di template (isian penentu yang relevan saja).
    """
    hasil: list[Hasil] = []
    contoh = contoh or {}
    syarat = {" ".join(s.split()) for s in syarat_template}

    # -- Sisa data contoh fiktif ------------------------------------------------
    sisa, mirip = [], []
    for k, v in diisi_user.items():
        v = str(v or "").strip()
        if not v:
            continue
        if re.search(r"\bcontoh\b", v, re.I):
            sisa.append(f"`{k}` = “{v[:60]}”")
        elif k in KHAS_PENUGASAN and v in contoh.get(k, ()):
            mirip.append(f"`{k}` = “{v[:60]}”")
    if sisa:
        hasil.append(Hasil("error", "Data contoh fiktif masih tertinggal (memuat kata 'Contoh') — "
                           "ganti dengan data penugasan", sisa))
    if mirip:
        hasil.append(Hasil("peringatan", "Sama persis dengan contoh lembar kerja — pastikan sudah "
                           "diganti dengan data penugasan", mirip))

    # -- Isian penentu struktur laporan ----------------------------------------
    saklar = []
    pdk = _isi(data, "pendekatan_penilaian").lower()
    if "pendekatan_penilaian ~ biaya" in syarat:
        if pdk and "biaya" not in pdk and "pasar" not in pdk:
            saklar.append(f"`pendekatan_penilaian` = “{pdk}” tidak memuat kata 'biaya' atau 'pasar' — "
                          "uraian pendekatan tidak akan sesuai")
        if pdk and "biaya" not in pdk and (_isi(data, "luas_bangunan") or _isi(data, "bangunan1_nama")):
            saklar.append("Ada data bangunan, tetapi `pendekatan_penilaian` tanpa kata 'biaya' — laporan "
                          "memakai uraian tanah saja (pendekatan pasar)")
    hub = _isi(data, "pemilik_hubungan").lower()
    if hub and "kuasa" not in hub and "milik" not in hub:
        saklar.append(f"`pemilik_hubungan` = “{hub}” — gunakan 'yang dikuasai oleh' atau 'milik'")
    tujuan = _isi(data, "tujuan_penugasan").lower()
    if tujuan and not any(t in tujuan for t in ("jaminan", "lelang", "keuangan", "sewa", "transaksi")):
        saklar.append(f"`tujuan_penugasan` = “{tujuan}” — gunakan 'jaminan', 'lelang', 'pelaporan keuangan', "
                      "'sewa', atau 'transaksi'; selain itu laporan memakai teks jaminan")
    jenis = _isi(data, "jenis_obyek").lower()
    if jenis and jenis not in ("properti", "mesin", "hotel", "kapal"):
        saklar.append(f"`jenis_obyek` = “{jenis}” — gunakan 'properti', 'mesin', 'hotel', atau 'kapal'; selain itu "
                      "laporan memakai teks properti")
    if jenis == "hotel":
        if "pendapatan" not in pdk:
            saklar.append("`jenis_obyek` = hotel tetapi `pendekatan_penilaian` tidak memuat pendekatan pendapatan — "
                          "hotel lazim dinilai dengan DCF (pendekatan pendapatan) dan pendekatan biaya")
        if _isi(data, "multi_obyek"):       # per obyek: pendekatan sendiri atau isian umum
            kurang = [str(i) for i in indeks_obyek(data)
                      if "pendapatan" in (_isi(data, f"obyek{i}_pendekatan_penilaian") or pdk).lower()
                      and not (_isi(data, f"obyek{i}_jumlah_kamar") or _isi(data, "jumlah_kamar"))]
            if kurang:
                saklar.append(f"`jenis_obyek` = hotel tetapi `obyek<i>_jumlah_kamar` kosong untuk obyek "
                              f"{', '.join(kurang)} — bagian data operasional hotel tidak lengkap")
        elif "pendapatan" in pdk and not _isi(data, "jumlah_kamar"):
            saklar.append("`jenis_obyek` = hotel tetapi `jumlah_kamar` kosong — bagian data operasional hotel "
                          "dan asumsi pendapatan kamar tidak lengkap")
    if jenis == "mesin":
        ada_tanah = [k for k in ("luas_tanah", "np_tanah", "np_bangunan", "bangunan1_nama") if _isi(data, k)]
        if ada_tanah:
            saklar.append("`jenis_obyek` = mesin (mesin & peralatan saja) tetapi ada data tanah/bangunan ("
                          + ", ".join(f"`{k}`" for k in ada_tanah) + ") — pakai 'properti' bila tanah/bangunan "
                          "ikut dinilai")
        if not any(_isi(data, k) for k in ("np_peralatan", "np_kendaraan", "rincian_peralatan", "rincian_kendaraan")):
            saklar.append("`jenis_obyek` = mesin tetapi belum ada `rincian_peralatan`/`np_peralatan` "
                          "(atau kendaraan)")
    if jenis in ("kapal", "mesin") and "pojk" in _isi(data, "standar_laporan").lower():
        saklar.append(f"`jenis_obyek` = {jenis} tidak bisa digabung dengan `standar_laporan` SPI + POJK — "
                      "format POJK hanya untuk properti; isi `standar_laporan` = SPI")
    if _isi(data, "multi_obyek"):
        if jenis in ("kapal", "mesin"):
            saklar.append("Laporan multi obyek (obyek1_, obyek2_, …) hanya untuk properti dan hotel — laporan "
                          "kapal/mesin saja memakai satu obyek")
        tanpa = [str(i) for i in indeks_obyek(data)
                 if not any(_isi(data, f"obyek{i}_np_{k}") for k, _, _ in KOMPONEN)]
        if tanpa:
            saklar.append(f"Obyek {', '.join(tanpa)} belum punya nilai (`obyek<i>_np_tanah`, `obyek<i>_np_bangunan`, "
                          "…) — nilai total dan tabel nilai per obyek tidak lengkap")
    if "keuangan" in tujuan and _isi(data, "nilai_likuidasi"):
        saklar.append("Tujuan pelaporan keuangan (nilai wajar) tetapi nilai likuidasi terisi — kosongkan "
                      "`diskon_likuidasi`/`nilai_likuidasi` bila tidak diminta")
    if "sewa" in tujuan:
        if _isi(data, "nilai_likuidasi"):
            saklar.append("Tujuan sewa (nilai sewa pasar) tetapi nilai likuidasi terisi — kosongkan "
                          "`diskon_likuidasi`/`nilai_likuidasi`")
        if not _isi(data, "periode_sewa"):
            saklar.append("Tujuan sewa tetapi `periode_sewa` kosong — isi 'per tahun' atau 'per bulan'")
        if "perbandingan" not in _isi(data, "metode_sewa").lower() and not _isi(data, "tingkat_pengembalian_sewa"):
            saklar.append("Nilai sewa dengan metode tingkat pengembalian tetapi `tingkat_pengembalian_sewa` kosong "
                          "(atau isi `metode_sewa` = 'perbandingan data sewa')")
    if "pendapatan" in pdk and not any(_isi(data, k) for k in ("tingkat_kapitalisasi", "tingkat_diskonto", "wacc")):
        saklar.append("Pendekatan pendapatan dipakai tetapi `tingkat_kapitalisasi` (atau `tingkat_diskonto` untuk "
                      "DCF) kosong")
    if _isi(data, "rincian_tanaman") and not _isi(data, "np_tanaman"):
        saklar.append("`rincian_tanaman` terisi tetapi `np_tanaman` kosong — nilai tanaman tidak masuk resume")
    if "pendapatan" in _isi(data, "metode_tanaman").lower() and not _isi(data, "tingkat_diskonto_tanaman"):
        saklar.append("Tanaman dinilai dengan pendekatan pendapatan tetapi `tingkat_diskonto_tanaman` kosong")
    if "luas_bangunan" in syarat and _isi(data, "bangunan1_nama") and not _isi(data, "luas_bangunan"):
        saklar.append("`bangunan1_nama` terisi tetapi `luas_bangunan` kosong — uji HBU memakai kondisi "
                      "tanah kosong (as is)")
    for k, v in sorted(data.items()):
        if re.fullmatch(r"(bangunan|sarana)\d+_kondisi", k) and _isi(data, k):
            if _isi(data, k).rstrip(".").lower() not in KONDISI_BANGUNAN:
                saklar.append(f"`{k}` = “{v}” — gunakan salah satu: Sangat baik, Baik, Cukup, Sedang, "
                              "Buruk, Sangat buruk")
    diskon = _isi(data, "diskon_likuidasi")
    if diskon and "%" not in diskon and (a := parse_angka(diskon)) is not None and a < 1:
        saklar.append(f"`diskon_likuidasi` = “{diskon}” — Excel mengubah persen menjadi pecahan; "
                      f"tulis “{format_ribuan(a * 100)}%” (format sel Teks)")
    if saklar:
        hasil.append(Hasil("peringatan", "Isian yang mengatur isi laporan perlu dicek", saklar))

    # -- Angka saling cocok -----------------------------------------------------
    angka = []
    for total in ("nilai_pasar", "nilai_likuidasi"):
        n, r = _angka(data, total), _angka(data, f"{total}_ribuan")
        if n is not None and r is not None and abs(r * 1000 - n) > 1000 and abs(r - n) > 1:
            angka.append(f"`{total}_ribuan` = {format_ribuan(r)} tidak sama dengan `{total}` ÷ 1.000 "
                         f"= {format_ribuan(round(n / 1000))}")
    if rincian := _isi(data, "rincian_nilai"):
        jumlah = _rincian_total(rincian)
        for i, total in enumerate(("nilai_pasar", "nilai_likuidasi")):
            n = _angka(data, total)
            j = jumlah[i] if jumlah else None
            if n is None or j is None:
                continue
            if abs(j * 1000 - n) > 1000 and abs(j - n) > 1:
                angka.append(f"Jumlah kolom {total.replace('_', ' ')} di `rincian_nilai` = {format_ribuan(j)}, "
                             f"tidak sama dengan `{total}` ({format_ribuan(n)})")
    for awal, total in (("np", "nilai_pasar"), ("nl", "nilai_likuidasi")):
        komp = [v for k, _, _ in KOMPONEN if (v := _angka(data, f"{awal}_{k}")) is not None]
        n = _angka(diisi_user, total)
        if komp and n is not None and abs(sum(komp) - n) > 1:
            angka.append(f"Jumlah `{awal}_*` = {format_ribuan(sum(komp))}, tidak sama dengan `{total}` "
                         f"({format_ribuan(n)})")
    # Nilai US$ dan Rupiah harus sepadan menurut kurs (selisih pembulatan ≤ 1% masih wajar)
    if kurs := _angka(data, "kurs_usd"):
        for total in ("nilai_pasar", "nilai_likuidasi"):
            usd, rp = _angka(data, f"{total}_usd"), _angka(data, total)
            if usd is not None and rp and abs(usd * kurs - rp) > 0.01 * rp:
                angka.append(f"`{total}_usd` × `kurs_usd` = Rp {format_ribuan(round(usd * kurs))}, tidak sepadan "
                             f"dengan `{total}` (Rp {format_ribuan(round(rp))}) — samakan, atau kosongkan nilai "
                             "Rupiah/komponen agar dihitung dari US$ × kurs")
    # Rekonsiliasi berbobot (hotel): nilai pasar ≈ Σ indikasi × bobot (selisih pembulatan ≤ 1% masih wajar);
    # laporan multi obyek: per obyek (obyek<i>_indikasi_*, bobot per obyek atau isian umum)
    for a in [""] + [f"obyek{i}_" for i in indeks_obyek(data)]:
        sub = {k[len(a):]: v for k, v in data.items() if k.startswith(a)} if a else data
        if a:
            sub = {k: data[k] for k in WARIS_OBYEK if _isi(data, k)} | {k: v for k, v in sub.items() if _isi(sub, k)}
            ada = [k for k, _, _ in KOMPONEN if _angka(sub, f"np_{k}") is not None]
            if ada and not _isi(sub, "nilai_pasar"):
                sub["nilai_pasar"] = str(sum(_angka(sub, f"np_{k}") for k in ada))
        rek = hitung_rekonsiliasi(sub)
        if "nilai_rekonsiliasi" in rek and (n := _angka(sub, "nilai_pasar")):
            r = float(rek["nilai_rekonsiliasi"].nilai)
            if abs(n - r) > 0.01 * r:
                angka.append(f"`{a}nilai_pasar` ({format_ribuan(round(n))}) jauh dari hasil rekonsiliasi "
                             f"Σ indikasi × bobot ({format_ribuan(round(r))})")
    if angka:
        hasil.append(Hasil("error", "Angka di lembar kerja tidak saling cocok", angka))

    # -- Penulisan --------------------------------------------------------------
    tulis = []
    for k in sorted(kunci_diikuti_titik(teks_template)):
        if _isi(diisi_user, k).endswith("."):
            tulis.append(f"`{k}` diakhiri titik, padahal template sudah menambahkan titik — hasilnya '..'")
    for k, v in sorted(diisi_user.items()):
        pendek = [f"{jenis} No. {no}" for jenis, no in _NO_SERTIFIKAT.findall(str(v or "")) if len(no) < 5]
        if pendek:
            tulis.append(f"`{k}`: {', '.join(pendek[:3])}{' …' if len(pendek) > 3 else ''} — nomor sertifikat "
                         "biasanya 5 digit (mis. No. 00003); angka nol di depan mungkin terhapus oleh Excel")
    if tulis:
        hasil.append(Hasil("peringatan", "Penulisan perlu dicek", tulis))
    return hasil


# =============================================================================
# 3. Bagian laporan yang muncul / tidak muncul
# =============================================================================

BAGIAN = [
    ("Nilai likuidasi (definisi, prosedur, kesimpulan, kolom resume)", "nilai_likuidasi"),
    ("Pendekatan biaya (BPB, penyusutan, formula)", "pendekatan_penilaian ~ biaya"),
    ("Pendekatan pasar", "pendekatan_penilaian ~ pasar"),
    ("Uraian tanah (bab E)", "luas_tanah"),
    ("Uraian bangunan", "bangunan1_nama"),
    ("Sarana pelengkap", "sarana1_nama"),
    ("Mesin dan peralatan", "rincian_peralatan"),
    ("Asumsi khusus", "asumsi_khusus"),
    ("Rujukan form order", "form_order_nomor"),
    ("Eks debitur (sampul & surat)", "debitur_nama"),
    ("Keterangan asal-usul agunan (teks bebas)", "keterangan_lelang"),
    ("Kalimat baku asal-usul agunan", "kreditur_asal"),
    ("Catatan legalitas", "catatan_legalitas"),
    ("Perhitungan sesuai tata kota", "perhitungan_tata_kota"),
    ("Keterbatasan inspeksi (teks sendiri)", "keterbatasan_inspeksi"),
    ("Nilai dalam US$ dengan padanan Rupiah", "nilai_pasar_usd"),
    ("Sertifikat statutory dan klasifikasi kapal", "daftar_sertifikat_kapal"),
]


def ringkas_bagian(data: dict[str, str], syarat_template: set[str]) -> tuple[list[str], list[str]]:
    """(muncul, tidak muncul) untuk bagian penting yang syaratnya dipakai template."""
    norm = {" ".join(s.split()) for s in syarat_template}
    muncul, tidak = [], []
    for label, syarat in BAGIAN:
        if syarat in norm:
            (muncul if evaluasi(syarat, data) else tidak).append(label)
    return muncul, tidak
