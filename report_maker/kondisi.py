"""
Bagian bersyarat di template Word.

Blok (penanda berdiri sendiri di paragrafnya; boleh mengapit tabel):

    {{#jika luas_bangunan}}
    Paragraf tentang bangunan …
    {{#lain}}
    Objek berupa tanah kosong.
    {{/jika}}

Sebaris (dalam satu paragraf):

    … sertifikat {{#jika jenis_hak = SHM}}hak milik{{#lain}}hak guna bangunan{{/jika}} …

Bentuk syarat:
    kunci              terisi (bukan kosong, "-", "tidak", atau angka nol)
    kunci = a; b       sama dengan salah satu (huruf besar/kecil diabaikan)
    kunci != a; b      tidak sama dengan semuanya
    kunci ~ a; b       memuat salah satu kata/frasa (mis. pendekatan_penilaian ~ pasar)
    syarat & syarat    semua harus terpenuhi
    {{#jika_tidak …}}  kebalikannya

Kunci yang tidak ada di data dianggap kosong.
"""
import copy
import re
from dataclasses import dataclass, field

from lxml import etree

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W_T = f"{{{_W_NS}}}t"
_W_P = f"{{{_W_NS}}}p"
_W_PPR = f"{{{_W_NS}}}pPr"
_W_SECTPR = f"{{{_W_NS}}}sectPr"
_W_TC = f"{{{_W_NS}}}tc"
_R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

_BUKA = r"\{\{\s*#(jika_tidak|jika)\s+([^{}]+?)\s*\}\}"
_LAIN = r"\{\{\s*#lain\s*\}\}"
_TUTUP = r"\{\{\s*/jika\s*\}\}"

POLA_BUKA = re.compile(_BUKA)
POLA_LAIN = re.compile(_LAIN)
POLA_TUTUP = re.compile(_TUTUP)
# Penanda apa pun — dipakai untuk mengenali "bukan placeholder data"
POLA_PENANDA = re.compile(f"{_BUKA}|{_LAIN}|{_TUTUP}")
POLA_SEBARIS = re.compile(
    rf"{_BUKA}((?:(?!\{{\{{\s*[#/]).)*?)(?:{_LAIN}((?:(?!\{{\{{\s*[#/]).)*?))?{_TUTUP}",
    re.S,
)

_NILAI_KOSONG = {"", "-", "–", "tidak", "tidak ada", "no", "false", "n/a", "na"}


def adalah_penanda(nama: str) -> bool:
    """Isi {{…}} yang merupakan penanda kondisi, bukan placeholder data."""
    return nama.strip().startswith(("#", "/"))


# =============================================================================
# Evaluasi syarat
# =============================================================================

def _cari(data: dict, kunci: str) -> str:
    if kunci in data:
        return str(data[kunci] or "")
    rendah = kunci.casefold()
    for k, v in data.items():
        if k.casefold() == rendah:
            return str(v or "")
    return ""


def _normal(teks: str) -> str:
    return re.sub(r"\s+", " ", str(teks)).strip().casefold()


def terisi(nilai: str) -> bool:
    """'' / '-' / 'tidak' / angka nol → False."""
    n = _normal(nilai)
    if n in _NILAI_KOSONG:
        return False
    angka = re.sub(r"^(rp\.?|usd|\$)\s*", "", n)
    angka = re.sub(r"\s*(m2|m²|%)$", "", angka)
    if re.fullmatch(r"[\d.,]+", angka):
        try:
            return float(angka.replace(".", "").replace(",", ".")) != 0
        except ValueError:
            return True
    return True


def kunci_syarat(syarat: str) -> list[str]:
    """Nama data yang dipakai syarat: 'a = x & b' → ['a', 'b']."""
    hasil = []
    for bagian in syarat.split("&"):
        k = re.split(r"!=|=|~", bagian, maxsplit=1)[0].strip()
        if k and k not in hasil:
            hasil.append(k)
    return hasil


def evaluasi(syarat: str, data: dict) -> bool:
    syarat = syarat.strip()
    if syarat in ("", "*"):
        return True
    for bagian in syarat.split("&"):
        bagian = bagian.strip()
        m = re.match(r"^(.+?)\s*(!=|=|~)\s*(.*)$", bagian)
        if not m:
            if not terisi(_cari(data, bagian)):
                return False
            continue
        kunci, op, pilihan = m.groups()
        nilai = _normal(_cari(data, kunci.strip()))
        opsi = {_normal(x) for x in pilihan.split(";") if x.strip()}
        if op == "~":
            if not any(o in nilai for o in opsi):
                return False
        elif (op == "=") != (nilai in opsi):
            return False
    return True


# =============================================================================
# Teks biasa (dipakai pustaka frasa)
# =============================================================================

def terapkan_sebaris(teks: str, data: dict) -> str:
    """Selesaikan {{#jika …}}…{{#lain}}…{{/jika}} di dalam satu teks."""
    def ganti(m: re.Match) -> str:
        jenis, syarat, ya, tidak = m.groups()
        hasil = evaluasi(syarat, data)
        if jenis == "jika_tidak":
            hasil = not hasil
        return ya if hasil else (tidak or "")

    for _ in range(50):
        baru = POLA_SEBARIS.sub(ganti, teks)
        if baru == teks:
            break
        teks = baru
    return teks


# =============================================================================
# Dokumen Word
# =============================================================================

@dataclass
class Kondisi:
    syarat: str
    jenis: str            # "blok" / "sebaris"
    negasi: bool
    hasil: bool | None = None   # None = belum dievaluasi

    @property
    def label(self) -> str:
        return ("BUKAN " if self.negasi else "") + self.syarat


@dataclass
class LaporanKondisi:
    kondisi: list[Kondisi] = field(default_factory=list)
    galat: list[str] = field(default_factory=list)


def _teks_p(p) -> str:
    return "".join(t.text or "" for t in p.iter(_W_T))


def _sect_sama(a, b) -> bool:
    """Dua sectPr sama tata letaknya (id relasi header/footer dan rsid diabaikan)."""
    def kunci(s):
        e = copy.deepcopy(s)
        for x in e.iter():
            for nama in list(x.attrib):
                if "rsid" in nama or nama.startswith(_R_NS):
                    del x.attrib[nama]
        return etree.tostring(e)
    return kunci(a) == kunci(b)


def _sect_berikut(p):
    el = p.getnext()
    while el is not None:
        if el.tag == _W_SECTPR:
            return el
        if el.tag == _W_P and (s := el.find(f"{_W_PPR}/{_W_SECTPR}")) is not None:
            return s
        el = el.getnext()
    return None


def _hapus(el) -> None:
    """
    Buang elemen. Paragraf berisi pemisah section hanya dikosongkan — kecuali tata letak section-nya
    sama persis dengan section berikutnya: pemisah itu dibuang sehingga isinya menyatu ke section
    berikutnya (dipakai template induk, mis. section yang hanya ada pada salah satu model laporan).
    """
    if el.tag == _W_P and (sect := el.find(f"{_W_PPR}/{_W_SECTPR}")) is not None:
        berikut = _sect_berikut(el)
        if berikut is not None and _sect_sama(sect, berikut) and el.getparent() is not None:
            el.getparent().remove(el)
            return
        for anak in list(el):
            if anak.tag != _W_PPR:
                el.remove(anak)
        return
    induk = el.getparent()
    if induk is not None:
        induk.remove(el)


def _rapikan_sel(induk) -> None:
    """Sel tabel wajib punya paragraf: tambahkan yang kosong bila habis."""
    if induk is not None and induk.tag == _W_TC and induk.find(_W_P) is None:
        induk.append(induk.makeelement(_W_P, {}))


def _antara(awal, akhir) -> list:
    hasil, el = [], awal.getnext()
    while el is not None and el is not akhir:
        hasil.append(el)
        el = el.getnext()
    return hasil


def _bisa(syarat: str, hanya: set[str] | None, data: dict | None = None) -> bool:
    """
    Evaluasi sebagian: syarat yang semua kuncinya ada di `hanya` — atau syarat "a & b" yang salah satu
    bagiannya (dengan kunci di `hanya`) sudah pasti salah, sehingga hasilnya pasti salah.
    """
    if hanya is None or set(kunci_syarat(syarat)) <= hanya:
        return True
    return data is not None and any(
        set(kunci_syarat(b)) <= hanya and not evaluasi(b, data) for b in syarat.split("&"))


def _proses_blok(root, data: dict | None, lap: LaporanKondisi, hanya: set[str] | None = None) -> None:
    tumpuk: list[dict] = []
    for p in list(root.iter(_W_P)):
        teks = _teks_p(p).strip()
        if not teks or "{{" not in teks:
            continue
        if m := POLA_BUKA.fullmatch(teks):
            tumpuk.append({"p": p, "jenis": m.group(1), "syarat": m.group(2), "lain": None})
        elif POLA_LAIN.fullmatch(teks):
            if not tumpuk:
                lap.galat.append("{{#lain}} tanpa {{#jika …}} sebelumnya.")
            elif tumpuk[-1]["lain"] is not None:
                lap.galat.append(f"{{{{#lain}}}} ganda pada {{{{#jika {tumpuk[-1]['syarat']}}}}}.")
            else:
                tumpuk[-1]["lain"] = p
        elif POLA_TUTUP.fullmatch(teks):
            if not tumpuk:
                lap.galat.append("{{/jika}} tanpa {{#jika …}} pembuka.")
                continue
            b = tumpuk.pop()
            k = Kondisi(b["syarat"], "blok", b["jenis"] == "jika_tidak")
            lap.kondisi.append(k)
            induk = b["p"].getparent()
            if p.getparent() is not induk or (b["lain"] is not None and b["lain"].getparent() is not induk):
                lap.galat.append(
                    f"{{{{#jika {b['syarat']}}}}} dan {{{{/jika}}}} harus berada di tingkat yang sama "
                    "(sama-sama di badan dokumen, atau di sel tabel yang sama)."
                )
                continue
            if data is None or not _bisa(b["syarat"], hanya, data):
                continue
            k.hasil = evaluasi(b["syarat"], data) != k.negasi
            if b["lain"] is not None:
                ya, tidak = _antara(b["p"], b["lain"]), _antara(b["lain"], p)
            else:
                ya, tidak = _antara(b["p"], p), []
            for el in (tidak if k.hasil else ya):
                _hapus(el)
            for penanda in (b["p"], b["lain"], p):
                if penanda is not None:
                    _hapus(penanda)
            _rapikan_sel(induk)
    for b in tumpuk:
        lap.galat.append(f"{{{{#jika {b['syarat']}}}}} tidak ditutup dengan {{{{/jika}}}}.")


def _rentang_dibuang(m: re.Match, hasil: bool) -> list[tuple[int, int]]:
    """
    Rentang karakter yang dibuang dari {{#jika}}ya{{#lain}}tidak{{/jika}}: hanya penanda dan
    cabang yang tidak dipakai — teks cabang terpakai tetap di run aslinya (miring/tebal utuh).
    """
    ada_lain = m.start(4) != -1
    if hasil:
        return [(m.start(0), m.start(3)), (m.end(3), m.end(0))]
    if ada_lain:
        return [(m.start(0), m.start(4)), (m.end(4), m.end(0))]
    return [(m.start(0), m.end(0))]


def _hapus_rentang(t_elems: list, rentang: list[tuple[int, int]]) -> None:
    """Hapus rentang karakter dari teks gabungan <w:t>, tanpa memindahkan teks antar-run."""
    for awal, akhir in sorted(rentang, reverse=True):
        posisi = 0
        for t in t_elems:
            isi = t.text or ""
            ujung = posisi + len(isi)
            a, b = max(awal, posisi), min(akhir, ujung)
            if a < b:
                t.text = isi[: a - posisi] + isi[b - posisi:]
                if t.text != t.text.strip():
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            posisi = ujung


def _proses_sebaris(paragraf, data: dict | None, lap: LaporanKondisi, ganti,
                    hanya: set[str] | None = None) -> None:
    for para in paragraf:
        teks = "".join(t.text or "" for t in para._element.iter(_W_T))
        if "{{" not in teks:
            continue
        samar = teks       # evaluasi sebagian: syarat yang tak dievaluasi disamarkan (panjang sama)
        for _ in range(500):
            m = POLA_SEBARIS.search(samar)
            if not m:
                break
            jenis, syarat, ya, tidak = m.groups()
            if data is not None and not _bisa(syarat, hanya, data):
                # biarkan apa adanya; disamarkan agar syarat pembungkusnya tetap bisa diselesaikan
                samar = samar[: m.start()] + "\x01" * (m.end() - m.start()) + samar[m.end():]
                continue
            k = Kondisi(syarat, "sebaris", jenis == "jika_tidak")
            lap.kondisi.append(k)
            if data is None:
                teks = samar = teks[: m.start()] + teks[m.end():]
                continue
            k.hasil = evaluasi(syarat, data) != k.negasi
            rentang = _rentang_dibuang(m, k.hasil)
            _hapus_rentang(list(para._element.iter(_W_T)), rentang)
            teks = "".join(t.text or "" for t in para._element.iter(_W_T))
            for awal, akhir in sorted(rentang, reverse=True):
                samar = samar[:awal] + samar[akhir:]
        # Penanda yang tersisa di paragraf berisi teks lain = tidak berpasangan
        sisa = POLA_PENANDA.findall(teks)
        if sisa and hanya is None and not POLA_PENANDA.fullmatch(teks.strip()):
            lap.galat.append(
                f"Penanda bersyarat tidak lengkap di paragraf: “{teks.strip()[:80]}”. "
                "Penanda blok harus berdiri sendiri di paragrafnya; penanda sebaris harus "
                "dibuka dan ditutup di paragraf yang sama."
            )


# =============================================================================
# Blok berulang: {{#ulang bangunan}} … {{bangunan_nama}} … {{/ulang}}
# =============================================================================

POLA_ULANG = re.compile(r"\{\{\s*#ulang\s+([A-Za-z][A-Za-z0-9_]*)\s*\}\}")
POLA_ULANG_TUTUP = re.compile(r"\{\{\s*/ulang\s*\}\}")
MAKS_ULANG = 50


def jumlah_ulang(awalan: str, data: dict) -> int:
    """
    Banyaknya salinan blok {{#ulang awalan}}: jumlah_<awalan> bila diisi angka, selain itu indeks terbesar
    yang datanya terisi (bangunan3_nama → 3). Indeks yang kosong di tengah tetap disalin; isinya diatur
    {{#jika …}} di dalam blok.
    """
    j = str(data.get(f"jumlah_{awalan}", "") or "").strip()
    if j.isdigit():
        return min(int(j), MAKS_ULANG)
    pola = re.compile(rf"{re.escape(awalan)}(\d+)_")
    n = 0
    for k, v in data.items():
        if (m := pola.match(str(k))) and terisi(v):
            n = max(n, int(m.group(1)))
    return min(n, MAKS_ULANG)


def _pasangan_ulang(root) -> tuple[list[tuple], list[str]]:
    """
    Pasangan blok ulang terluar [(paragraf buka, paragraf tutup, awalan)] di satu bagian dokumen.
    Blok di dalam blok lain (bersarang) dilewati: diperluas setelah blok luarnya disalin.
    """
    pasangan, galat, tumpuk = [], [], []
    for p in root.iter(_W_P):
        teks = _teks_p(p).strip()
        if "{{" not in teks:
            continue
        if m := POLA_ULANG.fullmatch(teks):
            tumpuk.append((p, m.group(1)))
        elif POLA_ULANG_TUTUP.fullmatch(teks):
            if not tumpuk:
                galat.append("{{/ulang}} tanpa {{#ulang …}} pembuka.")
                continue
            awal, awalan = tumpuk.pop()
            if awal.getparent() is not p.getparent():
                galat.append(f"{{{{#ulang {awalan}}}}} dan {{{{/ulang}}}} harus berada di tingkat yang sama.")
            elif not tumpuk:
                pasangan.append((awal, p, awalan))
    for _, awalan in tumpuk:
        galat.append(f"{{{{#ulang {awalan}}}}} tanpa {{{{/ulang}}}} penutup.")
    return pasangan, galat


def awalan_ulang(doc) -> set[str]:
    """Awalan blok ulang terluar (blok bersarang ikut awalan luarnya, mis. obyek_bangunan → tidak didaftar)."""
    from .docx_engine import bagian_dokumen
    return {a for root in bagian_dokumen(doc) for _, _, a in _pasangan_ulang(root)[0]}


def nama_ulang(doc) -> set[str]:
    """Nama semua blok ulang, termasuk yang bersarang (obyek_bangunan → bangunan): {'obyek', 'bangunan'}."""
    from .docx_engine import iter_all_paragraphs
    return {m.group(1).split("_")[-1] for p in iter_all_paragraphs(doc)
            if (m := POLA_ULANG.fullmatch(_teks_p(p._element).strip()))}


def perluas_indeks(placeholder: set[str], data: dict, nama: set[str]) -> set[str]:
    """
    Placeholder blok ulang dipindai sebagai salinan pertama (bangunan1_luas, obyek1_bangunan1_nama). Tambahkan
    salinan lain sesuai data: bangunan2_luas, …, obyek2_bangunan1_nama, obyek2_bangunan2_nama, …
    """
    pola = re.compile(r"(?<![A-Za-z])(" + "|".join(sorted(map(re.escape, nama))) + r")1_") if nama else None
    hasil, antre = set(placeholder), list(placeholder)
    while antre and pola:
        ph = antre.pop()
        for m in pola.finditer(ph):
            awalan = ph[:m.start()] + m.group(1)
            for i in range(2, jumlah_ulang(awalan, data) + 1):
                baru = ph[:m.start()] + f"{m.group(1)}{i}_" + ph[m.end():]
                if baru not in hasil:
                    hasil.add(baru)
                    antre.append(baru)
    return hasil


def _ganti_awalan(el, awalan: str, i: int) -> None:
    pola = re.compile(rf"(?<![A-Za-z0-9_]){re.escape(awalan)}_")
    for t in el.iter(_W_T):
        if t.text and awalan + "_" in t.text:
            t.text = pola.sub(f"{awalan}{i}_", t.text.replace("{{" + awalan + "_no}}", str(i)))


_W_NUMID = f"{{{_W_NS}}}numId"
_W_VAL = f"{{{_W_NS}}}val"
# Blok yang tiap salinannya berdiri sendiri (bab/uraian per obyek): daftar bernomor di salinan ke-2 dst.
# dimulai lagi dari 1. Blok lain (mis. bangunan) bisa merupakan butir dari satu daftar yang berlanjut.
ULANG_NOMOR_BARU = {"obyek"}


def _nomor_baru(doc, salinan: list, cache: dict) -> None:
    """Ganti numId di salinan dengan w:num baru (abstractNum sama, startOverride 1) — penomoran mulai lagi."""
    try:
        numbering = doc.part.numbering_part.element
    except (AttributeError, NotImplementedError, KeyError):
        return
    nums = {n.get(f"{{{_W_NS}}}numId"): n for n in numbering.findall(f"{{{_W_NS}}}num")}
    for el in salinan:
        for nid in el.iter(_W_NUMID):
            lama = nid.get(_W_VAL)
            if lama in ("0", None) or lama not in nums:
                continue
            if lama not in cache:
                ada = [int(x) for x in nums] + [int(x) for x in cache.values()]
                baru = str(max(ada) + 1)
                num = copy.deepcopy(nums[lama])
                num.set(f"{{{_W_NS}}}numId", baru)
                for o in num.findall(f"{{{_W_NS}}}lvlOverride"):
                    num.remove(o)
                for lvl in range(9):
                    o = etree.SubElement(num, f"{{{_W_NS}}}lvlOverride")
                    o.set(f"{{{_W_NS}}}ilvl", str(lvl))
                    so = etree.SubElement(o, f"{{{_W_NS}}}startOverride")
                    so.set(_W_VAL, "1")
                numbering.append(num)
                cache[lama] = baru
            nid.set(_W_VAL, cache[lama])


def perluas_ulang(doc, data: dict | None, hanya: set[str] | None = None) -> list[str]:
    """
    Salin setiap blok {{#ulang awalan}} … {{/ulang}} (penanda berdiri sendiri di paragrafnya, di tingkat yang
    sama). Di salinan ke-i, kunci 'awalan_x' menjadi 'awalan<i>_x' dan {{awalan_no}} menjadi i.
    Blok bersarang: {{#ulang obyek}} … {{#ulang obyek_bangunan}} … {{/ulang}} … {{/ulang}} — blok luar
    disalin dulu sehingga blok dalam menjadi obyek1_bangunan, obyek2_bangunan, … (kunci obyek1_bangunan2_nama).
    data=None: satu salinan (untuk memindai placeholder: bangunan_nama → bangunan1_nama).
    hanya (evaluasi sebagian): hanya blok yang jumlah_<awalan>-nya ada di himpunan ini.
    Kembalikan daftar galat.
    """
    from .docx_engine import bagian_dokumen
    galat: list[str] = []
    for root in bagian_dokumen(doc):
        lewati: set = set()        # blok yang dibiarkan (evaluasi sebagian)
        for _ in range(MAKS_ULANG * 4):
            pasangan, g = _pasangan_ulang(root)
            if g:
                galat += g
                break
            pasangan = [x for x in pasangan if x[0] not in lewati]
            if not pasangan:
                break
            for awal, tutup, awalan in pasangan:
                if data is not None and hanya is not None and f"jumlah_{awalan}" not in hanya:
                    lewati.add(awal)
                    continue
                n = 1 if data is None else jumlah_ulang(awalan, data)
                isi = _antara(awal, tutup)
                for i in range(1, n + 1):
                    salinan = []
                    for el in isi:
                        salin = copy.deepcopy(el)
                        _ganti_awalan(salin, awalan, i)
                        tutup.addprevious(salin)
                        salinan.append(salin)
                    if i >= 2 and data is not None and awalan in ULANG_NOMOR_BARU:
                        _nomor_baru(doc, salinan, {})
                induk = tutup.getparent()
                for el in [awal, *isi, tutup]:
                    induk.remove(el)
                _rapikan_sel(induk)
    return galat


def terapkan_kondisi(doc, data: dict | None, hanya: set[str] | None = None) -> LaporanKondisi:
    """
    Selesaikan semua bagian bersyarat di dokumen (badan, header, footer).
    data=None: hanya pindai (daftar kondisi + galat), dokumen tidak diubah.
    hanya: selesaikan sebagian — hanya syarat yang semua kuncinya ada di himpunan ini
    (mis. kunci profil laporan); syarat lain dibiarkan apa adanya.
    """
    from .docx_engine import _replace_in_para_xml, iter_all_paragraphs, bagian_dokumen

    lap = LaporanKondisi()
    lap.galat += perluas_ulang(doc, data, hanya)
    for root in bagian_dokumen(doc):
        _proses_blok(root, data, lap, hanya)
    if data is not None:
        _proses_sebaris(iter_all_paragraphs(doc), data, lap, _replace_in_para_xml, hanya)
    else:
        _proses_sebaris(iter_all_paragraphs(doc), None, lap, None)
    return lap
