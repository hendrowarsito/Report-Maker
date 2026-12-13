"""Pengisian placeholder dan Find & Replace di dokumen Word (.docx)."""
import copy
import re
import zipfile
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.text.paragraph import Paragraph

from .kondisi import LaporanKondisi, adalah_penanda, awalan_ulang, nama_ulang, perluas_ulang, terapkan_kondisi


# =============================================================================
# Paragraph-level placeholder replacement — berbasis XML langsung
# =============================================================================
#
# MENGAPA XML, BUKAN para.runs?
# para.runs hanya mengembalikan <w:r> anak-langsung dari <w:p>.
# Placeholder bisa berada di dalam elemen pembungkus yang TIDAK terlihat oleh
# para.runs, antara lain:
#   • <w:hyperlink>   — teks yang merupakan hyperlink
#   • <w:ins>         — teks hasil tracked-change (insertion)
#   • <w:sdt>         — content control (structured document tag)
# Dengan para._element.iter(W_T) kita mendapatkan SEMUA <w:t> di seluruh
# sub-pohon XML, sehingga tidak ada placeholder yang terlewat.
# Karena kita hanya mengubah .text pada elemen <w:t> (bukan <w:rPr>),
# semua formatting (bold/italic/warna/font) tetap terjaga otomatis.
#
_W_NS  = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W_T   = f"{{{_W_NS}}}t"
_W_P   = f"{{{_W_NS}}}p"
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _set_t_text(t_elem, text: str):
    """Tulis teks ke elemen <w:t>, pasang xml:space="preserve" jika ada spasi di tepi."""
    t_elem.text = text
    if text and (text[0] == " " or text[-1] == " "):
        t_elem.set(_XML_SPACE, "preserve")


def _replace_in_para_xml(para, placeholder: str, value: str) -> int:
    """
    Ganti semua kemunculan placeholder di paragraf secara langsung via XML.
    Menangani: run normal, hyperlink, tracked-change, content-control,
               dan placeholder yang terpecah di beberapa elemen <w:t>.
    Kembalikan jumlah penggantian yang dilakukan.
    """
    t_elems = list(para._element.iter(_W_T))
    if not t_elems:
        return 0

    count = 0

    # Babak 1: ganti dalam satu elemen <w:t> (kasus paling umum)
    for t in t_elems:
        txt = t.text or ""
        if placeholder in txt:
            count += txt.count(placeholder)
            _set_t_text(t, txt.replace(placeholder, value))

    # Babak 2: ganti placeholder yang terpecah di beberapa <w:t>
    # Loop sampai tidak ada lagi kemunculan (menangani beberapa kejadian sekaligus)
    for _ in range(len(t_elems)):           # batas atas iterasi yang aman
        texts    = [t.text or "" for t in t_elems]
        full     = "".join(texts)
        if placeholder not in full:
            break

        ph_start = full.index(placeholder)
        ph_end   = ph_start + len(placeholder)

        # Bangun posisi kumulatif setiap elemen
        cum, cum_pos = 0, []
        for txt in texts:
            cum_pos.append(cum)
            cum += len(txt)

        s_idx = e_idx = None
        for i, (cp, txt) in enumerate(zip(cum_pos, texts)):
            cp_end = cp + len(txt)
            if cp <= ph_start < cp_end:
                s_idx = i
            if cp < ph_end <= cp_end:
                e_idx = i

        # Tangani placeholder yang tepat berakhir di batas elemen
        if e_idx is None:
            for i, cp in enumerate(cum_pos):
                if cp + len(texts[i]) == ph_end:
                    e_idx = i
                    break

        if s_idx is None or e_idx is None or s_idx == e_idx:
            break   # tidak dapat diselesaikan, hentikan agar tidak infinite loop

        before = texts[s_idx][: ph_start - cum_pos[s_idx]]
        after  = texts[e_idx][ph_end   - cum_pos[e_idx] :]

        _set_t_text(t_elems[s_idx], before + value)
        _set_t_text(t_elems[e_idx], after)
        for i in range(s_idx + 1, e_idx):
            t_elems[i].text = ""

        count += 1

    return count


def replace_placeholders_in_paragraph(para, data: dict):
    """
    Satu lintasan: cari placeholder yang benar-benar ada di paragraf, lalu ganti
    hanya yang punya nilai — tidak mengulang seluruh key data untuk tiap paragraf.
    """
    teks = "".join(t.text or "" for t in para._element.iter(_W_T))
    if "{{" not in teks:
        return para
    for nama in set(_POLA_PLACEHOLDER.findall(teks)):
        if nama in data:
            _replace_in_para_xml(para, f"{{{{{nama}}}}}", str(data[nama]))
    return para


# =============================================================================
# Document-level replacement (body + tabel tersarang + header + footer)
# =============================================================================

def _nomor_rid(rid: str) -> int:
    return int(re.sub(r"\D", "", rid) or 0)


def bagian_dokumen(doc: Document):
    """Elemen akar badan dokumen lalu setiap header/footer yang ada di file."""
    yield doc.element.body
    rels = sorted(doc.part.rels.values(), key=lambda r: _nomor_rid(r.rId))
    for rel in rels:
        if rel.reltype in (RT.HEADER, RT.FOOTER) and not rel.is_external:
            yield rel.target_part.element


def iter_all_paragraphs(doc: Document):
    """
    Semua paragraf dokumen: body (termasuk tabel tersarang dan kotak teks),
    lalu setiap header/footer yang BENAR-BENAR ada di file.

    Header/footer dibaca langsung dari bagiannya, bukan lewat section.header:
    python-docx membuat header/footer kosong baru untuk section yang "Link to
    Previous", sehingga kop/footer halaman itu hilang di hasil.
    """
    for p in doc.element.body.iter(_W_P):
        yield Paragraph(p, doc._body)

    rels = sorted(doc.part.rels.values(), key=lambda r: _nomor_rid(r.rId))
    for rel in rels:
        if rel.reltype in (RT.HEADER, RT.FOOTER) and not rel.is_external:
            bagian = rel.target_part
            induk = SimpleNamespace(part=bagian)
            for p in bagian.element.iter(_W_P):
                yield Paragraph(p, induk)


def replace_placeholders(doc: Document, data: dict) -> Document:
    for para in iter_all_paragraphs(doc):
        replace_placeholders_in_paragraph(para, data)
    return doc


_POLA_PLACEHOLDER = re.compile(r"\{\{([^{}]+)\}\}")


def collect_placeholders(doc: Document, penanda: bool = False) -> set[str]:
    """
    Nama semua placeholder {{...}} di dokumen, termasuk header/footer.
    Penanda bersyarat ({{#jika …}}, {{#lain}}, {{/jika}}) bukan placeholder data
    dan hanya ikut bila penanda=True.
    """
    nama: set[str] = set()
    for para in iter_all_paragraphs(doc):
        teks = "".join(t.text or "" for t in para._element.iter(_W_T))
        nama.update(n for n in _POLA_PLACEHOLDER.findall(teks) if penanda or not adalah_penanda(n))
    return nama


# =============================================================================
# Find & Replace langsung (tanpa placeholder, tanpa API)
# =============================================================================

def apply_find_replace(doc: Document, pairs: list[tuple[str, str]]) -> int:
    """
    Ganti kata secara langsung di seluruh dokumen (body, tabel, header, footer).
    Menggunakan _replace_in_para_xml yang sama dengan placeholder replacement
    sehingga hyperlink, tracked-change, dan split antar <w:t> ikut tertangani.
    Kembalikan jumlah total penggantian yang dilakukan.
    """
    total = 0
    substitutions = [(f, r) for f, r in pairs if f.strip()]

    for para in iter_all_paragraphs(doc):
        for find, replace in substitutions:
            total += _replace_in_para_xml(para, find, replace)

    return total


# =============================================================================
# File processing helpers
# =============================================================================

# =============================================================================
# Nilai beberapa baris (Alt+Enter di sel Excel)
# =============================================================================

_W_BR = f"{{{_W_NS}}}br"
_W_TAB = f"{{{_W_NS}}}tab"
_W_R = f"{{{_W_NS}}}r"
_W_TYPE = f"{{{_W_NS}}}type"


def _baris(nilai) -> list[str]:
    """Baris tak kosong; tab di awal baris dipertahankan (kolom resume: "<Tab>a. Tanah<Tab>…")."""
    return [b.rstrip().lstrip(" ") for b in str(nilai).replace("\r", "").split("\n") if b.strip()]


def perbanyak_paragraf(doc: Document, data: dict) -> int:
    """
    Paragraf yang isinya HANYA satu placeholder bernilai beberapa baris dijadikan
    satu paragraf per baris — format paragraf (penomoran a./1., inden) ikut,
    sehingga daftar sertifikat atau daftar dokumen menjadi daftar bernomor.
    Kembalikan jumlah paragraf yang ditambahkan.
    """
    tambah = 0
    for para in list(iter_all_paragraphs(doc)):
        teks = "".join(t.text or "" for t in para._element.iter(_W_T)).strip()
        m = _POLA_PLACEHOLDER.fullmatch(teks)
        if not m or m.group(1) not in data:
            continue
        baris = _baris(data[m.group(1)])
        if len(baris) < 2:
            continue
        ph = m.group(0)
        sebelum = para._element
        for b in baris[1:]:
            salinan = copy.deepcopy(para._element)
            sebelum.addnext(salinan)
            _replace_in_para_xml(Paragraph(salinan, para._parent), ph, b)
            sebelum = salinan
            tambah += 1
        _replace_in_para_xml(para, ph, baris[0])
    return tambah


def _baris_baru_jadi_br(doc: Document) -> None:
    """
    Sisa baris baru di tengah kalimat → pindah baris (Shift+Enter) di Word, dan
    karakter tab → tab Word (mis. "Bangunan<TAB>292.748.435" di resume nilai).
    """
    for root in bagian_dokumen(doc):
        for t in list(root.iter(_W_T)):
            if not t.text or ("\n" not in t.text and "\t" not in t.text):
                continue
            potongan = re.split(r"(\n|\t)", t.text.replace("\r", ""))
            _set_t_text(t, potongan[0])
            sebelum = t
            for i in range(1, len(potongan), 2):
                pemisah = t.makeelement(_W_BR if potongan[i] == "\n" else _W_TAB, {})
                sebelum.addnext(pemisah)
                sebelum = pemisah
                if potongan[i + 1]:
                    baru = t.makeelement(_W_T, {})
                    _set_t_text(baru, potongan[i + 1])
                    sebelum.addnext(baru)
                    sebelum = baru


def placeholders_dari_bytes(docx_bytes: bytes) -> set[str]:
    """Placeholder template; isi blok {{#ulang bangunan}} dibaca sebagai salinan pertama (bangunan1_…)."""
    doc = Document(BytesIO(docx_bytes))
    perluas_ulang(doc, None)
    return collect_placeholders(doc)


def ulang_dari_bytes(docx_bytes: bytes, bersarang: bool = False) -> set[str]:
    """
    Awalan blok berulang terluar di template: {{#ulang bangunan}} → {'bangunan'}.
    bersarang=True: nama semua blok, termasuk di dalam blok lain ({{#ulang obyek_bangunan}} → 'bangunan').
    """
    doc = Document(BytesIO(docx_bytes))
    return nama_ulang(doc) if bersarang else awalan_ulang(doc)


def pindai_kondisi(docx_bytes: bytes) -> LaporanKondisi:
    """Daftar bagian bersyarat di template dan kesalahan penulisannya (dokumen tidak diubah)."""
    return terapkan_kondisi(Document(BytesIO(docx_bytes)), None)


def template_setelah_kondisi(docx_bytes: bytes, data: dict[str, str], hanya: set[str] | None = None) -> bytes:
    """
    Template dengan bagian bersyarat sudah diselesaikan, placeholder belum diisi.
    Pembanding untuk bandingkan_format: paragraf yang dibuang kondisi memang
    sengaja hilang, selebihnya hanya isi teks yang boleh berubah.
    hanya: selesaikan hanya syarat yang kuncinya semua ada di himpunan ini (profil laporan);
    syarat lain dan baris berulang dibiarkan.
    """
    doc = Document(BytesIO(docx_bytes))
    ada_penanda = bool(collect_placeholders(doc, penanda=True) - collect_placeholders(doc))
    if ada_penanda:
        terapkan_kondisi(doc, data, hanya)
    if hanya is not None:
        out = BytesIO()
        doc.save(out)
        return out.getvalue()
    if not perbanyak_paragraf(doc, data) and not ada_penanda:
        return docx_bytes
    out = BytesIO()
    doc.save(out)
    return out.getvalue()


def isi_dokumen(
    docx_bytes: bytes,
    data: dict[str, str],
    find_replace_pairs: list[tuple[str, str]] | tuple = (),
    kondisi: bool = False,
) -> tuple[bytes, str, list[str]]:
    """
    Isi template dengan data lalu terapkan Find & Replace.
    kondisi=True: selesaikan dulu bagian {{#jika …}}…{{/jika}} dengan data yang sama,
    dan jadikan placeholder beberapa baris yang berdiri sendiri satu paragraf per baris.
    Kembalikan (docx hasil, teks untuk preview/cek, placeholder yang tersisa).
    Penanda bersyarat yang tidak terselesaikan ikut dilaporkan sebagai sisa.
    """
    doc = Document(BytesIO(docx_bytes))
    if kondisi:
        terapkan_kondisi(doc, data)
        perbanyak_paragraf(doc, data)
    replace_placeholders(doc, data)
    _baris_baru_jadi_br(doc)
    if find_replace_pairs:
        apply_find_replace(doc, list(find_replace_pairs))
    output = BytesIO()
    doc.save(output)
    sisa = sorted(collect_placeholders(doc, penanda=kondisi), key=str.lower)
    return output.getvalue(), extract_text_from_docx(doc), sisa


def extract_text_from_docx(docx_obj: Document) -> str:
    """
    Ekstrak semua teks: paragraf tubuh dokumen + isi sel tabel.
    Versi lama hanya mengambil doc.paragraphs sehingga tabel tidak ikut dipreview.
    """
    parts: list[str] = []

    for para in docx_obj.paragraphs:
        parts.append(para.text)

    def _collect_table(table):
        for row in table.rows:
            row_cells = []
            for cell in row.cells:
                cell_text = " | ".join(
                    para.text for para in cell.paragraphs if para.text.strip()
                )
                if cell_text:
                    row_cells.append(cell_text)
                for nested in cell.tables:
                    _collect_table(nested)
            if row_cells:
                parts.append("  ".join(row_cells))

    for table in docx_obj.tables:
        _collect_table(table)

    return "\n".join(parts)


def highlight_placeholders(text: str) -> str:
    return re.sub(r"(\{\{.*?\}\})", r"[PLACEHOLDER:\1]", text)


_KARAKTER_TERLARANG = re.compile(r'[\\/:*?"<>|\r\n\t]+')


def nama_file_hasil(pola: str, nama_template: str, data: dict[str, str]) -> str:
    """
    Nama file hasil (tanpa ekstensi) dari pola berisi {{key}}.
    {{nama_file}} = nama template tanpa .docx; key yang tidak ada → kosong.
    Contoh: "LP_{{nama}}" + {"nama": "PT ABC"} → "LP_PT ABC"
    """
    stem = Path(nama_template).stem
    nilai = {**data, "nama_file": stem}
    hasil = _POLA_PLACEHOLDER.sub(lambda m: str(nilai.get(m.group(1), "")), pola)
    hasil = _KARAKTER_TERLARANG.sub("-", hasil)
    hasil = re.sub(r"\s+", " ", hasil).strip(" ._-")
    return hasil[:150] or stem


def konteks_placeholder(docx_bytes: bytes, lebar: int = 200) -> dict[str, str]:
    """Kalimat di sekitar kemunculan pertama tiap placeholder, untuk memahami artinya."""
    doc = Document(BytesIO(docx_bytes))
    hasil: dict[str, str] = {}
    for para in iter_all_paragraphs(doc):
        teks = "".join(t.text or "" for t in para._element.iter(_W_T))
        for m in _POLA_PLACEHOLDER.finditer(teks):
            if adalah_penanda(m.group(1)):
                continue
            hasil.setdefault(
                m.group(1), teks[max(0, m.start() - lebar): m.end() + lebar].strip()
            )
    return hasil


def bandingkan_format(asli: bytes, hasil: bytes) -> list[str]:
    """
    Pastikan hanya isi teks yang berubah. Bandingkan setiap bagian .docx setelah
    teks di semua <w:t> dikosongkan: gaya, tabel, header/footer, gambar, dan
    penomoran harus identik. Kembalikan nama bagian yang berbeda (kosong = utuh).
    """
    from lxml import etree

    def _kerangka(data: bytes, nama: str) -> bytes:
        if not nama.endswith(".xml") and not nama.endswith(".rels"):
            return data
        try:
            root = etree.fromstring(data)
        except etree.XMLSyntaxError:
            return data
        # Isi teks diabaikan: elemen <w:t> dan pindah baris biasa (nilai beberapa
        # baris) dibuang dari kerangka. Run beserta formatnya, pemisah halaman/kolom,
        # tabel, gambar, dsb. tetap dibandingkan.
        for t in list(root.iter(_W_T)):
            t.getparent().remove(t)
        for br in list(root.iter(_W_BR)):
            if br.get(_W_TYPE) in (None, "textWrapping"):
                br.getparent().remove(br)
        # Tab di dalam run adalah isi teks; tab stop paragraf (w:tabs/w:tab) tetap dibandingkan
        for tab in list(root.iter(_W_TAB)):
            if tab.getparent().tag == _W_R:
                tab.getparent().remove(tab)
        # Daftar jenis isi & relasi: urutannya tidak bermakna (python-docx menyusun ulang)
        if nama == "[Content_Types].xml" or nama.endswith(".rels"):
            anak = sorted(root, key=lambda e: etree.tostring(e, method="c14n"))
            root[:] = anak
        return etree.tostring(root, method="c14n")

    za = zipfile.ZipFile(BytesIO(asli))
    zb = zipfile.ZipFile(BytesIO(hasil))
    beda = sorted(set(za.namelist()) ^ set(zb.namelist()))
    for nama in sorted(set(za.namelist()) & set(zb.namelist())):
        if _kerangka(za.read(nama), nama) != _kerangka(zb.read(nama), nama):
            beda.append(nama)
    return beda


def ikuti_kapitalisasi(lama: str, baru: str) -> str:
    """
    Pertahankan gaya huruf template: bila teks lama ditulis KAPITAL SEMUA
    (mis. nama penerima surat), teks pengganti ikut kapital. Placeholder
    {{...}} tidak dianggap memberi contoh gaya.
    """
    if "{{" in lama:
        return baru
    huruf = [c for c in lama if c.isalpha()]
    if len(huruf) >= 2 and all(c.isupper() for c in huruf):
        return baru.upper()
    return baru
