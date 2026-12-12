"""
Pustaka template (Fase 1): pilih template dari profil penugasan, lihat kamus data
baku, dan periksa/migrasikan placeholder template lama ke nama baku.
"""
import zipfile
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

from halaman.komponen_tim import daftar_tim, hapus_tim, simpan_tim, unduh_tim, url_tim_tersimpan
from halaman.komponen_frasa import FILE_FRASA, frasa_aktif, hapus_frasa_uji, simpan_frasa_uji
from halaman.komponen_klien import (
    daftar_klien,
    hapus_sumber,
    pilih_klien,
    simpan_sumber,
    unduh,
    url_tersimpan,
)
from report_maker.docx_engine import bandingkan_format, placeholders_dari_bytes
from report_maker.frasa import isi_frasa, kebutuhan_frasa
from report_maker.klien import tabel_klien
from report_maker.tim import PERAN
from report_maker.katalog import (
    KRITERIA,
    ganti_ke_nama_baku,
    muat_kamus,
    muat_katalog,
    nama_file_cocok,
    periksa_placeholder,
    pilih_template,
)

FOLDER_PUSTAKA = Path(__file__).resolve().parent.parent / "pustaka"
FOLDER_TEMPLATE = FOLDER_PUSTAKA / "template"


@st.cache_data(show_spinner=False)
def _kamus(isi: bytes):
    return muat_kamus(isi)


@st.cache_data(show_spinner=False)
def _katalog(isi: bytes):
    return muat_katalog(isi)


st.subheader("Pustaka template")
st.caption(
    "Fase 1: satu kamus nama data untuk semua template, dan katalog yang memilih template "
    "sesuai profil penugasan. Keduanya file Excel yang dirawat tim QC — tanpa mengubah kode."
)

with st.expander("Sumber kamus & katalog"):
    st.caption("Bawaan: `pustaka/kamus_data.xlsx` dan `pustaka/katalog_template.xlsx`. "
               "Upload versi lain untuk mencoba perubahan sebelum disimpan ke pustaka.")
    c1, c2 = st.columns(2)
    up_kamus = c1.file_uploader("Kamus data (.xlsx)", type=["xlsx"], key="up_kamus")
    up_katalog = c2.file_uploader("Katalog template (.xlsx)", type=["xlsx"], key="up_katalog")
    c1.download_button("Unduh kamus bawaan", (FOLDER_PUSTAKA / "kamus_data.xlsx").read_bytes(),
                       file_name="kamus_data.xlsx")
    c2.download_button("Unduh katalog bawaan", (FOLDER_PUSTAKA / "katalog_template.xlsx").read_bytes(),
                       file_name="katalog_template.xlsx")

try:
    kamus = _kamus(up_kamus.getvalue() if up_kamus else (FOLDER_PUSTAKA / "kamus_data.xlsx").read_bytes())
    katalog = _katalog(up_katalog.getvalue() if up_katalog else (FOLDER_PUSTAKA / "katalog_template.xlsx").read_bytes())
except Exception as e:  # format Excel salah: tampilkan, jangan hentikan aplikasi
    st.error(f"Kamus/katalog tidak bisa dibaca: {e}")
    st.stop()

tab_pilih, tab_klien, tab_tim, tab_frasa, tab_kamus, tab_periksa = st.tabs(
    ["Pilih template", "Data klien", "Tim penilai", "Frasa", "Kamus data", "Periksa & migrasi template"]
)

# ---------------------------------------------------------------------------
# Pilih template dari profil penugasan
# ---------------------------------------------------------------------------
with tab_pilih:
    st.markdown("**Profil penugasan**")
    profil: dict[str, object] = {}
    kolom = st.columns(3)
    for i, k in enumerate(KRITERIA):
        opsi = katalog.pilihan.get(k, [])
        with kolom[i % 3]:
            if k == "Pendekatan":
                profil[k] = st.multiselect(k, opsi, default=opsi[:2], key=f"profil_{k}")
            else:
                profil[k] = st.selectbox(k, opsi, key=f"profil_{k}")

    hasil = pilih_template(katalog, profil)
    tersedia = [f.name for f in FOLDER_TEMPLATE.glob("*.docx")] if FOLDER_TEMPLATE.exists() else []
    kosong = [p for p in hasil if p.terpilih is None and p.wajib]

    st.markdown("**Susunan laporan**")
    if kosong:
        st.warning(
            f"{len(kosong)} bagian wajib belum punya template untuk profil ini:\n"
            + "\n".join(f"- **{p.bagian}** — {p.peringatan}" for p in kosong)
        )
    else:
        st.success(f"Semua bagian wajib tersedia — {sum(1 for p in hasil if p.terpilih)} template.")

    st.dataframe(
        pd.DataFrame([{
            "Bagian": p.bagian + ("" if p.wajib else " (opsional)"),
            "Template": p.terpilih.nama_file if p.terpilih else "—",
            "Kode": p.terpilih.kode if p.terpilih else "",
            "Versi": p.terpilih.versi if p.terpilih else "",
            "Dipilih karena": p.alasan or p.peringatan,
            "Catatan": (p.peringatan if p.terpilih else "") or (p.terpilih.catatan if p.terpilih else ""),
            "File ada di pustaka": (
                "—" if not p.terpilih else "✅" if nama_file_cocok(p.terpilih.nama_file, tersedia) else "❌"
            ),
        } for p in hasil]),
        hide_index=True,
        width="stretch",
    )
    if tersedia:
        with st.expander(f"Unduh template dari pustaka ({len(tersedia)})"):
            st.caption("Di **Mode placeholder** template ini bisa langsung dipilih tanpa upload "
                       "(Template laporan → Dari pustaka); unduh di sini bila ingin membukanya di Word. Isi lembar kerja memakai kunci di tab "
                       "**Kamus data**; daftar (sertifikat, data, batas) cukup ditulis satu butir per baris "
                       "dengan Alt+Enter di sel Excel.")
            for f in sorted(FOLDER_TEMPLATE.glob("*.docx")) + sorted(FOLDER_TEMPLATE.glob("*.xlsx")):
                st.download_button(f"⬇️ {f.name}", f.read_bytes(), file_name=f.name, key=f"unduh_tpl_{f.name}")
    else:
        st.caption(
            "File template belum disimpan di `pustaka/template/`. Langkah berikutnya: menyimpan "
            "file-file template di sana (atau di Google Drive/server kantor), lalu template terpilih "
            "langsung dipakai di halaman Laporan otomatis tanpa upload."
        )
    with st.expander("Kandidat lain per bagian"):
        for p in hasil:
            lain = [t for t in p.kandidat if not p.terpilih or t.kode != p.terpilih.kode]
            if lain:
                st.markdown(f"**{p.bagian}**: " + ", ".join(
                    f"{t.kode} ({t.status}, spesifik {t.spesifik})" for t in lain))

# ---------------------------------------------------------------------------
# Data klien dari daftar proposal
# ---------------------------------------------------------------------------
with tab_klien:
    st.caption(
        "Nama, singkatan, alamat dan UP klien diambil dari daftar proposal, lalu mengisi "
        "`{{klien_nama}}`, `{{klien_singkatan}}`, `{{klien_alamat}}`, `{{nomor_proposal}}`, dst. "
        "di Mode placeholder. Kolom fee tidak dibaca."
    )
    with st.expander("Sumber daftar proposal", expanded=not url_tersimpan()):
        url = st.text_input(
            "Link Google Sheet",
            value=url_tersimpan(),
            placeholder="https://docs.google.com/spreadsheets/d/…",
            help="Sheet harus bisa dibuka lewat link (Viewer). Simpan sebagai "
                 "DAFTAR_PROPOSAL_URL di .streamlit/secrets.toml agar dimuat otomatis.",
            key="url_daftar_proposal",
        )
        c1, c2 = st.columns(2)
        if c1.button("Muat dari Google Sheet", disabled=not url, width="stretch"):
            try:
                unduh.clear()
                simpan_sumber(unduh(url), "daftar.csv", "Google Sheet")
            except Exception as e:
                st.error(str(e))
        up_daftar = c2.file_uploader(
            "atau upload ekspor sheet (.xlsx / .csv)", type=["xlsx", "csv"], key="up_daftar"
        )
        # Simpan hanya saat file baru dipilih, agar "Lupakan sumber" tetap berlaku
        if up_daftar is not None and st.session_state.get("_id_daftar") != up_daftar.file_id:
            st.session_state["_id_daftar"] = up_daftar.file_id
            simpan_sumber(up_daftar.getvalue(), up_daftar.name, f"File {up_daftar.name}")

    daftar, keterangan = daftar_klien()
    if daftar is None:
        if keterangan:
            st.error(keterangan)
        else:
            st.info("Belum ada daftar proposal. Muat dari Google Sheet atau upload ekspornya.")
    else:
        jumlah_prop = sum(len(k.proposal) for k in daftar)
        c1, c2 = st.columns([4, 1], vertical_alignment="center")
        c1.success(f"{len(daftar)} klien, {jumlah_prop} nomor proposal — sumber: {keterangan}.")
        if keterangan != "Google Sheet (secrets)" and c2.button("Lupakan sumber", width="stretch"):
            hapus_sumber()
            st.rerun()

        cari = st.text_input("Cari klien", placeholder="nama atau singkatan", key="cari_klien")
        df_klien = tabel_klien(daftar)
        if cari:
            df_klien = df_klien[
                df_klien["klien_nama"].str.contains(cari, case=False, regex=False)
                | df_klien["klien_singkatan"].str.contains(cari, case=False, regex=False)
            ]
        st.dataframe(df_klien, hide_index=True, width="stretch")

        st.markdown("**Coba pilih klien**")
        _, contoh = pilih_klien(daftar, "pustaka")
        if contoh:
            st.dataframe(
                pd.DataFrame({"Placeholder": [f"{{{{{k}}}}}" for k in contoh], "Nilai": list(contoh.values())}),
                hide_index=True,
                width="stretch",
            )

        buf = BytesIO()
        tabel_klien(daftar).to_excel(buf, index=False, sheet_name="Klien")
        st.download_button("Unduh master klien (.xlsx)", buf.getvalue(), file_name="master_klien.xlsx")

# ---------------------------------------------------------------------------
# Master tim penilai
# ---------------------------------------------------------------------------
with tab_tim:
    st.caption(
        "Satu baris per orang: kolom **nama** (wajib), **inisial**, **mappi**, **rmk**, dan kolom "
        "lain bila perlu (mis. jabatan, izin). Di Mode placeholder, anggota dipilih per peran — "
        + ", ".join(f"{v} (`{{{{{k}_nama}}}}`)" for k, v in PERAN.items())
        + " — dan setiap kolom menjadi `{{<peran>_<kolom>}}`. Penilai Publik disarankan dari "
        "inisial di nomor proposal."
    )
    with st.expander("Sumber master tim", expanded=not url_tim_tersimpan()):
        url_t = st.text_input(
            "Link Google Sheet", value=url_tim_tersimpan(),
            placeholder="https://docs.google.com/spreadsheets/d/…",
            help="Sheet harus bisa dibuka lewat link (Viewer). Simpan sebagai DAFTAR_TIM_URL "
                 "di .streamlit/secrets.toml agar dimuat otomatis.",
            key="url_master_tim",
        )
        c1, c2 = st.columns(2)
        if c1.button("Muat dari Google Sheet", disabled=not url_t, width="stretch", key="muat_tim"):
            try:
                unduh_tim.clear()
                simpan_tim(unduh_tim(url_t), "tim.csv", "Google Sheet")
            except Exception as e:
                st.error(str(e))
        up_tim = c2.file_uploader("atau upload file (.xlsx / .csv)", type=["xlsx", "csv"], key="up_tim")
        if up_tim is not None and st.session_state.get("_id_tim") != up_tim.file_id:
            st.session_state["_id_tim"] = up_tim.file_id
            simpan_tim(up_tim.getvalue(), up_tim.name, f"File {up_tim.name}")
        contoh = BytesIO()
        pd.DataFrame([
            {"nama": "Nama Penilai Contoh, MAPPI (Cert.)", "inisial": "XA", "jabatan": "Penilai Publik",
             "mappi": "00-S-00000", "rmk": "RMK-0000.00000", "izin": "P-0.00.00000"},
            {"nama": "Nama Surveyor Contoh", "inisial": "XB", "jabatan": "Surveyor",
             "mappi": "00-T-00000", "rmk": "", "izin": ""},
        ]).to_excel(contoh, index=False, sheet_name="Tim")
        st.download_button("Unduh contoh format (.xlsx)", contoh.getvalue(), file_name="contoh_master_tim.xlsx")

    tim, ket_tim = daftar_tim()
    if tim is None:
        (st.error if ket_tim else st.info)(ket_tim or "Belum ada master tim. Muat dari Google Sheet atau upload file.")
    else:
        c1, c2 = st.columns([4, 1], vertical_alignment="center")
        c1.success(f"{len(tim)} anggota — sumber: {ket_tim}.")
        if ket_tim != "Google Sheet (secrets)" and c2.button("Lupakan sumber", width="stretch", key="lupa_tim"):
            hapus_tim()
            st.rerun()
        st.dataframe(pd.DataFrame([a.data for a in tim]), hide_index=True, width="stretch")

# ---------------------------------------------------------------------------
# Frasa baku & bagian bersyarat
# ---------------------------------------------------------------------------
with tab_frasa:
    st.caption(
        "Kalimat baku yang dipakai banyak template, dirawat di `pustaka/frasa.xlsx`. Tulis "
        "`{{frasa_objek}}` di template; aplikasi memilih baris pertama yang syaratnya terpenuhi "
        "oleh data penugasan. Lihat sheet *Petunjuk* di file tersebut."
    )
    c1, c2, c3 = st.columns([2, 1, 1])
    up_frasa = c1.file_uploader("Coba versi lain (.xlsx)", type=["xlsx"], key="up_frasa",
                                help="Dipakai juga di Mode placeholder selama sesi ini.")
    if up_frasa is not None and st.session_state.get("_id_frasa") != up_frasa.file_id:
        st.session_state["_id_frasa"] = up_frasa.file_id
        simpan_frasa_uji(up_frasa.name, up_frasa.getvalue())
    c2.download_button("Unduh frasa bawaan", FILE_FRASA.read_bytes(), file_name="frasa.xlsx")
    frasa, sumber_frasa, galat_frasa = frasa_aktif()
    if galat_frasa:
        st.warning(galat_frasa)
    if "versi uji" in sumber_frasa and c3.button("Kembali ke bawaan"):
        hapus_frasa_uji()
        st.rerun()
    st.success(f"{len(frasa)} kunci frasa, {sum(map(len, frasa.values()))} baris — {sumber_frasa}.")
    st.dataframe(
        pd.DataFrame([
            {"Placeholder": f"{{{{{b.kunci}}}}}", "Syarat": b.syarat or "(bawaan)",
             "Teks": b.teks or "(kosong)", "Catatan": b.catatan}
            for baris in frasa.values() for b in baris
        ]),
        hide_index=True, width="stretch",
    )

    st.markdown("**Coba frasa**")
    pilih_frasa = st.multiselect("Frasa", list(frasa), default=list(frasa)[:3], key="coba_frasa")
    perlu = sorted(kebutuhan_frasa(frasa, set(pilih_frasa)))
    if perlu:
        st.caption("Isi data contoh — kosongkan untuk melihat kalimat bawaan.")
        df_coba = st.data_editor(
            pd.DataFrame({"Data": perlu, "Nilai": [""] * len(perlu)}),
            hide_index=True, width="stretch", disabled=["Data"], key=f"coba_data_{'|'.join(perlu)}",
        )
        data_coba = {r["Data"]: str(r["Nilai"] or "").strip() for _, r in df_coba.iterrows()}
        hasil = isi_frasa(frasa, set(pilih_frasa), {k: v for k, v in data_coba.items() if v})
        for k in pilih_frasa:
            if k in hasil.nilai:
                st.markdown(f"`{{{{{k}}}}}` · {hasil.keterangan[k]}")
                st.write(hasil.nilai[k] or "*(kosong)*")
            else:
                st.warning(f"`{{{{{k}}}}}`: tidak ada baris yang syaratnya terpenuhi.")

    with st.expander("Bagian bersyarat di template Word"):
        st.markdown(
            "Paragraf, tabel, atau kata yang hanya muncul bila syaratnya terpenuhi:\n\n"
            "| Di template | Arti |\n|---|---|\n"
            "| `{{#jika luas_bangunan}}` … `{{/jika}}` | dipakai bila luas bangunan terisi dan bukan 0 |\n"
            "| `{{#jika jenis_aset = ruko; rumah tinggal}}` | sama dengan salah satu |\n"
            "| `{{#jika tujuan_penilaian != untuk kepentingan lelang}}` | tidak sama dengan |\n"
            "| `{{#jika kreditur & nilai_likuidasi}}` | keduanya terisi |\n"
            "| `{{#jika_tidak kreditur}}` | kebalikan |\n"
            "| `{{#lain}}` | bagian pengganti bila syarat tidak terpenuhi |\n\n"
            "- **Blok**: penanda ditulis di paragrafnya sendiri; semua paragraf dan tabel di "
            "antaranya ikut dipakai atau dibuang. Boleh bersarang.\n"
            "- **Sebaris**: dalam satu paragraf, mis. `hak {{#jika jenis_hak = SHM}}milik"
            "{{#lain}}guna bangunan{{/jika}}`.\n"
            "- Data yang tidak ada dianggap kosong. Hasil tiap syarat tampil di **Mode placeholder "
            "→ Bagian bersyarat**, dan format dokumen tetap diverifikasi utuh."
        )

# ---------------------------------------------------------------------------
# Kamus data
# ---------------------------------------------------------------------------
with tab_kamus:
    df_kamus = pd.DataFrame([{
        "Placeholder": f"{{{{{e.kunci}}}}}", "Label": e.label, "Kelompok": e.kelompok,
        "Tipe": e.tipe, "Sumber utama": e.sumber_utama, "Nama lama": "; ".join(e.alias),
    } for e in kamus.entri.values()])
    kelompok = st.multiselect("Kelompok", sorted(df_kamus["Kelompok"].unique()), key="kamus_kelompok")
    if kelompok:
        df_kamus = df_kamus[df_kamus["Kelompok"].isin(kelompok)]
    st.caption(
        f"{len(kamus.entri)} data baku. Akhiran gaya dibuat otomatis: `_kapital`, `_judul`, `_kecil` "
        "untuk teks; `_kalimat_cap`, `_kalimat`, `_format` untuk rupiah."
    )
    st.dataframe(df_kamus, hide_index=True, width="stretch")

# ---------------------------------------------------------------------------
# Periksa & migrasi template lama
# ---------------------------------------------------------------------------
with tab_periksa:
    st.caption(
        "Upload template yang sudah ada. Aplikasi menunjukkan placeholder yang belum memakai nama "
        "baku, lalu membuat versi bernama baku — hanya nama placeholder yang berubah, format utuh."
    )
    files = st.file_uploader("Template (.docx)", type=["docx"], accept_multiple_files=True, key="periksa_tpl")
    if files:
        ringkas, hasil_migrasi = [], {}
        for f in files:
            isi = f.getvalue()
            df = periksa_placeholder(placeholders_dari_bytes(isi), kamus)
            baru, peta = ganti_ke_nama_baku(isi, kamus)
            utuh = not bandingkan_format(isi, baru)
            hasil_migrasi[f.name] = (baru, peta, utuh)
            ringkas.append({
                "File": f.name,
                "Placeholder": len(df),
                "✅ Baku": int((df["Status"] == "✅ Baku").sum()),
                "🔁 Nama lama": int((df["Status"] == "🔁 Nama lama").sum()),
                "❌ Tidak dikenal": int(df["Status"].str.startswith("❌").sum()),
                "Format setelah migrasi": "✅ utuh" if utuh else "❌ berubah",
            })
            with st.expander(f"{f.name} — {len(df)} placeholder"):
                st.dataframe(df, hide_index=True, width="stretch")
        st.dataframe(pd.DataFrame(ringkas), hide_index=True, width="stretch")

        tidak_dikenal = sum(r["❌ Tidak dikenal"] for r in ringkas)
        if tidak_dikenal:
            st.info(f"{tidak_dikenal} placeholder tidak ada di kamus — tambahkan ke kamus (sebagai data "
                    "baru atau sebagai nama lama dari data yang sudah ada), lalu periksa ulang.")
        zip_buf = BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as z:
            for nama, (baru, _, utuh) in hasil_migrasi.items():
                if utuh:
                    z.writestr(nama, baru)
        st.download_button(
            "Unduh template bernama baku (.zip)",
            data=zip_buf.getvalue(),
            file_name="Template_nama_baku.zip",
            mime="application/zip",
            type="primary",
            disabled=not any(peta for _, peta, _ in hasil_migrasi.values()),
        )
