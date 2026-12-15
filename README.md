# SRR Kalibata Report Maker

Aplikasi Streamlit untuk mengisi template laporan Word (`.docx`) dari data
lembar kerja Excel (`.xlsx`) secara otomatis, lengkap dengan terbilang Rupiah,
pemeriksaan kelengkapan data, dan ekspor PDF.

## Menjalankan

```bash
pip install -r requirements.txt
streamlit run CreateLP5.py
```

Aplikasi terbuka di `http://localhost:8501` dengan dua halaman (menu di atas).

## Laporan otomatis (halaman utama) — tanpa placeholder

1. **Upload** template laporan (.docx — boleh banyak file: bab-bab laporan,
   surat pengantar, ringkasan, dll.), lembar kerja penilaian (.xlsx), dan
   dokumen pendukung — sertifikat tanah, IMB/PBG, proposal (.pdf / .docx).
2. Klik **Analisis dokumen**. Claude membaca template dan menemukan sendiri
   data objek yang harus diisi/diganti (pemberi tugas, alamat, sertifikat,
   NIB, pemegang hak, luas, IMB, nilai, tanggal, dll.) — baik berupa
   placeholder `{{...}}` maupun data dari laporan lama.
3. Untuk setiap data, Claude mengambil nilainya dari **setiap** sumber
   (termasuk masing-masing sertifikat bila ada beberapa) dan menandai nilai
   yang tidak terbaca jelas (buram, dicoret, tulisan tangan meragukan).
   Sumber yang dipakai ditentukan **aturan tetap** aplikasi, bukan AI:

   | Kategori data | Sumber utama | Bila tidak ada / tidak jelas |
   |---|---|---|
   | Sertifikat (nomor & jenis hak, NIB, luas tanah, pemegang hak, terbit, surat ukur, letak) | Sertifikat | Lembar kerja |
   | Bangunan | IMB/PBG | Lembar kerja |
   | Penugasan (pemberi tugas, debitur, proposal) | Proposal | Lembar kerja |
   | Hasil penilaian (tanggal, nilai, kurs) | Lembar kerja | — |

   Nilai 0 (perhitungan belum selesai) tidak pernah dipilih. Kolom *Dasar
   pilihan* menjelaskan alasannya. Jenis dokumen dikenali Claude, atau dari
   nama file (SHM/SHGB/sertifikat, IMB/PBG, proposal/SPN, .xlsx).
4. Konsistensi antarsumber dicek: data yang **berbeda** (mis. luas di lembar
   kerja 312 m², di sertifikat 315 m²) tampil paling atas dengan ⚠️.
5. Periksa tabel temuan. Kolom **Gunakan** berisi sumber yang disarankan —
   ganti bila perlu, pilih *Isi manual*, atau *Jangan ubah*. Rincian setiap
   penggantian (paragraf, teks lama → teks baru) bisa dilihat sebelum unduh.
   Kolom *Muncul di* menunjukkan file mana saja yang memuat data itu — satu
   pilihan diterapkan seragam di semua bab dan surat.
6. **Preview** laporan sebelum diunduh:
   - *Tampilan halaman* — halaman laporan persis seperti hasil cetak (butuh
     LibreOffice), bisa disaring ke halaman yang berubah saja.
   - *Perubahan teks* — setiap paragraf yang berubah, teks lama dicoret dan
     teks baru disorot.
   Ubah pilihan di tabel temuan bila ada yang keliru; preview ikut diperbarui.
7. **Unduh** laporan (.docx, dan PDF bila LibreOffice tersedia). Banyak file
   diunduh sekaligus sebagai .zip, atau satu per satu. Placeholder yang
   tersisa dan nominal yang tidak sesuai terbilang diperingatkan per file.

Catatan:
- Nilai dari lembar kerja selalu dibaca dari **sel aslinya**, bukan salinan
  AI. Terbilang dihitung aplikasi dari angka terpilih, bukan ditulis AI.
- Format angka mengikuti template — desimal, titik ribuan, dan satuan:
  "1.974,00 m²" dari sertifikat ditulis `1.974,00` bila template `455,00`.
  Nomor/kode (diawali nol, mis. `05396`) ditulis apa adanya.
- Hanya teks yang diganti yang berubah; format huruf di sekitarnya tetap.
  Di langkah Unduh, setiap file hasil **diverifikasi** terhadap templatenya:
  gaya, tabel, header/footer, gambar, dan penomoran harus identik — hanya isi
  teks yang boleh berbeda ("✅ Format template utuh").
- Angka dari Excel diberi titik ribuan (595400000 → 595.400.000) bila
  ≥ 10.000. Angka kecil (tahun, luas 416) dan data bernama nomor/kode
  (`kode_pos`, `nib`, `nomor_…`, `tahun_…`, `rt`, `rw`) ditulis apa adanya.
- Analisis berjalan di **latar belakang server** dengan tampilan kemajuan:
  aman ditinggal pindah aplikasi atau layar mati. Sesi (file, hasil, pilihan
  di tabel) dipertahankan 2 jam setelah koneksi terputus
  (`server.disconnectedSessionTTL` di `.streamlit/config.toml`).
- Hasil analisis disimpan di server selama 7 hari, dikunci dengan sidik isi
  file: meng-upload ulang file yang sama langsung memuat hasilnya **tanpa
  analisis ulang dan tanpa biaya**. Hasil hilang bila aplikasi di-reboot.
- Bawaan memakai tingkat berpikir *medium* agar cepat; aktifkan **Analisis
  lebih teliti** di Pengaturan untuk dokumen rumit.
- Satu analisis memakai `claude-opus-5-5`; perkiraan biaya kasar
  US$0,30–1 per laporan tergantung jumlah halaman sumber. Total PDF maksimal
  30 MB.
- Isi dokumen dikirim ke API Anthropic; pastikan sesuai kebijakan
  kerahasiaan data klien.

### Pemeriksaan tanpa AI

- **Pemeriksaan lembar kerja** — langsung setelah Excel di-upload (kedua
  halaman), sebelum analisis berbayar:
  error rumus (`#NAME?`, `#REF!`, …), rumus yang belum pernah dihitung
  (buka di Excel, Ctrl+Alt+F9, simpan), nilai pasar/likuidasi yang masih 0,
  isian sementara `xxx`, dan tanggal penilaian yang berbeda antar-sheet —
  lengkap dengan lokasi selnya.
- **Pemeriksaan logika nilai** — sebelum unduh: nilai likuidasi ≤ nilai
  pasar dan = nilai pasar × (1 − tarif likuidasi), tanah + bangunan (+ sarana)
  = total resume, total resume = nominal di surat (termasuk satuan Rp .000),
  serta urutan tanggal proposal → inspeksi/penilaian → laporan.

### Template induk

Di langkah Unduh halaman ini, **Buat template induk** mengganti data lama
yang ditemukan analisis dengan placeholder bernama jelas (`{{luas_tanah}}`,
`{{nilai_pasar}}`, `{{nilai_pasar_kalimat_cap}}` untuk terbilang), tanpa
memanggil AI lagi dan dengan format template tetap utuh (diverifikasi).
Hasilnya .zip berisi template `_induk.docx` dan `daftar_placeholder.csv`.
Pakai template induk untuk laporan berikutnya — analisis jadi lebih tepat,
atau isi di Mode placeholder langsung dari lembar kerja.

## Pustaka template (Fase 1)

Halaman **Pustaka template** memakai dua file Excel di `pustaka/` yang dirawat
tim QC tanpa mengubah kode (isi saat ini adalah contoh dengan data fiktif):

- **`kamus_data.xlsx`** — satu daftar nama data baku untuk SEMUA template
  (`nilai_pasar`, `pemegang_hak`, `luas_tanah`, …) beserta label, kelompok,
  tipe, sumber utama, dan **nama lamanya** (`NP_nominal`, `atasnama_sert`, …).
  Akhiran gaya dibuat otomatis: `_kapital`, `_judul`, `_kecil`, `_awal` (huruf pertama kapital) (teks) dan
  `_kalimat_cap`, `_kalimat`, `_format` (rupiah). Lihat sheet *Aturan nama*.
- **`katalog_template.xlsx`** — satu baris per file template dengan kriteria
  pemakaiannya (Klien, Tujuan, Dasar nilai, Jenis aset, Standar, Pendekatan;
  `*` = semua, `a; b` = salah satu). Sheet *Pilihan* berisi isi dropdown,
  sheet *Bagian laporan* urutan bab dan mana yang wajib.

Di halaman ini:

1. **Pilih template** — isi profil penugasan dari dropdown; aplikasi memilih
   satu template per bagian laporan (yang *Aktif*, cocok, dan paling
   spesifik — mis. surat khusus klien mengalahkan surat umum) dan menunjukkan
   bagian wajib yang belum punya template.
2. **Kamus data** — telusuri nama data baku per kelompok.
3. **Periksa & migrasi template** — upload template lama untuk melihat
   placeholder yang baku / bernama lama / tidak dikenal, lalu unduh versi
   bernama baku (format diverifikasi utuh).
4. **Data klien** — master klien yang disusun dari **daftar proposal**.
5. **Tim penilai** — master anggota tim untuk dropdown per peran.
6. **Frasa** — kalimat baku bersyarat (`pustaka/frasa.xlsx`), dengan tempat mencobanya.

### Data klien dari daftar proposal

Master klien tidak diketik ulang. Aplikasi membaca daftar proposal dari salah
satu sumber berikut:

- **Google Sheet.** Tempel link sheet di tab *Data klien*. Untuk sumber tetap,
  isi secret `DAFTAR_PROPOSAL_URL` di `.streamlit/secrets.toml` atau di
  Secrets Streamlit Cloud. Sheet harus dibagikan *"Siapa saja yang memiliki
  link"* (Viewer), atau dipublikasikan (*File → Bagikan → Publikasikan ke
  web*, format CSV).
- **File ekspor** (`.xlsx` / `.csv`) yang di-upload di tab yang sama.

Kolom yang dibaca: `no_proposal`, `tanggal_proposal`, `pemberi_tugas`,
`alamat_1`, `alamat_2`, `kota`, `kode_pos`, `up`, `penugasan`, `nama_file`,
dan `pembuatan_file`. **Kolom fee diabaikan** dan tidak pernah ditampilkan.

Aturan penyusunan:

- Klien dikelompokkan menurut nama. Tanda baca dan kata `PT`, `Tbk`,
  `Persero` tidak dihitung, sehingga "PT X (Persero) Tbk." sama dengan "PT X".
- Singkatan klien diambil dari segmen ke-4 nomor proposal
  (`YYMMDD.NNN/SRR-JK/SPN-A/`**`ABC`**`/XY`), yaitu yang paling sering dipakai.
- Nomor proposal yang muncul berulang (revisi) dihitung sekali. Yang dipakai
  adalah revisi terbaru.

Di **Mode placeholder**, bila template memakai placeholder klien, muncul
dropdown **Klien → Proposal**. Pilihan itu mengisi placeholder berikut:
`klien_nama`, `klien_singkatan`, `klien_alamat` (`_1`, `_2`), `klien_kota`,
`klien_kode_pos`, `klien_up`, `nomor_proposal`, `tanggal_proposal`, dan
`penugasan_jasa`. Akhiran gaya seperti `{{klien_nama_kapital}}` juga ikut
terisi. **Nilai di Excel tetap diutamakan**; daftar proposal hanya mengisi
yang kosong.

### Tim penilai

Master tim memuat satu baris per orang. Kolom **nama** wajib ada. Kolom yang
umum adalah `inisial`, `mappi`, `rmk`, dan `izin`; untuk laporan POJK juga
`sttd`, `sttd_tanggal`, `kualifikasi`, `jabatan`, dan `email`. Kolom lain juga boleh. Variasi judul seperti "No. MAPPI" atau "No RMK" dikenali
otomatis.

Master dimuat lewat secret `DAFTAR_TIM_URL` (Google Sheet yang dibagikan lewat
link), atau dengan upload di tab *Tim penilai*. Data orang sungguhan tidak
disimpan di repo.

Di Mode placeholder, muncul satu dropdown untuk setiap peran yang dipakai
template:

| Peran | Placeholder |
|---|---|
| Penilai Publik | `penilai_publik_*` |
| Reviewer | `reviewer_*` |
| Reviewer 2, Reviewer 3 | `reviewer2_*`, `reviewer3_*` |
| Surveyor 1 | `surveyor1_*` |
| Surveyor 2 | `surveyor2_*` |

Setiap kolom master menjadi `{{<peran>_<kolom>}}`, misalnya
`{{reviewer_mappi}}`. Penilai Publik dipilih otomatis dari inisial di akhir
nomor proposal. Peran baru ditambahkan di `PERAN` (`report_maker/tim.py`).

### Frasa baku

`pustaka/frasa.xlsx` (sheet *Frasa*) berisi kalimat yang dipakai di banyak
template. Tulis `{{frasa_objek}}` di template, dan aplikasi memilih **baris
pertama dari atas** yang syaratnya terpenuhi:

| Kunci | Syarat | Teks |
|---|---|---|
| `frasa_objek` | `luas_bangunan` | Objek … tanah seluas {{luas_tanah}} m² berikut bangunan seluas {{luas_bangunan}} m² … |
| `frasa_objek` | *(kosong = bawaan)* | Objek … sebidang tanah kosong seluas {{luas_tanah}} m² … |

- Teks boleh memuat placeholder, akhiran gaya/terbilang, frasa lain, dan
  bagian bersyarat sebaris.
- Tulis `(kosong)` bila kalimat itu memang tidak perlu ada.
- Data yang dibutuhkan frasa ikut dicari di lembar kerja dan ikut diperiksa di
  Kelengkapan Data (kolom *Dokumen*: `via {{frasa_…}}`).
- Nilai di Excel untuk kunci yang sama tetap diutamakan.
- Perubahan frasa bisa dicoba dulu dengan upload di tab *Frasa*, sebelum
  disimpan ke pustaka.

### Bagian bersyarat

Paragraf, tabel, atau kata yang hanya muncul bila syaratnya terpenuhi.

**Blok.** Setiap penanda ditulis di paragrafnya sendiri. Blok boleh mengapit
tabel dan boleh bersarang:

```
{{#jika luas_bangunan}}
Uraian bangunan … (paragraf dan tabel)
{{#lain}}
Tidak ada bangunan di atas tanah.
{{/jika}}
```

**Sebaris.** Pembuka dan penutup berada di satu paragraf:

```
Sertifikat hak {{#jika jenis_hak = SHM}}milik{{#lain}}guna bangunan{{/jika}}.
```

Hanya penanda dan cabang yang tidak dipakai yang dihapus. Format di dalam
cabang yang dipakai (mis. istilah Inggris yang dicetak miring) tetap utuh.

Bentuk syarat:

| Syarat | Terpenuhi bila |
|---|---|
| `kunci` | terisi, yaitu bukan kosong, `-`, `tidak`, atau angka 0 |
| `kunci = a; b` | sama dengan salah satu (huruf besar/kecil diabaikan) |
| `kunci != a` | tidak sama |
| `kunci ~ a; b` | memuat salah satu kata, mis. `pendekatan_penilaian ~ biaya` |
| `a & b` | semua terpenuhi |

Untuk kebalikannya, pakai `{{#jika_tidak …}}`. Data yang tidak ada dianggap
kosong.

Hasil setiap syarat tampil di **Bagian bersyarat** pada langkah ② Periksa.
Penanda yang salah tulis, misalnya tidak ditutup, ditampilkan sebagai error.
Penanda itu juga tetap terlihat di dokumen sebagai placeholder yang belum
terganti. Pemeriksaan format tetap berlaku: dokumen dibandingkan dengan
template yang bagian bersyaratnya sudah diselesaikan. Di Kelengkapan Data,
placeholder yang hanya ada di bagian yang dibuang ditandai ✅ *Bagian
bersyaratnya dibuang*, jadi tidak perlu diisi.

### Blok berulang

Bagian yang sama untuk beberapa bangunan atau sarana ditulis sekali di antara
`{{#ulang awalan}}` dan `{{/ulang}}`. Kedua penanda itu masing-masing berdiri sendiri di satu paragraf, pada tingkat
yang sama (boleh di dalam sel tabel). Di dalam blok, data memakai awalan tanpa nomor:

```
{{#ulang bangunan}}
{{bangunan_no}}. {{bangunan_nama}}
{{#jika bangunan_luas}}Luas {{bangunan_luas}} m²{{/jika}}
{{/ulang}}
```

- Blok disalin satu kali per bangunan yang ada di data: `bangunan1_…`, `bangunan2_…`, dan seterusnya. Isi
  `jumlah_bangunan` bila jumlahnya ingin ditentukan sendiri.
- Di salinan ke-*i*, `{{bangunan_x}}` menjadi `{{bangunan<i>_x}}` (termasuk di syarat `{{#jika …}}`), dan
  `{{bangunan_no}}` menjadi nomor urutnya.
- Tanpa data, blok hilang seluruhnya.
- Saat template dipindai, isi blok dibaca sebagai salinan pertama (`bangunan1_…`).
- Blok boleh bersarang. Awalan blok dalam ditulis dengan awalan blok luarnya:
  `{{#ulang obyek}} … {{#ulang obyek_bangunan}} {{obyek_bangunan_nama}} {{/ulang}} … {{/ulang}}`. Blok luar
  disalin dulu, sehingga kuncinya menjadi `obyek1_bangunan1_nama`, `obyek1_bangunan2_nama`,
  `obyek2_bangunan1_nama`, dan seterusnya.

Template induk memakai `{{#ulang bangunan}}` dan `{{#ulang sarana}}`, sehingga tidak ada lagi batas 3 bangunan
dan 4 sarana. Di **Siapkan lembar kerja**, jumlahnya bisa dipilih sampai 20; lewat data, sampai 50.

### Laporan multi obyek

Satu laporan untuk beberapa obyek (lokasi dan sertifikat berbeda) memakai data berawalan `obyek1_`,
`obyek2_`, …: `obyek1_nama` (huruf kecil, seperti `obyek_judul`), `obyek1_alamat`, `obyek1_kabupaten`,
`obyek1_luas_tanah`, `obyek1_daftar_sertifikat`, `obyek1_np_tanah`, `obyek1_bangunan1_nama`, `obyek1_sarana1_nama`,
dan seterusnya. Bila ada dua obyek atau lebih (`multi_obyek` otomatis "ya"):

- Sampul, surat, bab B, dan ringkasan menyebut lokasi semua obyek (`lokasi_multi`, kabupaten/kota dan provinsi
  tiap obyek). Bab B mendaftar dokumen kepemilikan per obyek.
- Surat, ringkasan eksekutif, dan kesimpulan bab D memuat **tabel nilai per obyek** dan jumlahnya
  (`rincian_nilai_obyek`).
- Resume dikelompokkan per obyek: baris judul obyek, komponen (a. Tanah, b. Bangunan, …), lalu *Jumlah obyek i*.
  Mesin, kendaraan, dan tanaman yang diisi sebagai `np_*` total ditulis sebagai kelompok tersendiri.
- Nilai total = jumlah semua obyek; `luas_tanah`/`luas_bangunan` total dihitung bila kosong;
  `obyek<i>_jumlah_sertifikat` dari `obyek<i>_daftar_sertifikat`.
- Bab E diulang per obyek (E.1 OBYEK 1 – …, E.2 OBYEK 2 – …): tanah, legalitas, lingkungan, site, tata kota,
  HBU, bangunan, dan sarana obyek itu. Lampiran foto juga per obyek.

Di **Siapkan lembar kerja**, pilih *Jumlah obyek* di profil; jumlah bangunan dan sarana yang dipilih berlaku per obyek.
Formulir mengelompokkan isian per obyek (*Obyek 1*, *Obyek 2*, …). Multi obyek untuk properti dan hotel (SPI atau
SPI + POJK); kapal dan mesin saja tetap satu obyek (pemeriksaan ② mengingatkan, juga bila ada obyek tanpa
`obyek<i>_np_*`). Contoh fiktif: sheet *Laporan multi obyek*.

#### POJK multi obyek (bab per obyek)

Dengan `standar_laporan` = `SPI + POJK` dan dua obyek atau lebih, susunan laporan mengikuti laporan pasar modal
untuk beberapa properti:

- Sampul memuat lokasi semua obyek; surat memuat dokumen kepemilikan per obyek dan tabel nilai per obyek.
- Daftar isi: *I. Uraian Umum*, lalu satu baris per obyek (*II. Penilaian Hotel*, *III. …*) dengan A–D.
- **Bab I. URAIAN UMUM** (bagian umum bab B lama): daftar obyek bernomor (`daftar_obyek`), mata uang, tujuan,
  asumsi, definisi nilai, tanggal, pemberi tugas, data, pendekatan, dan tinjauan ekonomi.
- **Satu bab per obyek** (`obyek<i>_bab` = II, III, …; mulai halaman baru): judul *PENILAIAN … DI* + alamat obyek,
  lalu *A. Ringkasan Eksekutif*, *B. Pendekatan dan Prosedur Penilaian*, *C. Uraian Penilaian* (termasuk DCF hotel,
  WACC, rekonsiliasi, dan kesimpulan nilai obyek itu), *D. Uraian Obyek Penilaian*. Nomor daftar mulai ulang di tiap bab.
- Per obyek isi `obyek<i>_nama`, `obyek<i>_uraian`, `obyek<i>_hbu_ringkas`, alamat & data tanah, data hotel
  (`obyek<i>_jumlah_kamar`, `obyek<i>_arr_tahun1`, …), `obyek<i>_indikasi_*`, dan `obyek<i>_np_*`.
- Isian umum (`pendekatan_penilaian`, `metode_pendapatan`, CAPM/WACC, asumsi proyeksi hotel, `bobot_pendapatan`,
  `alasan_rekonsiliasi`, …) berlaku untuk semua obyek; isi `obyek<i>_…` untuk membedakan, mis.
  `obyek3_pendekatan_penilaian` = `pendekatan pasar` untuk tanah kosong. WACC dan rekonsiliasi dihitung per obyek.

Batasan: footer bab obyek hanya memuat nomor halaman (tanpa huruf bab), dan nomor halaman berlanjut di antara bab
obyek. Teks masih **draf, perlu QC**. Contoh fiktif: sheet *Laporan hotel POJK multi* (2 hotel + 1 tanah kosong).

### Laporan mesin saja

Bila yang dinilai hanya mesin dan peralatan (dan/atau kendaraan), tanpa tanah dan bangunan, pilih *Jenis obyek* =
*Mesin & peralatan (tanpa tanah/bangunan)* di profil (`jenis_obyek` = `mesin`). Hasilnya:

- Judul sampul **LAPORAN PENILAIAN MESIN DAN PERALATAN**; baris Hal dan footer menjadi "Penilaian Mesin dan
  Peralatan yang Dikuasai oleh/Milik …". Surat, bab B, dan ringkasan menyebut "aset", bukan "properti".
- Ringkasan: baris *Penggunaan Tertinggi dan Terbaik* dan *Peruntukan Tata Kota* diganti **Premis Nilai**
  (`premis_mesin`: "terpasang dan digunakan di lokasi (in-use/in situ)" atau "dipindahkan dari lokasi
  (in-exchange/removal)"). Paragraf premis nilai juga muncul di surat dan bab B (`alasan_premis_mesin` opsional).
- Asumsi tentang tanah, tata kota, dan sertifikat diganti asumsi mesin: tanpa uji kinerja, kondisi saat inspeksi,
  identifikasi dari daftar aset, dokumen kepemilikan berupa faktur/daftar aset/BPKB.
- Bab D: prosedur BPB per m² bangunan hilang; yang tersisa modul *Penilaian Mesin dan Peralatan* (pendekatan biaya,
  atau pendekatan pasar bila `pendekatan_penilaian` tanpa kata "biaya") beserta indikasi nilai likuidasi.
- `komponen_biaya` otomatis dari komponen yang bernilai selain tanah (mis. "mesin dan peralatan").
- Formulir tidak memuat isian tanah, sertifikat, tata kota, dan bangunan. Standar laporan SPI, satu obyek.

Teks premis dan asumsi mesin masih **draf, perlu QC**. Pemeriksaan ② mengingatkan bila `jenis_obyek` = mesin tetapi
ada data tanah/bangunan, atau belum ada `rincian_peralatan`/`np_peralatan`. Contoh fiktif: sheet *Laporan mesin saja*.

### Laporan hotel

Untuk hotel (properti operasional), pilih *Jenis obyek* = *Hotel (properti operasional)* di profil
(`jenis_obyek` = `hotel`; standar SPI atau SPI + POJK). Bawaan pendekatan: pendekatan pendapatan (DCF) dan pendekatan
biaya. Hasilnya:

- Asumsi pokok tambahan: *Obyek Penilaian merupakan satu kesatuan usaha yang dikelola oleh manajemen yang kompeten.*
- Pendekatan pendapatan memakai narasi DCF hotel: pendapatan kamar (kamar terjual × ARR), F&B dan lain-lain sebagai
  % pendapatan kamar, beban departemental, beban operasional, biaya tetap (cadangan penggantian, PBB, asuransi,
  management fee), NOI, nilai kekal, dan indikasi nilai (`jumlah_kamar`, `arr_tahun1`, `okupansi_tahun1`, `persen_fnb`,
  `pv_noi`, `nilai_terminal`, `indikasi_pendapatan`, …). Tabel proyeksi tetap ditempel manual.
- Tingkat diskonto CAPM/WACC dihitung aplikasi dari `rf`, `rpm`, `beta_unlevered`, `bobot_utang` (atau
  `bobot_ekuitas`), `kd`, dan `rbds`: DER = Wd ÷ We, βL = βU × (1 + DER), ke = Rf + βL × RPm − RBDS,
  WACC = ke × We + kd × Wd, lalu `tingkat_diskonto` = WACC. Tanpa `rf` → paragraf `tingkat_diskonto` biasa.
  RBDS sengaja dikurangkan: RPm dari Damodaran sudah memuat risiko negara, jadi dikurangkan agar tidak dihitung ganda.
- Rekonsiliasi berbobot dihitung aplikasi dari `indikasi_pendapatan`, `indikasi_biaya` (dan `indikasi_pasar`) serta
  `bobot_*` (satu bobot boleh kosong = 100% − bobot lain): tabel Uraian/Indikasi/Bobot/Nilai Tertimbang dan
  kalimat nilai pasar. `np_*` diisi alokasi nilai hasil rekonsiliasi; pemeriksaan ② mengingatkan bila
  `nilai_pasar` berbeda > 1% dari hasil rekonsiliasi.
- Komponen baru: *Furniture, Fixture, dan Peralatan Hotel* (`rincian_ffe`, `np_ffe`) dan *Peralatan Kantor*
  (`rincian_peralatan_kantor`, `np_peralatan_kantor`), dinilai dengan metode indeks biaya; mesin disebut
  *Mesin-Mesin*. `komponen_biaya` hotel hanya bangunan/sarana (BPB per m²).
- Judul sampul: *LAPORAN PENILAIAN HOTEL* bila semua obyek hotel (`semua_hotel` otomatis "ya"; pada multi obyek
  tiap obyek punya `obyek<i>_jumlah_kamar` atau namanya memuat "hotel"). Bila ada obyek lain (mis. tanah kosong),
  judul tetap *LAPORAN PENILAIAN PROPERTI*. Baris *Hal* di surat dan footer ikut: *Penilaian Hotel Milik/yang
  Dikuasai oleh …* (frasa `frasa_hal_penilaian`/`frasa_judul_penilaian` bersyarat `semua_hotel`).
- Bab E: *Data Operasional Hotel* (`klasifikasi_hotel`, `operator_hotel`, `jumlah_kamar`, `tipe_kamar`,
  `fasilitas_hotel`, `tahun_operasi_hotel`), FF&E, dan peralatan kantor.

Teks hotel masih **draf, perlu QC**. Contoh fiktif: sheet *Laporan hotel* (SPI, jaminan) dan *Laporan hotel POJK*.
Untuk beberapa hotel dalam satu laporan POJK, lihat *POJK multi obyek (bab per obyek)*.

### Daftar dan baris baru dalam satu sel

Nilai yang ditulis beberapa baris di satu sel Excel (Alt+Enter):

- Bila placeholder berdiri sendiri di satu paragraf, misalnya paragraf
  bernomor `{{daftar_sertifikat}}`, paragraf itu digandakan: **satu baris jadi
  satu butir**, dan penomoran a., b., c. berlanjut.
- Bila placeholder berada di tengah kalimat, setiap baris menjadi pindah baris
  di paragraf yang sama.
- Karakter Tab di nilai menjadi tab Word. Contohnya `Utara⇥:⇥Jalan` di
  `{{batas_tanah}}` akan sejajar dengan tab stop paragrafnya.

### Template laporan lengkap POJK

Sekarang dipakai lewat template induk dengan `standar_laporan` = `SPI + POJK`; file
`pustaka/template/LP-POJK-Properti.docx` disimpan sebagai arsip (Nonaktif). Isinya: satu file laporan penilaian
properti untuk pasar modal (POJK 28/2021), dari sampul sampai lampiran:

- surat dan ruang lingkup penugasan (14 butir)
- pernyataan penilai dan halaman tanda tangan
- daftar isi, daftar istilah, dan resume
- bab A–E dan lampiran

Format yang sudah diatur:

- Kop surat ada di halaman pertama surat dan pernyataan.
- Nomor halaman romawi di bagian depan, `A.1`, `B.1`, dan seterusnya di tiap bab.
- Footer *Penilaian Properti Milik/Atas Nama {{pemilik_nama}}*.

Satu template dipakai untuk beberapa jenis penugasan:

| Data di lembar kerja | Bagian yang muncul |
|---|---|
| `pendekatan_penilaian` memuat "pasar" / "biaya" | uraian dan prosedur pendekatan tersebut (bab C dan D) |
| `luas_tanah` terisi | bab E Tanah (data tanah, site, tata kota, uji HBU) dan asumsi kondisi tanah |
| `tipe_bangunan` / `rincian_peralatan` terisi | bab E Bangunan / Mesin dan peralatan |
| `daftar_sertifikat` terisi | daftar sertifikat (a., b., …) dan luas total |
| `pengguna_nama` kosong | pengguna laporan = pemberi tugas |
| `kejadian_penting` kosong | kalimat baku "tidak terdapat kejadian penting" |
| `reviewer2_nama`, `reviewer3_nama`, `surveyor1_nama`, `surveyor2_nama` | blok tanda tangan masing-masing |

Contoh pengisian ada di `pustaka/template/Contoh lembar kerja LP-POJK.xlsx`,
dengan data fiktif:

- sheet *Laporan*: tanah dengan pendekatan pasar
- sheet *Laporan bangunan*: bangunan dan peralatan dengan pendekatan biaya

Kedua file bisa diunduh di **Pustaka template → Pilih template**. Ada bagian
yang tetap ditempel manual, yaitu tabel perhitungan, tabel peralatan, foto,
dan peta. Tempatnya ditandai kotak kuning *[Tempel … di sini]*. Tinjauan
ekonomi diambil dari `{{frasa_tinjauan_ekonomi}}` di `pustaka/frasa.xlsx`;
perbarui setiap bulan.

### Template laporan lengkap agunan (SPI)

`pustaka/template/LP-SPI-Agunan.docx` adalah laporan penilaian properti untuk
agunan/jaminan utang bank menurut KEPI & SPI. Isinya:

- surat dengan 12 butir ruang lingkup
- pernyataan penilai (10 butir) dan halaman tanda tangan
- asumsi-asumsi dan kondisi pembatas (13 butir)
- daftar isi dan resume dengan dua kolom (nilai pasar dan indikasi nilai likuidasi)
- bab A–E dan lampiran

| Data di lembar kerja | Akibatnya |
|---|---|
| `nilai_likuidasi` terisi | definisi, prosedur (waktu ekspos dan diskon), kotak kesimpulan kedua, dan kolom resume likuidasi muncul. Kosongkan untuk laporan nilai pasar saja. |
| `asumsi_khusus` terisi (satu butir per baris) | judul menjadi *Asumsi dan Asumsi Khusus*; `asumsi_khusus_ringkas` ditambahkan di kalimat kesimpulan |
| `pemilik_hubungan` = "yang dikuasai oleh" / "milik" | sampul, baris Hal, dan footer menyesuaikan (`frasa_judul_penilaian`) |
| `form_order_nomor` terisi | "form order No. … tanggal … dan" di surat |
| `pendekatan_penilaian` memuat "biaya" / "pasar" | uraian pendekatan, formula, dan prosedur. Tanpa kata "biaya" (mis. "pendekatan pasar") = uraian dan prosedur pendekatan pasar untuk tanah saja |
| `luas_tanah` terisi | bab E.1 Tanah dan "+ Nilai Pasar Tanah" di formula |
| `luas_bangunan` kosong | uji HBU tanah *as is* ("penggunaan tanah sebagai …") |
| `keterbatasan_inspeksi` terisi | menggantikan butir b Tingkat Kedalaman Investigasi |
| `bangunan1_nama` … `bangunan3_nama` | hingga 3 blok bangunan; baris spesifikasi yang kosong hilang |
| `sarana1_nama` … `sarana4_nama` | hingga 4 sarana pelengkap (luas atau panjang efektif) |
| `sertifikat` atau `daftar_sertifikat` | satu kalimat sertifikat, atau daftar a., b., … |
| `perhitungan_tata_kota` terisi | paragraf dan tempat tabel perhitungan sesuai tata kota |

Subbab bab E (E.1, E.2, …) dinomori otomatis. Jadi bila bagian bangunan
hilang, sarana pelengkap otomatis menjadi E.2.

Contoh pengisian ada di `pustaka/template/Contoh lembar kerja LP-SPI-Agunan.xlsx`,
dengan data fiktif:

- sheet *Laporan*: rumah tinggal dan kantor, dengan asumsi khusus
- sheet *Laporan gudang*: gudang dengan dua bangunan dan tiga sarana pelengkap

### Template laporan lengkap lelang (SPI)

`pustaka/template/LP-SPI-Lelang.docx` adalah laporan untuk properti eks debitur
yang dikuasai pemohon lelang (pemberi tugas sendiri). Susunannya sama dengan
template agunan dan semua syarat di tabel atas berlaku. Bedanya:

- istilahnya "nilai likuidasi (*liquidation value*)", bukan "indikasi nilai likuidasi"
- judul "Ruang Lingkup Penilaian"; resume dan daftar isi memakai jenis obyek
  ("Rumah Tinggal di …")
- uraian BPB metode meter persegi lengkap (4 butir *cut off date*) dan penyusutan
  metode *breakdown*

| Data di lembar kerja | Akibatnya |
|---|---|
| `debitur_nama` | baris EKS DEBITUR di sampul dan "(eks debitur atas nama …)" di surat |
| `kreditur_asal`, `sertifikat_atas_nama`, `bukti_kepemilikan` | kalimat baku "Sesuai informasi dari … sebagai pemohon lelang, … merupakan agunan dari utang … kepada … yang kemudian dibeli oleh …" |
| `keterangan_lelang` | teks bebas pengganti kalimat baku itu, mis. bila debitur maupun pemohon lelang bukan pemilik |

`pemilik_nama` otomatis sama dengan `klien_nama` bila dikosongkan (untuk
sampul, baris Hal, dan footer). Contoh fiktifnya ada di `Contoh lembar kerja LP-SPI-Lelang.xlsx`:
sheet *Laporan* (rumah tinggal), *Laporan tanah* (tanah saja, pendekatan pasar,
keterangan bebas), dan *Laporan hotel* (beberapa sertifikat, keterbatasan
inspeksi, sarana pelengkap).

### Template induk aset (properti & kapal; SPI dan SPI + POJK)

`pustaka/template/LP-Induk-Aset.docx` menggabungkan template agunan, lelang, kapal, dan POJK
menjadi **satu file**. Model laporannya dipilih dengan dua isian profil:

| `jenis_obyek` / `standar_laporan` | Hasilnya |
|---|---|
| `properti` (atau kosong) / `SPI` (atau kosong) | laporan properti SPI — diatur lagi oleh `tujuan_penugasan` di bawah |
| `mesin` / `SPI` | laporan mesin & peralatan saja, tanpa tanah/bangunan (lihat *Laporan mesin saja* di bawah) |
| `kapal` / `SPI` | sama persis dengan `LP-SPI-Kapal.docx` (lihat bagian kapal di bawah); `pemilik_nama` otomatis = `klien_nama` |
| `properti` / `SPI + POJK` | sama persis dengan `LP-POJK-Properti.docx` (pasar modal); resume tanpa kolom likuidasi |

Format POJK hanya untuk properti: pemeriksaan ② menandai kombinasi kapal/mesin + POJK. Pemisah
section yang hanya ada di salah satu model ikut dibuang bila tata letaknya sama dengan section
berikutnya, sehingga jumlah section dan penomoran halaman sama dengan template lama.

Laporan properti SPI diatur oleh tujuan penugasan:

| `tujuan_penugasan` | Hasilnya |
|---|---|
| `jaminan` atau kosong | sama persis dengan `LP-SPI-Agunan.docx`: "indikasi nilai likuidasi", Ruang Lingkup *Penugasan* |
| `lelang` | sama persis dengan `LP-SPI-Lelang.docx`: "nilai likuidasi", baris EKS DEBITUR, paragraf asal-usul agunan, uraian BPB lengkap, `pemilik_nama` otomatis = `klien_nama` |
| `pelaporan keuangan` | **nilai wajar**: setiap "nilai pasar" di laporan menjadi "nilai wajar" (*fair value*), dasar nilai memakai definisi PSAK 113 (dahulu PSAK 68); `hierarki_nilai_wajar` (mis. Level 2) opsional |
| `sewa` | **nilai sewa pasar** (*market rent*, draf perlu QC): "nilai pasar" menjadi "nilai sewa pasar", definisi nilai sewa pasar di Dasar Nilai, nilai ditulis dengan `periode_sewa` ("Rp … per tahun", terbilang "… RUPIAH PER TAHUN"), bab D mendapat PENENTUAN NILAI SEWA PASAR; tanpa nilai likuidasi |
| `transaksi` | teks jaminan tanpa nilai likuidasi (kosongkan `diskon_likuidasi`) |

Blok tambahan (tahap 2, **draf dari KEPI & SPI dan PSAK 113, perlu QC** sebelum dipakai untuk
laporan final):

| Data di lembar kerja | Akibatnya |
|---|---|
| `pendekatan_penilaian` memuat "pendapatan" | uraian Pendekatan Pendapatan (*Income Approach*) di surat, bab B, dan bab C; di bab D bagian PENILAIAN DENGAN PENDEKATAN PENDAPATAN (pendapatan kotor, kekosongan, biaya operasional, NOI, formula) |
| `metode_pendapatan` memuat "DCF"/"terdiskonto" | arus kas terdiskonto: `periode_proyeksi`, `tingkat_diskonto`, `tingkat_kapitalisasi_terminal`; selain itu kapitalisasi langsung dengan `tingkat_kapitalisasi` |
| `rekonsiliasi_bobot` (satu pendekatan per baris) | bagian REKONSILIASI NILAI + `alasan_rekonsiliasi` |
| `rincian_peralatan` | bab D: PENILAIAN MESIN DAN PERALATAN (pendekatan biaya, `umur_ekonomis_mesin`); bab E seperti sebelumnya |
| `metode_sewa` (tujuan sewa) | "perbandingan data sewa": nilai sewa dari data sewa pembanding, uraian pendekatan ikut menyebut nilai sewa pasar. Selain itu **tingkat pengembalian**: `nilai_properti` (opsional) × `tingkat_pengembalian_sewa` (+ `alasan_tingkat_pengembalian`); uraian pendekatan tetap menghitung nilai pasar properti. `uraian_sewa` opsional; `asumsi_sewa` kosong = kalimat baku persyaratan sewa. Isi `np_*` dengan nilai sewa per komponen |
| `rincian_kendaraan` (satu kendaraan per baris) + `np_kendaraan` | bab D: PENILAIAN KENDARAAN (pendekatan pasar); bab E: KENDARAAN; baris Kendaraan di resume |
| `rincian_tanaman` (satu jenis/blok per baris) + `np_tanaman` | bab D: PENILAIAN TANAMAN — bawaan pendekatan biaya (akumulasi biaya pembangunan tanaman, penyusutan tanaman menghasilkan terhadap `umur_ekonomis_tanaman`, `sumber_biaya_tanaman`); `metode_tanaman` memuat "pendapatan" → arus kas terdiskonto hasil produksi (`harga_komoditas`, `tingkat_diskonto_tanaman`). Bab E: TANAMAN (+ `keterangan_tanaman`); baris Tanaman di resume |

Tanpa nilai likuidasi, resume tidak lagi menampilkan kolom likuidasi berisi "-". Pemeriksaan ②
mengingatkan bila `tujuan_penugasan` tidak dikenal, bila pelaporan keuangan atau sewa masih memuat nilai
likuidasi, bila tujuan sewa tanpa `periode_sewa` atau tanpa `tingkat_pengembalian_sewa`, atau bila pendekatan pendapatan dipakai tanpa tingkat kapitalisasi/diskonto.

Opsi mata uang dari template kapal ikut dibawa: isi `nilai_pasar_usd` (+ `kurs_usd`) untuk
laporan dalam **US$ dengan padanan Rupiah**. Kotak kesimpulan menjadi US$ + terbilang,
lalu "setara dengan Rp …"; opini nilai di ringkasan dan paragraf penilaian bab D menyebut
keduanya; resume mendapat baris *Setara dalam US$*. Nilai Rupiah tetap dihitung dari
`np_*`. Pemeriksaan ② menandai bila `nilai_pasar_usd × kurs_usd` selisih lebih dari 1%
dari nilai pasar Rupiah.

Untuk semua sheet contoh lama (agunan, lelang, kapal, POJK), teks hasil induk diuji sama persis
dengan template lamanya, termasuk jumlah section (`tests/test_template_induk.py`). Karena itu
`LP-SPI-Agunan.docx`, `LP-SPI-Lelang.docx`, `LP-SPI-Kapal.docx`, dan `LP-POJK-Properti.docx`
berstatus **Nonaktif** di katalog: tidak muncul di daftar pustaka
maupun pemilihan template per profil, tetapi filenya tetap disimpan sebagai arsip dan
pembanding tes. Contoh fiktifnya ada di
`Contoh lembar kerja LP-Induk-Aset.xlsx`, dengan sheet *Laporan*, *Laporan gudang*,
*Laporan lelang*, *Laporan lelang tanah*, *Laporan US$*, *Laporan nilai wajar*, *Laporan
pendapatan* (tiga pendekatan, DCF, rekonsiliasi), *Laporan mesin kendaraan*, *Laporan mesin saja*, *Laporan sewa*, *Laporan tanaman*, *Laporan multi obyek*, *Laporan POJK*,
*Laporan POJK bangunan*, *Laporan hotel POJK*, *Laporan hotel POJK multi*, *Laporan kapal*, dan *Laporan kapal tug boat*.

### Template laporan lengkap kapal (SPI, penjaminan)

Sekarang dipakai lewat template induk dengan `jenis_obyek` = `kapal`; file
`pustaka/template/LP-SPI-Kapal.docx` disimpan sebagai arsip (Nonaktif). Isinya: laporan penilaian **satu kapal** sebagai
jaminan bank: nilai pasar dan indikasi nilai likuidasi dengan pendekatan pasar
(data pembanding kapal). Susunannya: sampul "Laporan Penilaian Aset (Kapal …) Milik/Atas
Nama …", surat, pernyataan penilai, asumsi dan kondisi pembatas, daftar isi, resume,
bab A–E, dan lampiran foto. Data kapal ada di kelompok *Kapal* di kamus (`kapal_nama`,
`kapal_tipe`, `kapal_nomor_imo`, `kapal_loa`, `kapal_dwt`, `kapal_gt`, …).

| Data di lembar kerja | Akibatnya |
|---|---|
| `nilai_pasar_usd` (+ `kurs_usd`) | laporan dalam **US$** dengan padanan Rupiah: kotak nilai US$ + terbilang "… DOLLAR AMERIKA SERIKAT", lalu "setara dengan Rp …"; resume empat kolom (US$ dan Rp .000) |
| `nilai_pasar_usd` kosong, `nilai_pasar` diisi | laporan dalam Rupiah saja |
| `diskon_likuidasi` (atau `nilai_likuidasi`) | indikasi nilai likuidasi; kosong = nilai pasar saja |
| `kapal_nama_eks` | "(eks …)" di surat dan judul bab E.3 |
| `grosse_akta_nomor`, `grosse_akta_tanggal` | kalimat kepemilikan "sebagaimana tercantum dalam grosse akta No. …" |
| `daftar_sertifikat_kapal` | bab E.2 sertifikat *statutory* dan klasifikasi (satu baris = satu butir) |
| `kapal_nomor_imo`, `kapal_dwt`, `kapal_call_sign`, `kapal_kecepatan`, … | baris identifikasi dan bagian kalimat spesifikasi; hilang bila kosong (mis. *tug boat* tanpa IMO/DWT) |
| `kapal_mesin_uraian`, `kapal_navigasi`, `kapal_keselamatan`, `kapal_bongkar_muat`, `kapal_perlengkapan_lain` | butir uraian kapal di bab E.3, dinomori otomatis |

Tabel perhitungan pendekatan pasar dan foto ditempel sendiri di Word pada tanda
kuning. Contoh fiktifnya ada di `Contoh lembar kerja LP-SPI-Kapal.xlsx`: sheet *Laporan*
(*bulk carrier*, US$) dan *Laporan tug boat* (Rupiah, tanpa IMO/DWT dan sertifikat).

### Data yang dihitung otomatis

Angka dan data turunan tidak perlu diketik dua kali. Bila kuncinya dipakai
template tetapi kosong di lembar kerja, nilainya dihitung dari data dasar.
Isian sendiri selalu diutamakan. Di Kelengkapan Data, sumbernya tertulis
*Otomatis — …*.

| Kunci | Dihitung dari |
|---|---|
| `nilai_pasar` | `np_tanah` + `np_bangunan` + `np_sarana` + `np_peralatan` (Rupiah penuh) |
| `nilai_likuidasi` | jumlah `nl_*`. Bila `nl_*` kosong, dipakai nilai pasar × (1 − `diskon_likuidasi`) |
| `nilai_pasar_ribuan`, `nilai_likuidasi_ribuan` | nilai ÷ 1.000 |
| `rincian_nilai` | komponen `np_*`/`nl_*`. SPI: `1.⇥Tanah (72,00 m²)⇥68.040⇥44.226`, atau `-` di depan bila hanya satu komponen. POJK: `Tanah⇥123.456.000` |
| `jumlah_sertifikat` | jumlah baris `daftar_sertifikat` (atau 1 bila hanya `sertifikat`) |
| `jumlah_bidang` | `jumlah_sertifikat` |
| `tanggal_inspeksi` | `tanggal_penilaian` |
| `pemilik_nama` (lelang, kapal) | `klien_nama` |
| `nilai_likuidasi_usd` | `nilai_pasar_usd` × (1 − `diskon_likuidasi`) |
| `nilai_pasar`, `nilai_likuidasi` (laporan US$) | nilai US$ × `kurs_usd` |
| `nilai_pasar_usd_resume`, `nilai_likuidasi_usd_resume` | nilai US$ dengan titik ribuan (resume) |

Tab tidak bisa diketik di sel Excel, jadi ada dua cara singkat:

- `batas_tanah`: tulis `Sebelah utara : Rumah`, satu baris per arah.
- `rincian_nilai` yang ditulis sendiri: pisahkan kolom dengan `|`.

Keduanya diubah menjadi kolom bertab secara otomatis.

### Pemeriksaan isian

Di langkah ② Periksa, lembar kerja diperiksa tanpa AI:

- **Data contoh tertinggal.** Nilai yang memuat kata "Contoh" ditandai merah.
  Nilai yang sama persis dengan file *Contoh lembar kerja* (nomor laporan,
  tanggal, nama penilai, luas, nilai, dan sebagainya) ditandai kuning.
- **Isian yang mengatur isi laporan.** Yang diperiksa:
  - `pendekatan_penilaian` tanpa kata "biaya" atau "pasar"
  - data bangunan ada, tetapi pendekatannya tanpa "biaya"
  - `bangunan1_nama` terisi, tetapi `luas_bangunan` kosong
  - `pemilik_hubungan` selain "yang dikuasai oleh" atau "milik"
  - kondisi bangunan atau sarana di luar Sangat baik, Baik, Cukup, Sedang, Buruk, Sangat buruk
  - `diskon_likuidasi` yang diubah Excel menjadi pecahan (0,35)
- **Angka yang tidak cocok.** Yang dibandingkan:
  - `*_ribuan` dengan nilainya
  - jumlah kolom `rincian_nilai` dengan nilai pasar dan nilai likuidasi
  - jumlah `np_*` dengan `nilai_pasar`
- **Penulisan.**
  - Nilai yang diakhiri titik, padahal di template placeholdernya sudah diikuti titik. Hasilnya akan "..".
  - Nomor sertifikat kurang dari 5 digit, karena angka nol di depan mungkin terhapus oleh Excel.

**Bagian laporan** menampilkan bagian penting yang muncul dan yang tidak
muncul, misalnya nilai likuidasi, pendekatan biaya, bangunan, sarana, asumsi
khusus, dan eks debitur. Bagian yang tidak muncul harus dikonfirmasi lewat
centang. Selama konfirmasi itu belum dicentang, atau masih ada data contoh dan
angka yang tidak cocok, langkah ④ Unduh meminta konfirmasi *Saya sudah
memeriksa dan tetap ingin mengunduh*.

Template berplaceholder, misalnya template pustaka POJK, agunan, dan lelang,
tidak bisa dipakai di Laporan otomatis. Halaman itu hanya mengganti data
objek di laporan lama, jadi penanda `{{#jika}}`, placeholder, dan frasa akan
tertinggal. Bila template yang di-upload memuat 3 placeholder atau lebih,
analisis dihentikan dan muncul tautan ke **Siapkan lembar kerja**.

## Siapkan lembar kerja

Halaman ini dipakai sebelum Mode placeholder.

1. **Pilih template** dari pustaka, atau upload template sendiri.
   Bila template punya bagian yang diatur profil, muncul **Profil laporan**:
   jenis obyek (properti atau kapal), standar laporan (SPI atau SPI + POJK; kapal selalu
   SPI, dan untuk kapal pilihan bangunan/sarana/mesin/kendaraan disembunyikan), tujuan penugasan (jaminan, lelang, pelaporan keuangan, sewa, transaksi), mata uang
   (Rupiah atau US$ + padanan Rupiah), dengan/tanpa nilai likuidasi (bawaannya ikut
   tujuan), pendekatan penilaian (termasuk pendapatan), jumlah obyek (≥ 2 = laporan multi obyek), jumlah
   bangunan, jumlah sarana pelengkap, serta ada/tidaknya tanaman, mesin, dan kendaraan. Bagian yang tidak dipilih
   langsung dibuang, jadi formulir hanya memuat data untuk bagian yang aktif
   (mis. tujuan jaminan: `debitur_nama` dan `kreditur_asal` tidak muncul).
   Jenis obyek, standar, tujuan, dan pendekatan ikut tertulis terisi di formulir. Syarat lain (luas
   tanah, sertifikat, data opsional) tetap bersyarat seperti biasa.
2. **Unduh formulir kosong.** Aplikasi membaca template, lalu membuat
   lembar kerja yang hanya berisi data yang dibutuhkan template itu:
   - kolom Label, Kelompok, Status, Contoh isian, dan Petunjuk
   - status *Wajib* (selalu muncul), *Penentu bagian* (isinya mengatur bagian
     laporan), *Opsional* (hanya di bagian bersyarat), *Otomatis bila
     kosong*, dan *Boleh kosong (dropdown)* (klien dan tim penilai)
   - dropdown untuk pendekatan penilaian, hubungan pemilik, dan kondisi
     bangunan atau sarana; teks lain tetap boleh diketik
   - kolom Nilai berformat Teks, agar Excel tidak mengubah `00382` atau `35%`
   - contoh fiktif di kolom terpisah, jadi kolom Nilai mulai kosong
   - angka turunan (ribuan, `rincian_nilai`) tidak ada di formulir; yang diisi
     cukup `np_*`/`nl_*` per komponen

   Sheet *Laporan* tetap berbentuk key | nilai, jadi formulir yang sudah diisi
   langsung bisa di-upload di Mode placeholder.
3. **Isi otomatis dengan Claude (opsional, butuh API key).** Upload:
   - proposal atau surat penugasan (.pdf / .docx)
   - lembar kerja penilaian (.xlsx)
   - dokumen data: sertifikat, IMB/PBG, PBB, KRK, atau foto dokumen
     (.pdf / .docx / .jpg / .png)

   Claude mengisi setiap isian beserta sumber, lokasi (halaman atau sel), dan
   tingkat keyakinan. Data yang tidak ada di dokumen dibiarkan kosong. Angka
   yang diambil dari satu sel lembar kerja dicek ulang terhadap isi sel itu;
   bila berbeda, isi sel yang dipakai.

   **Lembar kerja besar** (mis. lembar kerja mesin sampai 10 MB, puluhan ribu
   baris) tidak dikirim mentah. Sheet pendek (rekap, tanah, bangunan) dikirim
   utuh; sheet panjang (daftar mesin, proyeksi) diringkas: judul kolom, 30
   baris awal, 10 baris akhir, semua baris total/jumlah/subtotal/rekap, dan
   statistik tiap kolom untuk baris lainnya (banyak isian, jumlah, min, maks,
   nilai terbanyak — mis. kondisi "Baik" 35.017×), dihitung aplikasi dari semua
   sel. Satu permintaan dijaga di bawah batas Claude (1 juta token); halaman
   menampilkan perkiraan ukuran tiap file. Batas 30 MB hanya untuk
   PDF/gambar/Word. Agar hasil paling tepat, pastikan nilai akhir (total nilai
   pasar/likuidasi per kelompok) ada di sheet rekap atau di baris total.

   Hasilnya ditampilkan dalam tabel yang bisa dikoreksi, dengan filter *Perlu
   dicek* (keyakinan sedang/rendah, ada catatan, atau isian wajib yang belum
   ditemukan). Setelah itu, pilih salah satu:
   - **Unduh lembar kerja terisi** — kolom Sumber, Lokasi, dan Keyakinan ikut
     tersimpan, dan sel berkeyakinan rendah atau sedang diberi warna.
   - **Lanjut ke Mode placeholder** — lembar kerja dan template pustaka yang
     sama langsung dipakai, tanpa upload ulang.

Pengisian berjalan di server seperti Laporan otomatis: aman ditinggal, dan
upload ulang file yang sama memuat hasil sebelumnya tanpa biaya.

## Mode placeholder (halaman kedua)

Alur sebelumnya, untuk template berisi placeholder `{{...}}`: Upload →
Periksa → Sesuaikan dengan AI → Unduh. Penjelasan di bawah berlaku untuk
halaman ini.

**Template laporan** bisa diambil dengan dua cara:

- **Dari pustaka** — pilih template baku yang tersimpan di `pustaka/template/`
  (mis. *Laporan lengkap (agunan) — LP-SPI-Agunan.docx*); tidak perlu upload.
  Labelnya diambil dari kolom *Bagian* di katalog. Tombol unduh contoh lembar
  kerja pasangannya (`Contoh lembar kerja <awalan nama template>.xlsx`) muncul
  di bawah pilihan. Template baru cukup ditambahkan ke folder itu di repo.
- **Upload sendiri** — template .docx milik Anda (hanya untuk sesi ini).

## Sumber data: dua cara

### 1. Baca langsung dari lembar kerja (tanpa sheet Laporan)

Upload lembar kerja penilaian apa adanya. Untuk setiap placeholder di template,
Claude mencarikan sel yang tepat di sheet mana pun — misalnya `{{alamat_objek}}`
→ `LK Tanah!C5` — dengan memahami nama placeholder dan kalimat tempat ia dipakai.

- Klik **Petakan … data dengan AI**. Nilai selalu **dibaca dari sel**, bukan
  ditulis ulang oleh AI, jadi angka tidak mungkin dikarang.
- Hasil pemetaan tampil di tabel **Pemetaan data → sel lembar kerja**: kolom
  *Sel* bisa dikoreksi (`Nama Sheet!C5`, beberapa sel dipisah `;` dan
  digabung dengan *Pemisah*). Hapus baris agar dipetakan ulang.
- Pemetaan berkeyakinan rendah, sel kosong, atau data yang tidak ditemukan
  ditandai ⚠️ di Kelengkapan Data.
- **Simpan pemetaan (.json)** lalu upload di **Pengaturan → Pemetaan
  tersimpan** untuk laporan berikutnya dengan format lembar kerja yang sama:
  langsung terisi, tanpa AI dan tanpa biaya. Hanya placeholder baru yang
  perlu dipetakan AI.
- Angka mengikuti format sel di Excel: `#,##0` → `1.250.000.000`, persen →
  `12,5%`, tanggal → `1 Oktober 2026`.
- Nilai rumus dibaca dari hasil terakhir yang disimpan Excel — buka dan simpan
  file di Excel sebelum di-upload.
- Beri placeholder nama yang menjelaskan isinya (`{{luas_tanah}}`,
  `{{nilai_pasar}}`), agar AI memetakannya dengan tepat.

### 2. Sheet berisi key | nilai (cara lama)

Dipilih otomatis bila file punya sheet bernama `Laporan`. Data dibaca dari dua
kolom pertama sheet yang dipilih:

| A (key)        | B (nilai)        |
|----------------|------------------|
| `nama_debitur` | PT ABC           |
| `tgl_laporan`  | 28/04/2026       |
| `NP_nominal`   | 200000000        |

- Baris kop/judul di atas tabel dilewati otomatis — aplikasi mencari baris
  pertama yang key-nya dipakai di template. Bisa diatur manual di
  **Pengaturan → Lewati baris pertama**.
- Tanggal ditulis `28 April 2026`, bilangan bulat tanpa `.0`, desimal memakai
  koma (`0,25`). Persentase yang tersimpan sebagai angka (`0.25`) tampil
  `0,25`; tulis sebagai teks di Excel bila ingin `25%`.
- **Sheet tabel** untuk blok berulang: sheet bernama sama dengan awalannya
  (`Bangunan`, `Sarana`). Baris pertama berisi nama kolom (`nama`, `konstruksi`,
  `luas`, … atau lengkap `bangunan_nama`), lalu satu baris per bangunan. Baris
  ke-2 kolom `nama` menjadi `bangunan1_nama`, dan seterusnya; baris kosong
  dilewati. Kunci yang juga ditulis di sheet utama tetap diutamakan.
  Laporan multi obyek: sheet `Obyek` berisi satu baris per obyek (`obyek1_alamat`, …), dan sheet
  `Bangunan`/`Sarana` boleh diberi kolom `obyek` (nomor obyek) → `obyek1_bangunan1_nama`,
  `obyek1_bangunan2_nama`, `obyek2_bangunan1_nama`, … Sheet tabel dibaca untuk seluruh file, jadi gunakan di
  lembar kerja untuk satu laporan saja.

## Placeholder di template Word

Tulis placeholder sebagai `{{nama}}`. Placeholder boleh berada di body,
tabel, header, footer, atau hyperlink, dan formatnya (tebal, miring, font)
tetap terjaga.

Untuk nominal, tambahkan akhiran agar terbilang dibuat otomatis
(akhiran tidak peka huruf besar/kecil):

| Placeholder                       | Hasil                   |
|-----------------------------------|-------------------------|
| `{{NP_nominal}}`                  | 200.000.000,00          |
| `{{NP_nominal_FORMAT}}`           | Rp 200.000.000,00       |
| `{{NP_nominal_TERBILANG}}`        | DUA RATUS JUTA RUPIAH   |
| `{{NP_nominal_TERBILANG_TITLE}}`  | Dua Ratus Juta Rupiah   |

Akhiran `_kalimat_cap` (KAPITAL) dan `_kalimat` (Judul) juga dikenali. Angka
sumbernya dicari dari key dasar atau variannya — `NP`, `NP_nominal`,
`NP_nilai`, `NP_angka` — jadi `{{NP_kalimat_cap}}` otomatis berisi terbilang
dari `{{NP_nominal}}`. Terbilang **selalu dihitung dari angka**; teks terbilang
di Excel (sering rusak, mis. `#NAME?` dari rumus/makro) tidak dipakai.

Key yang berakhiran `_usd` memakai Dollar AS: `{{nilai_pasar_usd_format}}` → `US$ 9.800.000,00`,
`{{nilai_pasar_usd_kalimat_cap}}` → `SEMBILAN JUTA DELAPAN RATUS RIBU DOLLAR AMERIKA SERIKAT`.

Key sumber (`{{NP_nominal}}`) diformat ribuan hanya bila salah satu akhiran
dipakai. Sel berisi error Excel (`#NAME?`, `#REF!`, …) atau isian sementara
`xxx` dianggap kosong: placeholdernya dibiarkan apa adanya dan diperingatkan,
bukan diisi teks kosong. Bila Excel sudah punya baris dengan nama turunan tersebut, nilai
Excel yang dipakai.

## Pengaturan lain

- **Nama file hasil** — pola dengan key Excel, misalnya
  `LP_{{nama_debitur}}_{{tgl_laporan}}`. `{{nama_file}}` = nama template.
- **Find & Replace** — ganti kata langsung di dokumen tanpa placeholder.
  Diterapkan setelah placeholder diisi.

### Review dengan Claude AI (opsional)

Isi API key di Pengaturan, atau simpan agar tidak perlu diisi ulang di
`.streamlit/secrets.toml` (sudah di-`.gitignore`):

```toml
ANTHROPIC_API_KEY = "sk-ant-..."
```

Variabel lingkungan `ANTHROPIC_API_KEY` juga dibaca. Di Streamlit Community
Cloud, isi lewat **App settings → Secrets**.

### Sesuaikan dengan AI (tanpa placeholder)

Upload dokumen sumber — PDF (sertifikat, IMB/PBG, dsb.) dan Excel (lembar
kerja penilaian) — lalu klik **Cari ketidaksesuaian**. Claude membaca sumber
dan laporan yang sudah terisi, lalu mengusulkan penggantian kalimat yang
bertentangan dengan sumber (nomor sertifikat, luas, pemegang hak, alamat,
tanggal, nilai beserta terbilangnya, dll.).

- Setiap usulan menyebut **sumber** (file + halaman / sheet + sel) dan
  **kutipan** teksnya, agar mudah dicocokkan.
- Tidak ada yang berubah sebelum disetujui: hapus centang untuk menolak, atau
  ubah kolom *Usulan baru*. Usulan yang dicentang langsung dipakai di file
  unduhan dan dokumennya diperiksa ulang.
- Hanya teks yang diganti yang berubah — format huruf di sekitarnya tetap.
- Memakai model `claude-opus-5-5` (`report_maker/penyesuaian.py`,
  `MODEL_PENYESUAIAN`). Perkiraan biaya kasar US$0,30–0,60 per laporan;
  analisis ulang dengan sumber yang sama lebih murah karena sumber di-cache.
- Total PDF maksimal 30 MB per analisis. Nilai rumus Excel dibaca dari hasil
  terakhir yang disimpan Excel — simpan file di Excel sebelum di-upload.
- Isi dokumen sumber dikirim ke API Anthropic; pastikan sesuai kebijakan
  kerahasiaan data klien.

### Ekspor PDF

Butuh LibreOffice di server. `packages.txt` sudah berisi paket yang
diperlukan (dipasang otomatis oleh Streamlit Community Cloud dan devcontainer):
LibreOffice Writer serta font Liberation dan Carlito yang ukurannya setara
Arial/Times New Roman/Calibri, agar tata letak PDF sama dengan Word.
Hapus `packages.txt` bila PDF tidak diperlukan — instalasinya cukup besar.

## Struktur kode

```
CreateLP5.py               titik masuk: header, navigasi halaman
halaman/otomatis.py        halaman Laporan otomatis (tanpa placeholder)
halaman/lembar.py          halaman Siapkan lembar kerja (formulir & isi dengan Claude)
halaman/placeholder.py     halaman Mode placeholder (alur lama)
report_maker/
  terbilang.py             terbilang, format angka/tanggal, placeholder turunan
  docx_engine.py           pengisian placeholder & Find & Replace di .docx
  checks.py                kelengkapan data, nominal vs terbilang, deteksi baris awal
  ai.py                    review dokumen dengan Claude
  penyesuaian.py           usulan perubahan kalimat dari dokumen sumber (PDF/Excel)
  lembar_kerja.py          baca sel lembar kerja & pemetaan placeholder → sel
  analisis.py              analisis template + sumber, cek konsistensi antarsumber
  pekerjaan.py             analisis di latar belakang + simpan hasil ke disk
  preview.py               gambar halaman dari PDF & daftar perubahan teks
  pemeriksaan.py           pemeriksaan lembar kerja & logika nilai (tanpa AI)
  katalog.py               kamus data baku, katalog & pemilihan template (Fase 1)
  klien.py                 daftar proposal → master klien
  tim.py                   master tim penilai & peran
  frasa.py                 pustaka frasa baku bersyarat
  kondisi.py               bagian bersyarat {{#jika …}} di template
  isian.py                 data turunan otomatis, pemeriksaan isian, ringkasan bagian laporan
  formulir.py              formulir lembar kerja per template (label, status, dropdown)
  isi_ai.py                isi formulir dengan Claude dari proposal, lembar kerja, dan dokumen data
  pdf.py                   konversi .docx → PDF lewat LibreOffice
pustaka/                   kamus_data.xlsx, katalog_template.xlsx, frasa.xlsx (contoh)
halaman/pustaka.py         halaman Pustaka template
halaman/komponen_*.py      komponen bersama: klien, tim, frasa
assets/logo_srr.png        logo di header dan ikon tab
.streamlit/config.toml     tema warna SRR
tests/                     unit test (pytest)
```

## Tes

```bash
pip install -r requirements-dev.txt
pytest
```

## Catatan devcontainer

`.devcontainer` menjalankan Streamlit dengan `--server.enableCORS false
--server.enableXsrfProtection false`. Ini bawaan template Codespaces dari
Streamlit dan diperlukan agar upload file berjalan lewat port-forward
Codespaces; jangan pakai flag ini saat deploy di server publik.
