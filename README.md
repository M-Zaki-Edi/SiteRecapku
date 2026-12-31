# SiteRecapku
[![Live Demo](https://img.shields.io/badge/Live%20Demo-Vercel-b4f700?style=for-the-badge&logo=vercel&logoColor=black)](https://site-recapku.vercel.app/)
<img width="800" height="4802" alt="site-recapku vercel app_" src="https://github.com/user-attachments/assets/1a20a02c-7dca-4bad-9639-462f63d830c4" />
<img width="687" height="892" alt="image" src="https://github.com/user-attachments/assets/2e5576d5-5be1-4090-9735-63d28f679859" />


Aplikasi web berbasis **Next.js** dan **TypeScript** untuk mempercepat penyusunan laporan Excel audit site telekomunikasi. Cukup unggah folder foto lapangan, tempel pesan ringkasan WhatsApp dari rigger (atau isi manual), tinjau pemetaan foto pada *staging board*, lalu unduh file `.xlsx` dengan rumus bawaan template tetap utuh.

## Masalah yang Diselesaikan

Rekap laporan audit site secara manual biasanya memakan waktu karena harus:
- Memilah puluhan hingga ratusan foto dari folder lapangan yang penamaannya beragam.
- Memasukkan foto satu per satu ke banyak tab Excel (seperti tab ringkasan, panorama, dan tab per band frekuensi) tanpa merusak rumus atau layout template.
- Memperbaiki foto yang miring akibat metadata EXIF smartphone saat disisipkan ke Excel.

**SiteRecapku** mengotomatisasi alur tersebut langsung di browser sehingga proses pelabelan ulang, pengecekan slot, rotasi gambar, hingga ekspor Excel bisa selesai dalam satu halaman.

## Fitur Utama

- **Auto-Parse Pesan WhatsApp & Form 17 Field**
  - Mengubah teks laporan lapangan dari WA menjadi form terstruktur: `Site ID`, `Visit Date`, `Site Name`, `Rigger Name`, `RNO PIC`, `Latitude`, `Longitude`, `Type Ant`, `Activity`, `H Tower`, `H Ant`, `Azimuth Before/After`, `MT Before/After`, dan `ET Before/After`.
  - Menampilkan peringatan jika terdapat perubahan azimuth (`AZM berubah!`), catatan hasil parse, serta daftar baris yang belum terbaca.
- **Pemindaian & Validasi Template `.xlsx`**
  - Membaca daftar sheet dan slot gambar template melalui endpoint `/api/scan-template`.
  - Memvalidasi kompatibilitas struktur template (`TRACKER`, `PANORAMA`, `BAND`, `EHS`, `OTHER`) dan memberi peringatan jika tab `Tracker Audit` dihapus saat tab band masih aktif (berisiko memunculkan `#REF!`).
  - Mendukung pemilihan sheet yang ingin dipertahankan atau dihapus saat proses ekspor.
- **Pembacaan Folder Foto & Tokenisasi Otomatis**
  - Mendukung pemilihan folder secara rekursif untuk file `.jpg`, `.jpeg`, dan `.png` (format lain seperti `.webp`, `.heic`, `.heif`, `.bmp`, `.gif` dilewati otomatis).
  - Mengelompokkan path foto secara otomatis berdasarkan kategori, fase (`BEFORE`, `AFTER`, `GENERAL`, `JUSTIFIKASI`), sektor, band, dan sudut panorama.
  - Mengenali folder `cico/`, `ehs/`, `k3/`, atau `safety/` sebagai kategori `EHS`, serta mengabaikan foto berlabel skip/duplikat/reject.
- **Staging Board, Multi-Kategori & Multi-Pilih RRU**
  - **RRU Multi-Pilih:** Satu foto RRU dapat diarahkan ke beberapa sektor dan beberapa sheet/band sekaligus.
  - **Perlu Label / Edit:** Satu foto bisa diberi lebih dari satu kategori sekaligus (misalnya `ETILT` + `BOTTOM_ANT`), dilengkapi pilihan sudut `PANORAMIC` (0°–330°).
  - **Slot Terpasang:** Tabel pemetaan slot ke file foto lengkap dengan modal edit cepat.
  - **Justifikasi & Diabaikan:** Daftar terpisah untuk foto tambahan/justifikasi dan foto yang dilewati otomatis.
  - **Lightbox Zoom:** Pratinjau foto penuh dengan zoom hingga 4× (`+`, `-`, `0`, klik ganda, atau `Esc`) untuk mempermudah pembacaan label kecil pada perangkat.
- **Koreksi Orientasi EXIF Otomatis & Putar Manual**
  - Membaca tag EXIF Orientation (`0x0112`) langsung dari header JPEG menggunakan `DataView` dan menulis ulang piksel melalui HTML5 Canvas (dengan pengaman *double-rotation* berbasis dimensi `SOF0`/`SOF1`/`SOF2`).
  - Menyediakan tombol putar manual 90° per foto sebelum diekspor.
- **Ekspor Excel Tanpa Merusak Rumus**
  - Menyisipkan gambar ter-normalisasi dan informasi site langsung ke template `.xlsx`.
  - Opsi *reuse* foto `Before → After` hanya ketika nilai azimuth sama.
  - Opsi penutupan slot kosong dengan gambar placeholder kotak `X` (PNG).
  - Opsi membagikan foto RRU tanpa label band ke semua tab band aktif.
  - Opsi memakai foto dari folder justifikasi untuk mengisi slot `After` yang kosong.
  - Membersihkan media dan relasi lama yang tidak lagi terpakai saat ekspor.

## Tech Stack

- **Framework:** Next.js (App Router) & React
- **Bahasa:** TypeScript
- **Styling:** Tailwind CSS (tampilan neo-brutalist)
- **Pemrosesan Gambar di Browser:** HTML5 Canvas API, `createImageBitmap`, `DataView` / `ArrayBuffer`
- **API Routes (Next.js):** Pemindaian template Excel & penyajian template default lokal

## Struktur Proyek

```text
SiteRecapku/
├── src/
│   ├── app/
│   │   ├── api/
│   │   │   ├── default-template/route.ts   # Menyajikan sample.xlsx lokal jika tersedia
│   │   │   └── scan-template/route.ts      # Memindai struktur tab & slot template .xlsx
│   │   ├── globals.css
│   │   ├── layout.tsx
│   │   └── page.tsx                        # UI utama, staging board, EXIF fix & export
│   ├── config/
│   │   └── rules.config.json               # Konfigurasi aturan pengenalan/mapping
│   ├── lib/
│   │   ├── excelInjector.ts                # Injeksi foto, placeholder PNG, & info site ke Excel
│   │   ├── excelReader.ts                  # Utilitas pembacaan file Excel
│   │   ├── pathTokenizer.ts                # Ekstraksi metadata dari path/nama file foto
│   │   ├── photoMapper.ts                  # Pencocokan foto ke slot template
│   │   ├── siteInfoParser.ts               # Parser pesan ringkasan WA
│   │   └── templateScanner.ts              # Scanner sheet & slot gambar pada template
│   └── types/
│       └── site.ts                         # Definisi tipe TypeScript
├── test-excel.ts
├── test-export.ts
├── test-parser.ts
├── test-slots.ts
└── test-tokenizer.ts
```

## Cara Menjalankan di Lokal

1. **Clone repository dan masuk ke foldernya**
   ```bash
   git clone [https://github.com/M-Zaki-Edi/SiteRecapku.git](https://github.com/M-Zaki-Edi/SiteRecapku.git)
   cd SiteRecapku
   ```

2. **Install dependencies**
   ```bash
   npm install
   ```

3. **Jalankan server pengembangan**
   ```bash
   npm run dev
   ```

4. **Buka di browser**
   Akses `http://localhost:3000`.

## Catatan Template Excel (`sample.xlsx`)

File template default **`sample.xlsx`** sengaja tidak disertakan di repository ini (dikecualikan lewat `.gitignore`) karena ukuran file yang besar serta potensi memuat data atau foto lapangan.

Saat menjalankan aplikasi di lokal, kamu dapat:
- Mengunggah file template `.xlsx` sendiri melalui tombol **Pilih file template (.xlsx)** di halaman aplikasi, atau
- Menempatkan file template default bernama `sample.xlsx` di root folder proyek agar termuat otomatis melalui `/api/default-template`.

## Contoh Format Input WA (Dummy)

```text
RIGGERNAME : Tim A
VISIT DATE : 01/01/2026
SITE ID : SITE-001
SITE NAME : CONTOH SITE
LONGLAT : -6.0000,106.0000
RNO PIC : PIC A
Activity : SITE AUDIT
TYPE ANT : PANEL
H TOWER : 50M
H ANT : 42m
AZM : 0/120/240 --> 0/120/240
MT : 0/0/0
ET : RET
```

## Alur Penggunaan Singkat

1. Tempel teks WA lalu klik **Isi Otomatis ke Form**, atau pilih **Input Manual** untuk mengisi 17 field site.
2. Gunakan template default lokal atau pilih file template `.xlsx` secara manual.
3. Pilih folder foto audit site.
4. Atur sheet yang ingin dipertahankan atau dihapus saat ekspor.
5. Periksa hasil di **Preview & Staging Board** (tab RRU Multi-Pilih, Perlu Label / Edit, Slot Terpasang, serta Justifikasi & Diabaikan), lalu putar foto bila perlu.
6. Klik **Generate & Download Excel (.xlsx)**.

## Rencana Pengembangan

- Menambahkan dukungan *auto-parse* teks WA untuk field `MT After` dan `ET After` (saat ini keduanya sudah didukung lewat input manual dan proses ekspor).
- Menyempurnakan tampilan responsif dan dokumentasi screenshot menggunakan dataset dummy.

## Lisensi

Proyek portofolio pribadi — silakan sesuaikan dengan kebutuhan atau tambahkan lisensi pilihan sebelum distribusi publik.
