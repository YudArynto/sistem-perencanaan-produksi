# Sistem Perencanaan & Monitoring Produksi Preparatory

Web app berbasis **Google Apps Script** untuk merencanakan dan memantau produksi beam di departemen preparatory (sectional warping) industri tekstil. Sistem ini dipakai harian oleh tim planner dan PPIC, dan masih berjalan sampai sekarang.

> Versi portofolio. Nama perusahaan, mesin, supplier, dan seluruh data sudah diganti dengan data dummy.

**Demo online:** https://yudarynto.github.io/sistem-perencanaan-produksi/demo/

## Masalah

- Planning beam, progres produksi, dan stok beam dicatat di beberapa file Excel terpisah, sehingga sering tidak sinkron.
- Status setiap IKT (sudah lunas, hampir lunas, atau belum) harus dihitung manual sebelum rapat.
- Laporan posisi preparatory disusun ulang setiap hari secara manual.

## Solusi

Satu portal web dengan dua modul, yang memakai Google Sheets sebagai database:

| Modul | Fungsi |
|---|---|
| **Landing** | Portal untuk memilih modul (routing lewat parameter URL `?modul=`) |
| **Monitoring Sulur** | Planning beam sulur dari PPIC, input pencapaian produksi, stok beam di gudang, disposisi pengambilan beam, dan laporan kinerja (harian, mingguan, bulanan) |
| **Monitoring Reguler** | Stok/sisa IKT, penarikan planning ke mesin, update progres warping (Planning → On Proses → Selesai Siap Cucuk), stok beam kosong, rekap kebutuhan benang & warna, cetak laporan planning dan laporan posisi |

## Fitur utama

- CRUD lengkap (tambah, ubah, hapus) dengan validasi: IKT ganda ditolak, dan stok yang sudah masuk planning tidak bisa dihapus.
- Status otomatis **Lunas / Hampir Lunas / Belum Lunas**, dihitung dari total progres terhadap target.
- Sinkronisasi otomatis: perubahan di Stok IKT ikut memperbarui data Planning yang terkait.
- Migrasi skema otomatis (`initializeSystem`): kolom baru ditambahkan tanpa merusak data lama.
- Dashboard dengan grafik (Chart.js), pencarian dropdown (Tom Select), dan tampilan responsif (Tailwind CSS).
- Laporan siap cetak.

## Teknologi

Google Apps Script (JavaScript V8) · HtmlService · Google Sheets sebagai database · HTML, Tailwind CSS, JavaScript · Chart.js · Tom Select · Font Awesome

## Struktur

```
src/
  Common.gs      routing doGet() dan fungsi bantu
  Sulur.gs       logika modul Sulur (Planning, Progress)
  Reguler.gs     logika modul Reguler (Stok IKT, Planning, Stok Beam)
  Landing.html   halaman portal
  Sulur.html     UI modul Sulur
  Reguler.html   UI modul Reguler
Contoh_Database_Planning (dummy).xlsx   contoh isi database
```

## Cara menjalankan

1. Upload `Contoh_Database_Planning (dummy).xlsx` ke Google Drive, lalu buka dengan Google Sheets.
2. Buka **Extensions → Apps Script**, lalu buat file dengan nama yang sama seperti di folder `src/` dan salin isinya.
3. Pada `Reguler.gs`, hapus fungsi `formatHeaderRow` dan `safeString` (keduanya sudah ada di `Common.gs`).
4. Klik **Deploy → New deployment → Web app**, lalu buka URL yang diberikan.

## Dampak

Hasil trial 23 hari (Juli–Agustus 2026), dibandingkan periode sebelum sistem dipakai:

| Indikator | Sebelum | Sesudah | Perubahan |
|---|---|---|---|
| Waste benang sulur | ±0,97 kg/hari | ±0,76 kg/hari | **−21,7%** |
| Waktu tunggu sulur di mesin weaving | ±6 menit/hari | 0 menit/hari | **−100%** |

- Progres, status, dan stok beam sulur yang sebelumnya dicatat di buku kini bisa dipantau real-time oleh planner, PPIC, dan weaving.
- Sistem dilengkapi user manual dan menjadi standar kerja modul monitoring sulur.

## Screenshot & demo

Demo tanpa akun Google ada di folder `demo/`. Datanya dummy dan perubahan disimpan di browser, jadi buka `demo/index.html` lewat web server atau GitHub Pages.

| Portal | Dashboard Sulur | Dashboard Reguler |
|---|---|---|
| ![](screenshots/01-portal.png) | ![](screenshots/02-sulur-dashboard.png) | ![](screenshots/03-reguler-dashboard.png) |
