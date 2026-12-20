# WANDASARI PWA – paket integrasi GitHub Pages + Cloudflare Worker + Google Apps Script

## Isi paket
- `index.html`, `manifest.webmanifest`, `sw.js`, `icons/`: aplikasi web installable (PWA).
- `Code.gs`: backend Apps Script asli dengan endpoint JSON `doPost` tambahan.
- `cloudflare-worker/worker.js`: proxy aman antara halaman GitHub Pages dan Apps Script.

## A. Google Apps Script
1. Cadangkan project Apps Script yang sekarang dan spreadsheet.
2. Ganti isi `Code.gs` dengan file `Code.gs` dari paket ini. File HTML `index` yang lama boleh tetap ada; frontend baru di-host di GitHub Pages.
3. Pastikan deployment Web App berjalan sebagai pemilik dan aksesnya sesuai kebutuhan pengelola.
4. Deploy > Manage deployments > Edit > New version > Deploy. Salin URL `/exec` deployment terbaru.
5. Jangan jalankan `setupWandasari()` lagi jika database sudah berisi data. Backend memastikan kolom `KelasMahir` tersedia saat data siswa dibaca/disimpan.

## B. Cloudflare Worker
1. Buat Worker baru di Cloudflare.
2. Salin isi `cloudflare-worker/worker.js` ke editor Worker lalu Deploy.
3. Di Worker > Settings > Variables, tambahkan variable `GAS_WEB_APP_URL` berisi URL `/exec` Apps Script terbaru.
4. Opsional: tambahkan `ALLOWED_ORIGIN` dengan origin GitHub Pages, misalnya `https://USERNAME.github.io` atau domain repository Pages yang aktif. Jika belum tahu origin, biarkan kosong sementara (default `*`); batasi setelah Pages aktif.
5. Salin URL Worker yang berakhiran `.workers.dev`.

## C. Hubungkan frontend ke Worker
1. Buka `index.html` di repository GitHub.
2. Ganti `https://GANTI-NAMA-WORKER.workers.dev` pada baris `const API_URL` dengan URL Worker Anda.
3. Commit perubahan.

## D. GitHub Pages
1. Upload semua isi folder paket ke root repository `wandasari-pwa` (bukan folder induknya).
2. Repository > Settings > Pages > Build and deployment > Deploy from a branch.
3. Pilih branch `main`, folder `/ (root)`, lalu Save.
4. Tunggu alamat Pages aktif. Buka URL tersebut melalui Chrome Android > menu ⋮ > Install app / Tambahkan ke layar utama.

## Catatan penting
- Aplikasi tetap membutuhkan internet; spreadsheet tetap menjadi database utama.
- Jangan membagikan URL Worker dengan secret atau PIN. PIN admin tetap diproses backend Apps Script.
- Jangan menaruh API key atau PIN di `index.html` atau Worker source.
- Jangan menghapus spreadsheet/tab yang sudah ada. Jangan menjalankan setup ulang pada database produksi.
- Uji login, tambah/edit siswa, Kelas Mahir, absensi, SPP, dan laporan sebelum dipakai operasional.
- Pengelompokan Kelas Mahir adalah atribut tambahan dan tidak mengubah Tingkat.
