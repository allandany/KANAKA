# KANAKA Desktop — Panduan Pemula (jalur GitHub, tanpa memasang apa pun)

GitHub (gratis) akan membuat file KANAKA-Setup-x.x.x.exe untuk Anda di internet, dan menyimpannya sebagai
"Release" yang bisa diunduh siapa saja. Aplikasi yang terpasang juga memeriksa Release itu untuk update otomatis.

## A. Sekali saja: siapkan GitHub
1. Buka github.com/signup, buat akun gratis (email, kata sandi, username). Catat username Anda.
2. Klik tanda **+** kanan atas → **New repository**. Isi: Repository name = `kanaka`, pilih **Public**, klik **Create repository**.
3. Di halaman repository baru, klik tulisan **uploading an existing file**.
4. Ekstrak zip KANAKA di komputer. Buka foldernya, pilih SEMUA isinya (Ctrl+A), tarik ke kotak unggah di browser.
   (yang diunggah: folder build, engine, gas, scripts, serta main.js, package.json, PANDUAN.md, .gitignore).
   Tunggu sampai semua berkas terunggah, lalu klik **Commit changes** (tombol hijau).
5. Buka file `package.json` di GitHub, klik ikon pensil. Ganti `GANTI-USERNAME-GITHUB` dengan username Anda. Klik **Commit changes**.
6. Buat file otomatisasi: klik **Add file → Create new file**. Di kolom nama ketik persis:
   `.github/workflows/build.yml`  (garis miring otomatis membuat folder). Tempel isi berkas `build.yml` dari zip
   (buka dengan Notepad, salin semua). Klik **Commit changes**.
7. Buka **Settings → Actions → General**, gulir ke **Workflow permissions**, pilih **Read and write permissions**, klik **Save**.

## B. Membuat installer (.exe)
1. Buka tab **Actions** di repository. Klik **Build KANAKA** di kiri, lalu **Run workflow** → **Run workflow** (hijau).
2. Tunggu 5–10 menit sampai ada centang hijau. Bila silang merah, buka barisnya dan kirim gambar/tulisan error ke saya.
3. Kembali ke halaman utama repository, di kanan ada **Releases** → klik versi `v1.0.0`. Unduh **KANAKA-Setup-1.0.0.exe**.
4. Bagikan: kirim file itu, atau kirim link halaman Release tersebut ke KUA lain.

## C. Memasang di komputer KUA lain
Klik dua kali KANAKA-Setup-x.x.x.exe. Bila muncul "Windows protected your PC": **More info → Run anyway**
(karena belum bertanda tangan digital). Next → pilih folder → Install → Finish. Lalu isi **Data KUA** pertama kali.

## D. Update untuk semua KUA
1. Di GitHub, buka folder `gas`, klik **Add file → Upload files**, unggah berkas baru dari saya (nama sama, otomatis menimpa). Commit.
2. Buka `package.json` → pensil → naikkan `"version"` (1.0.0 → 1.0.1). WAJIB naik. Commit.
3. Tab **Actions → Build KANAKA → Run workflow**. Tunggu hijau.
4. Selesai. Di komputer KUA lain, saat KANAKA dibuka online (dan tiap 4 jam), update diunduh sendiri dan muncul
   "Mulai ulang sekarang?". Data tidak berubah.

## Data dan cadangan
- Data di `%APPDATA%\KANAKA\data\kanaka-data.json`, cadangan harian otomatis (30 hari) di folder `cadangan` sebelahnya.
- Menu **Berkas → Cadangkan data...** / **Pulihkan data...** untuk flashdisk atau pindah komputer.
- Uninstall tidak menghapus data. Satu komputer = satu data.
- Kode di GitHub tidak memuat data KUA mana pun, hanya program.

## Beda dari versi Google Sheets
- "Kirim L.2 Usia ke spreadsheet kabupaten" disembunyikan (butuh Google). Fitur lain sama.
