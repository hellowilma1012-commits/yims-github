# YIMS - Yotta Inventory Management System

Aplikasi gudang berbasis Google Sheets + Apps Script.

## Struktur
```
src/
  Code.gs          # Server (Apps Script): API, stok, picking, checker, opname, dll
  Index.html       # Kerangka halaman (markup) + memanggil Style & Script
  Style.html       # Seluruh CSS (dibungkus <style>)
  Script.html      # Seluruh JavaScript tampilan (dibungkus <script>)
  appsscript.json  # Manifest (zona waktu Asia/Makassar, web app)
```
`Index.html` memuat `Style.html` dan `Script.html` lewat `include()` di `Code.gs`.
Apps Script tidak bisa memuat file `.css`/`.js` lokal, jadi CSS dan JS tetap berekstensi `.html`.

## Menghubungkan ke GitHub (clasp)
1. Pasang Node.js, lalu `npm i -g @google/clasp` dan `clasp login`.
2. Aktifkan **Apps Script API**: https://script.google.com/home/usersettings
3. Ambil Script ID: Apps Script > Project Settings > Script ID.
4. Unduh proyek yang sudah ada ke folder ini:
   ```
   cp .clasp.json.example .clasp.json     # ganti scriptId
   clasp pull                             # (opsional) lihat versi saat ini
   ```
5. Buat repo GitHub, lalu:
   ```
   git init && git add . && git commit -m "YIMS: versi awal"
   git branch -M main
   git remote add origin https://github.com/USERNAME/yims.git
   git push -u origin main
   ```

## Alur kerja harian
```
git pull
# edit file di src/
clasp push                 # kirim ke Apps Script
clasp deploy -i ID_DEPLOY  # perbarui web app (atau Deploy > Manage deployments di editor)
git add . && git commit -m "pesan" && git push
```
`.clasp.json` tidak ikut di-commit (ada di `.gitignore`). Tidak ada kata sandi atau kunci rahasia di kode.
