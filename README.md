# Dashboard Analisis Profitabilitas

Dashboard frontend statis untuk analisis profitabilitas harian dari file Excel
(.xlsx/.xls/.csv). Tidak ada proses build/bundling — murni HTML/CSS/JS yang
berjalan di browser.

## Menjalankan

`index.html` memakai ES module (`<script type="module" src="js/app.js">`).
File ini **TIDAK BISA** dibuka langsung dengan cara klik-dua-kali atau lewat
URL `file://...` di browser — browser modern memblokir loading ES module dari
origin `file:` karena kebijakan CORS, sehingga dashboard akan tampak kosong
(blank) tanpa error yang jelas di layar.

Jalankan static file server lokal terlebih dahulu, lalu buka dashboard lewat
`http://localhost`:

```bash
# Opsi 1: Python (biasanya sudah terpasang di macOS/Linux)
python3 -m http.server 8000

# Opsi 2: Node.js (tanpa instalasi global)
npx serve .
```

Lalu buka salah satu di browser:

- `http://localhost:8000/index.html` (opsi Python)
- URL yang ditampilkan oleh `npx serve` (opsi Node.js, biasanya `http://localhost:3000`)

Tidak ada langkah instalasi dependency atau build apa pun untuk menjalankan
aplikasinya — cukup server statis di atas.

## Development / Testing

Lihat `test/README.md` untuk menjalankan test suite Node.js (test logika murni
di `js/{utils,excel,mapping,analysis}.js`).
# profitabilitas-dashboard
