# Desain: Dashboard Analisis Profitabilitas

**Tanggal**: 2026-07-27
**Status**: Disetujui

## Tujuan

Dashboard frontend statis (tanpa build tool) yang membaca file Excel/CSV profitabilitas harian (contoh: JUNI.xlsx), menghasilkan grafik interaktif, summary card, dan analisis/insight otomatis berbahasa Indonesia untuk owner bisnis.

## Keputusan Awal

- **Lokasi project**: `~/profitability-dashboard/`
- **Export PDF**: jsPDF + html2canvas
- **Mode gabungan**: setiap sheet diasumsikan mewakili satu bulan, digabung berurutan berdasarkan tanggal menjadi satu timeline.

## Stack

- HTML5 + CSS3 + Vanilla JavaScript (ES6 Modules)
- Chart.js + chartjs-plugin-zoom (grafik interaktif, dual axis, zoom/pan)
- SheetJS (xlsx) — baca file Excel
- PapaParse — baca file CSV (opsional/fallback)
- jsPDF + html2canvas — export PDF
- Semua library dimuat via CDN `<script>` tag — tanpa build tool, tanpa `npm install`. Cukup buka `index.html`.

## Struktur Project

```
/profitability-dashboard
  index.html
  /css
    style.css
  /js
    app.js         # state, wiring, filter, mode switching
    excel.js       # baca file, enumerasi sheet, raw -> JSON
    mapping.js     # alias header + strategi parsing merged-cell
    charts.js      # Chart.js: dual-axis, zoom/pan, toggle dataset
    analysis.js    # agregasi & generate kalimat insight (ID)
    export.js      # export PNG, PDF, ringkasan analisis
    utils.js       # parsing angka/tanggal ID, formatter
  /docs
    superpowers/
      specs/
      plans/
```

## Arsitektur & Alur Data

```
Upload file (drag&drop / browse)
  -> validasi format (.xlsx/.xls/.csv)
  -> loading indicator
  -> excel.js: parse seluruh sheet (raw, header:1, simpan info !merges)
  -> mapping.js: deteksi strategi per sheet (A/flat atau B/merged) -> normalisasi ke record seragam
  -> tampilkan daftar sheet + warning per sheet (jika ada)
  -> user pilih Mode 1 (satu sheet) atau Mode 2 (gabungan beberapa/semua sheet)
  -> user atur filter (sheet, bulan, tahun, rentang tanggal, metric)
  -> app.js terapkan filter ke record ternormalisasi -> recompute reaktif
  -> render: summary cards (analysis.js) + chart (charts.js) + insight text (analysis.js)
  -> export.js: export PNG / PDF / teks analisis atas state saat ini
```

## Tantangan Teknis Utama: Dua Layout Excel

Contoh data (JUNI.xlsx / JUNI.pdf) menggunakan **layout merged-cell, 2 baris per tanggal**:
- Baris 1: OMZET UMUM (dengan Revenue Total & % Revenue untuk umum)
- Baris 2: OMZET REGULER (dengan Revenue Total & % Revenue untuk reguler)
- Kolom TANGGAL, SUBTOTAL, BPP, OVERHEAD, GPM, %GPM, BIAYA OPERASIONAL, NPM, %NPM di-merge vertikal menutupi kedua baris.

SheetJS men-drop nilai merged-cell menjadi blank di semua sel kecuali kiri-atas. Mapping header naif akan menghasilkan kolom kosong secara diam-diam.

### Strategi Deteksi & Normalisasi (mapping.js)

1. Baca sheet dengan `XLSX.utils.sheet_to_json(sheet, {header: 1, raw: true})` dan simpan `sheet['!merges']`.
2. Cari baris header (baris yang mengandung token seperti "TANGGAL", "REVENUE", "BPP", dst — case-insensitive, alias-mapped).
3. Cek apakah kolom TANGGAL punya merge vertikal (row-span > 1) pada baris data → jika ya: **Strategi B (grouped)**. Jika tidak ada row-span pada kolom tanggal: **Strategi A (flat)**.
4. **Strategi A**: satu baris = satu record. Mapping kolom via alias table.
5. **Strategi B**: setiap grup N baris (biasanya 2: Umum/Reguler) dengan tanggal merge yang sama diproses jadi satu record:
   - Kolom yang di-merge (Subtotal, BPP, Overhead, GPM, %GPM, Biaya Operasional, NPM, %NPM) di-forward-fill dari baris pertama grup ke seluruh grup.
   - Baris "OMZET UMUM"/"OMZET REGULER" dibaca dari kolom label pertama (REVENUE) untuk memisahkan `omzetUmum`/`omzetUmumPct` dan `omzetReguler`/`omzetRegulerPct`.
6. Baris TOTAL/AVERAGE di akhir sheet (dideteksi via label match "TOTAL", "AVERAGE") dikecualikan dari record harian — dashboard menghitung agregat sendiri, bukan mem-parsing baris tsb.
7. Kedua strategi menghasilkan bentuk record seragam:
   ```js
   {
     tanggal: Date,
     omzetUmum: number, omzetUmumPct: number,
     omzetReguler: number, omzetRegulerPct: number,
     subtotal: number, bpp: number, overhead: number,
     gpm: number, gpmPct: number,
     biayaOperasional: number,
     npm: number, npmPct: number,
     sheetName: string
   }
   ```

### Alias Mapping Header (contoh)

| Field kanonis | Alias yang dikenali |
|---|---|
| tanggal | TANGGAL, TGL, DATE, DATO |
| subtotal / revenue | REVENUE, SUBTOTAL, OMZET, TOTAL REVENUE |
| bpp | BPP, HPP, COGS |
| overhead | OVERHEAD, OH |
| gpm | GPM, GROSS PROFIT MARGIN |
| gpmPct | % GPM, GPM %, GPM PERSEN |
| biayaOperasional | BIAYA OPERASIONAL, OPEX, BIAYA OPS |
| npm | NPM, NET PROFIT MARGIN |
| npmPct | % NPM, NPM %, NPM PERSEN |

Alias di-normalisasi (uppercase, trim, hilangkan spasi ganda) sebelum dicocokkan.

## Mode Visualisasi

- **Mode 1 (Per Sheet)**: user pilih satu sheet dari daftar, seluruh dashboard (summary, chart, insight) memakai record dari sheet itu saja.
- **Mode 2 (Gabungan)**: user pilih 2+ sheet (atau "semua"), record dari sheet-sheet terpilih digabung dan diurutkan berdasarkan tanggal menjadi satu timeline panjang. Field `sheetName` dipertahankan per record untuk keperluan filter/tooltip.

## Dashboard Summary Cards

Dihitung reaktif dari record hasil filter (analysis.js):
- Total Revenue, Total NPM (nominal + %), Total GPM (nominal + %)
- Hari GPM Negatif (jumlah + dari berapa hari)
- Hari NPM Negatif (jumlah + dari berapa hari)
- Average Revenue, Average GPM, Average NPM harian

## Grafik (charts.js)

- Chart.js line chart, dual y-axis:
  - Sumbu kiri: Rupiah (Revenue, BPP, Overhead)
  - Sumbu kanan: Persen (GPM %, NPM %)
- Multi-series sesuai metric yang dicentang di filter.
- Plugin `chartjs-plugin-zoom`: scroll = zoom, drag = pan.
- Tooltip custom: format Rupiah (`Rp 923,4 jt`) dan persen.
- Legend interaktif (klik untuk toggle series).
- Responsive (resize dengan container, `maintainAspectRatio: false`).

## Filter (app.js)

- Sheet (multi-select saat Mode 2)
- Bulan, Tahun (derived dari record.tanggal)
- Rentang tanggal (date range picker native `<input type="date">`)
- Metric yang ditampilkan (checkbox: Revenue, BPP, Overhead, GPM, NPM)

Semua filter menghasilkan array record baru, memicu re-render summary + chart + insight (tidak ada full page reload).

## Analisis Otomatis (analysis.js)

Fungsi murni atas array record terfilter, menghasilkan array kalimat Bahasa Indonesia, contoh:
- Total & rata-rata revenue harian
- Hari dengan revenue tertinggi/terendah
- Hari dengan profit (NPM nominal) terbesar & kerugian terbesar
- Jumlah hari GPM negatif & NPM negatif
- Trend sederhana: bandingkan rata-rata paruh-pertama vs paruh-kedua periode untuk Revenue, GPM%, NPM% → naik/turun/stabil

Contoh output (format mengikuti gambar referensi):
> "Revenue bulan Juni mencapai Rp923 juta dengan rata-rata omzet harian Rp30,7 juta."
> "Terdapat 6 hari dengan NPM negatif sehingga perlu dilakukan evaluasi biaya operasional."
> "Hari 27 Juni menjadi kerugian terbesar dengan NPM -77%."

## Export (export.js)

- **PNG**: `chart.toBase64Image()` → download otomatis.
- **PDF**: `html2canvas` render container dashboard (summary + chart + insight) → gambar → `jsPDF` → download.
- **Export analisis**: teks insight (array kalimat) di-export sebagai `.txt` atau disertakan dalam PDF.

## Error Handling

Ditangani per sheet, dikumpulkan sebagai warning (tidak menghentikan proses sheet lain):
- File kosong / tidak berisi sheet apa pun → pesan: "File tidak berisi data."
- Sheet kosong → warning per sheet, sheet ditandai di picker, tidak bisa dipilih untuk visualisasi.
- Kolom wajib tidak ditemukan (tanggal & minimal satu kolom nominal) → warning, sheet ditandai bermasalah.
- Angka tidak valid (bukan format ID `1.234.567` / `1234567` / `1234567,89`) → record tsb dilewati, dihitung sebagai "baris dilewati" di warning.
- Tanggal tidak valid (bukan `DD/MM/YYYY` atau Excel date serial) → record tsb dilewati.
- Semua warning ditampilkan di banner dismissible di atas dashboard, dengan detail per sheet.

## UI/UX

- Glassmorphism ringan (backdrop-blur, transparansi tipis pada card)
- Card-based dashboard layout, grid responsive
- Dark mode & light mode (toggle, disimpan di `localStorage`, deteksi `prefers-color-scheme` sebagai default)
- Smooth transition/animation ringan (fade-in card, transisi tema) via CSS transitions — tanpa animation library eksternal

## Testing / Verifikasi

Tidak memakai test framework otomatis (sesuai requirement "tanpa build tool"). Verifikasi manual:
- Rekonstruksi data setara JUNI.xlsx (layout Strategi B, dari JUNI.pdf) sebagai data uji utama.
- Buat 1 sheet contoh layout Strategi A (flat) sebagai data uji kedua.
- Cek angka TOTAL hasil hitung dashboard cocok dengan baris TOTAL PDF: Revenue 923.365.941, GPM 27%, NPM 8%.
- Uji manual: upload, ganti mode, ganti filter, export PNG, export PDF, toggle dark/light mode.

## Di Luar Cakupan (Out of Scope)

- Tidak ada backend/server — murni client-side.
- Tidak ada autentikasi/multi-user.
- Tidak mendukung format Excel lama `.xls` biner kompleks di luar yang didukung SheetJS secara default.
- Tidak ada penyimpanan data permanen (tidak ada database) — data hanya ada di memory browser selama sesi.
