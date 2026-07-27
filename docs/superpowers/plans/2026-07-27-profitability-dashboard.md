# Dashboard Analisis Profitabilitas — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Bangun dashboard frontend statis (tanpa build tool) yang membaca file Excel profitabilitas harian, mendeteksi otomatis dua kemungkinan layout kolom (flat atau merged-cell grouped), menampilkan summary card, grafik dual-axis interaktif, insight otomatis Bahasa Indonesia, dan export PNG/PDF.

**Architecture:** ES6 modules murni dimuat langsung oleh browser (`<script type="module">`), tanpa bundler. Library eksternal (Chart.js, chartjs-plugin-zoom, SheetJS/xlsx, PapaParse, jsPDF, html2canvas) dimuat via CDN `<script>` classic sebelum modul aplikasi, diekspos sebagai global (`XLSX`, `Chart`, `Papa`, `jspdf.jsPDF`, `html2canvas`). Modul aplikasi (`utils.js`, `excel.js`, `mapping.js`, `analysis.js`, `charts.js`, `export.js`, `app.js`) saling terhubung lewat `import`/`export` ES6.

**Tech Stack:** HTML5, CSS3, Vanilla JavaScript (ES6 Modules), Chart.js 4.x + chartjs-plugin-zoom, SheetJS (xlsx) via CDN, PapaParse via CDN, jsPDF + html2canvas via CDN. Node.js v23.3.0 dipakai HANYA untuk menjalankan skrip verifikasi manual dari modul logika murni (`utils.js`, `mapping.js`, `analysis.js`) selama development — tidak dipakai di runtime aplikasi.

## Global Constraints

- Project harus bisa dijalankan cukup dengan membuka `index.html` di browser — tidak boleh ada langkah build/bundling wajib untuk end user.
- Semua teks insight/analisis harus Bahasa Indonesia.
- Format angka & tanggal mengikuti konvensi Indonesia: pemisah ribuan `.` (mis. `923.365.941`), tanggal `DD/MM/YYYY`.
- Struktur folder wajib: `/css/style.css`, `/js/{app,excel,mapping,charts,analysis,export,utils}.js`, `index.html` di root.
- Dua layout Excel harus didukung: flat (satu baris per tanggal) dan grouped/merged-cell (dua baris per tanggal, kolom finansial di-merge vertikal) — lihat `docs/superpowers/specs/2026-07-27-profitability-dashboard-design.md`.
- Baris ringkasan TOTAL/AVERAGE di sheet sumber tidak boleh ikut dihitung sebagai record harian.
- Error parsing tidak boleh menghentikan seluruh aplikasi — dikumpulkan sebagai warning per sheet.
- Dark mode & light mode wajib didukung, tersimpan di `localStorage`.
- Node.js digunakan hanya untuk skrip verifikasi lokal (`test/*.test.mjs`), dijalankan manual dengan `node test/<file>.test.mjs`, bukan bagian dari aplikasi yang di-ship.

---

## Task 1: Project Scaffold — HTML shell, CSS base, folder structure

**Files:**
- Create: `index.html`
- Create: `css/style.css`
- Create: `package.json`
- Create: `test/README.md`

**Interfaces:**
- Produces: struktur DOM dasar yang akan dipakai `app.js` di task-task berikutnya — id/class berikut WAJIB ada persis seperti ini:
  - `#dropzone` (area drag & drop + tombol browse `#file-input`)
  - `#loading-indicator` (hidden by default)
  - `#warning-banner` (hidden by default, berisi `#warning-list`)
  - `#sheet-picker` (container checkbox/list sheet, diisi dinamis)
  - `#mode-toggle` (radio/button group: `data-mode="single"` / `data-mode="combined"`)
  - `#filters` berisi `#filter-month`, `#filter-year`, `#filter-date-start`, `#filter-date-end`, `#filter-metrics` (checkbox per metric: `data-metric="revenue|bpp|overhead|gpm|npm"`)
  - `#summary-cards` (diisi dinamis oleh `app.js`)
  - `#chart-container` berisi `<canvas id="profitability-chart">`
  - `#insights-list` (diisi dinamis, `<ul>`)
  - `#export-png`, `#export-pdf`, `#export-txt` (tombol)
  - `#theme-toggle` (tombol dark/light)
  - `#dashboard-root` (wrapper div yang membungkus summary+chart+insight, dipakai `export.js` untuk PDF)

- [ ] **Step 1: Buat `package.json` untuk skrip verifikasi**

```json
{
  "name": "profitability-dashboard-devtools",
  "private": true,
  "type": "module",
  "description": "Dev-only scripts. Aplikasi utama (index.html) tidak butuh npm install untuk dijalankan.",
  "devDependencies": {
    "xlsx": "^0.18.5"
  }
}
```

- [ ] **Step 2: Jalankan `npm install` untuk devDependency**

Run: `cd ~/profitability-dashboard && npm install`
Expected: `node_modules/xlsx` terpasang, tidak ada error.

- [ ] **Step 3: Buat `test/README.md`**

```markdown
# Dev Verification Scripts

Folder ini berisi skrip Node.js untuk memverifikasi modul logika murni
(`utils.js`, `mapping.js`, `analysis.js`) selama development.

Jalankan satu per satu:

    node test/utils.test.mjs
    node test/mapping.test.mjs
    node test/analysis.test.mjs

Skrip ini BUKAN bagian dari aplikasi yang di-ship ke user — aplikasi utama
(index.html) berjalan murni di browser tanpa Node.js atau npm install.
```

- [ ] **Step 4: Buat `index.html`**

```html
<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Dashboard Analisis Profitabilitas</title>
  <link rel="stylesheet" href="css/style.css" />
</head>
<body>
  <header class="app-header">
    <h1>Dashboard Analisis Profitabilitas</h1>
    <button id="theme-toggle" type="button" aria-label="Toggle tema gelap/terang">🌙</button>
  </header>

  <main id="dashboard-root">
    <section id="upload-section" class="card">
      <div id="dropzone" tabindex="0">
        <p>Seret file Excel ke sini, atau</p>
        <button id="browse-button" type="button">Pilih File</button>
        <input id="file-input" type="file" accept=".xlsx,.xls,.csv" hidden />
      </div>
      <div id="loading-indicator" hidden>Memproses file...</div>
      <div id="warning-banner" class="banner banner-warning" hidden>
        <button id="warning-close" type="button" aria-label="Tutup">×</button>
        <ul id="warning-list"></ul>
      </div>
    </section>

    <section id="controls-section" class="card" hidden>
      <div id="sheet-picker"></div>

      <div id="mode-toggle" role="group" aria-label="Mode visualisasi">
        <button type="button" data-mode="single" class="active">Per Sheet</button>
        <button type="button" data-mode="combined">Gabungan</button>
      </div>

      <div id="filters">
        <label>Bulan
          <select id="filter-month"><option value="">Semua</option></select>
        </label>
        <label>Tahun
          <select id="filter-year"><option value="">Semua</option></select>
        </label>
        <label>Dari
          <input type="date" id="filter-date-start" />
        </label>
        <label>Sampai
          <input type="date" id="filter-date-end" />
        </label>
        <fieldset id="filter-metrics">
          <legend>Metric</legend>
          <label><input type="checkbox" data-metric="revenue" checked /> Revenue</label>
          <label><input type="checkbox" data-metric="bpp" checked /> BPP</label>
          <label><input type="checkbox" data-metric="overhead" checked /> Overhead</label>
          <label><input type="checkbox" data-metric="gpm" checked /> GPM %</label>
          <label><input type="checkbox" data-metric="npm" checked /> NPM %</label>
        </fieldset>
      </div>
    </section>

    <section id="summary-cards" class="card-grid" hidden></section>

    <section id="chart-container" class="card" hidden>
      <canvas id="profitability-chart"></canvas>
    </section>

    <section id="insights-section" class="card" hidden>
      <h2>Analisis Otomatis</h2>
      <ul id="insights-list"></ul>
    </section>

    <section id="export-section" hidden>
      <button id="export-png" type="button">Export PNG</button>
      <button id="export-pdf" type="button">Export PDF</button>
      <button id="export-txt" type="button">Export Analisis</button>
    </section>
  </main>

  <!-- CDN libraries (global, dipakai lewat window.*) -->
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.4/dist/chart.umd.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-zoom@2.0.1/dist/chartjs-plugin-zoom.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/papaparse@5.4.1/papaparse.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js"></script>

  <script type="module" src="js/app.js"></script>
</body>
</html>
```

- [ ] **Step 5: Buat `css/style.css` (base + tema)**

```css
:root {
  --bg: #f4f6fb;
  --card-bg: rgba(255, 255, 255, 0.7);
  --card-border: rgba(255, 255, 255, 0.4);
  --text: #1a1d29;
  --text-muted: #5b6072;
  --accent: #4f7cff;
  --positive: #1fa971;
  --negative: #e5484d;
  --shadow: 0 8px 24px rgba(20, 24, 40, 0.08);
}

[data-theme="dark"] {
  --bg: #12131a;
  --card-bg: rgba(28, 30, 42, 0.7);
  --card-border: rgba(255, 255, 255, 0.08);
  --text: #eef0f8;
  --text-muted: #9aa0b4;
  --shadow: 0 8px 24px rgba(0, 0, 0, 0.4);
}

* { box-sizing: border-box; }

body {
  margin: 0;
  font-family: "Segoe UI", system-ui, sans-serif;
  background: var(--bg);
  color: var(--text);
  transition: background 0.3s ease, color 0.3s ease;
}

.app-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  padding: 1rem 1.5rem;
}

main#dashboard-root {
  display: flex;
  flex-direction: column;
  gap: 1.25rem;
  padding: 0 1.5rem 2rem;
  max-width: 1200px;
  margin: 0 auto;
}

.card {
  background: var(--card-bg);
  border: 1px solid var(--card-border);
  border-radius: 16px;
  backdrop-filter: blur(12px);
  box-shadow: var(--shadow);
  padding: 1.25rem;
  animation: fade-in 0.4s ease;
}

.card-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
  gap: 1rem;
}

.card-grid .summary-card {
  background: var(--card-bg);
  border: 1px solid var(--card-border);
  border-radius: 16px;
  backdrop-filter: blur(12px);
  padding: 1rem;
  box-shadow: var(--shadow);
}

.summary-card .value.positive { color: var(--positive); }
.summary-card .value.negative { color: var(--negative); }

#dropzone {
  border: 2px dashed var(--accent);
  border-radius: 12px;
  padding: 2rem;
  text-align: center;
}

#dropzone.dragover { background: rgba(79, 124, 255, 0.1); }

.banner { border-radius: 10px; padding: 0.75rem 1rem; position: relative; }
.banner-warning { background: rgba(229, 72, 77, 0.12); color: var(--negative); }

#chart-container { height: 420px; }
#chart-container canvas { width: 100% !important; height: 100% !important; }

@keyframes fade-in {
  from { opacity: 0; transform: translateY(6px); }
  to { opacity: 1; transform: translateY(0); }
}

@media (max-width: 640px) {
  main#dashboard-root { padding: 0 0.75rem 1.5rem; }
}
```

- [ ] **Step 6: Verifikasi manual di browser**

Buka `index.html` langsung di browser (double-click atau `open index.html`). Expected: header + tombol theme toggle + dropzone tampil, tidak ada error di console (import `js/app.js` boleh 404 sementara — dibuat di Task 7).

- [ ] **Step 7: Commit**

```bash
cd ~/profitability-dashboard
git init
git add index.html css/style.css package.json test/README.md .gitignore 2>/dev/null || git add index.html css/style.css package.json test/README.md
echo "node_modules/" > .gitignore
git add .gitignore
git commit -m "chore: scaffold project structure and base styling"
```

---

## Task 2: `utils.js` — Parsing angka/tanggal Indonesia & formatter

**Files:**
- Create: `js/utils.js`
- Create: `test/utils.test.mjs`

**Interfaces:**
- Produces (dipakai Task 4, 5, 6, 8):
  - `parseIndonesianNumber(raw: string|number): number`
  - `parseIndonesianDate(raw: string|Date): Date|null`
  - `excelSerialToDate(serial: number): Date`
  - `isBlank(value: any): boolean`
  - `formatRupiah(value: number): string`
  - `formatPercent(value: number, digits?: number): string`
  - `formatDateID(date: Date): string` (mis. "27 Juni 2026")

- [ ] **Step 1: Tulis `js/utils.js`**

```js
// js/utils.js
// Utilitas parsing angka/tanggal format Indonesia dan formatter tampilan.

const MONTHS_ID = [
  "Januari", "Februari", "Maret", "April", "Mei", "Juni",
  "Juli", "Agustus", "September", "Oktober", "November", "Desember",
];

export function isBlank(value) {
  return value === null || value === undefined || String(value).trim() === "";
}

/**
 * Parse angka format Indonesia: "923.365.941", "-7.298.981", "47%",
 * "5.699.625,50", atau angka JS native (dari cell numerik Excel).
 * Mengembalikan NaN jika tidak bisa di-parse.
 */
export function parseIndonesianNumber(raw) {
  if (typeof raw === "number") return raw;
  if (isBlank(raw)) return NaN;

  let str = String(raw).trim();
  const isPercent = str.endsWith("%");
  if (isPercent) str = str.slice(0, -1).trim();

  const isNegative = /^-|^\(.*\)$/.test(str);
  str = str.replace(/^\(|\)$/g, "").replace(/^-/, "");

  // Format ID: '.' pemisah ribuan, ',' pemisah desimal.
  str = str.replace(/\./g, "").replace(/,/g, ".");

  let value = parseFloat(str);
  if (Number.isNaN(value)) return NaN;
  if (isNegative) value = -value;
  if (isPercent) value = value / 100;
  return value;
}

/**
 * Parse tanggal format "DD/MM/YYYY" atau Date object yang sudah valid.
 * Mengembalikan null jika tidak valid.
 */
export function parseIndonesianDate(raw) {
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) return raw;
  if (isBlank(raw)) return null;

  const str = String(raw).trim();
  const match = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) return null;

  const [, day, month, year] = match.map(Number);
  const date = new Date(year, month - 1, day);
  const valid =
    date.getFullYear() === year &&
    date.getMonth() === month - 1 &&
    date.getDate() === day;
  return valid ? date : null;
}

/** Konversi Excel date serial number (basis 1899-12-30) ke Date JS. */
export function excelSerialToDate(serial) {
  return new Date(Math.round((serial - 25569) * 86400 * 1000));
}

/** Format Rupiah singkat: 923400000 -> "Rp 923,4 jt". */
export function formatRupiah(value) {
  if (!Number.isFinite(value)) return "-";
  const abs = Math.abs(value);
  const sign = value < 0 ? "-" : "";

  if (abs >= 1_000_000_000) return `${sign}Rp ${(abs / 1_000_000_000).toFixed(1).replace(".", ",")} M`;
  if (abs >= 1_000_000) return `${sign}Rp ${(abs / 1_000_000).toFixed(1).replace(".", ",")} jt`;
  if (abs >= 1_000) return `${sign}Rp ${(abs / 1_000).toFixed(1).replace(".", ",")} rb`;
  return `${sign}Rp ${abs.toFixed(0)}`;
}

/** Format persentase: 0.27 -> "27%", -0.61 -> "-61%". */
export function formatPercent(value, digits = 0) {
  if (!Number.isFinite(value)) return "-";
  return `${(value * 100).toFixed(digits)}%`;
}

/** Format tanggal Indonesia: Date(2026,5,27) -> "27 Juni 2026". */
export function formatDateID(date) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return "-";
  return `${date.getDate()} ${MONTHS_ID[date.getMonth()]} ${date.getFullYear()}`;
}

export { MONTHS_ID };
```

- [ ] **Step 2: Tulis `test/utils.test.mjs`**

```js
// test/utils.test.mjs
import assert from "node:assert/strict";
import {
  parseIndonesianNumber,
  parseIndonesianDate,
  excelSerialToDate,
  formatRupiah,
  formatPercent,
  formatDateID,
  isBlank,
} from "../js/utils.js";

// parseIndonesianNumber
assert.equal(parseIndonesianNumber("923.365.941"), 923365941);
assert.equal(parseIndonesianNumber("-7.298.981"), -7298981);
assert.equal(parseIndonesianNumber("47%"), 0.47);
assert.equal(parseIndonesianNumber("-61%"), -0.61);
assert.equal(parseIndonesianNumber("5.699.625,50"), 5699625.5);
assert.equal(parseIndonesianNumber(15455440), 15455440);
assert.ok(Number.isNaN(parseIndonesianNumber("")));
assert.ok(Number.isNaN(parseIndonesianNumber("abc")));

// parseIndonesianDate
assert.equal(parseIndonesianDate("01/06/2026").getTime(), new Date(2026, 5, 1).getTime());
assert.equal(parseIndonesianDate("27/06/2026").getTime(), new Date(2026, 5, 27).getTime());
assert.equal(parseIndonesianDate("31/02/2026"), null); // tanggal tidak valid
assert.equal(parseIndonesianDate(""), null);

// excelSerialToDate (serial 46174 == 27/06/2026 di Excel/1900 date system)
const d = excelSerialToDate(46174);
assert.equal(d.getFullYear(), 2026);
assert.equal(d.getMonth(), 5);
assert.equal(d.getDate(), 27);

// formatRupiah
assert.equal(formatRupiah(923365941), "Rp 923,4 jt");
assert.equal(formatRupiah(-9438867), "-Rp 9,4 jt");
assert.equal(formatRupiah(500), "Rp 500");

// formatPercent
assert.equal(formatPercent(0.27), "27%");
assert.equal(formatPercent(-0.61), "-61%");

// formatDateID
assert.equal(formatDateID(new Date(2026, 5, 27)), "27 Juni 2026");

// isBlank
assert.equal(isBlank(""), true);
assert.equal(isBlank("  "), true);
assert.equal(isBlank(0), false);
assert.equal(isBlank(null), true);

console.log("utils.test.mjs: semua assertion PASS");
```

- [ ] **Step 3: Jalankan test dan pastikan PASS**

Run: `node test/utils.test.mjs`
Expected: output `utils.test.mjs: semua assertion PASS`, exit code 0.

- [ ] **Step 4: Commit**

```bash
git add js/utils.js test/utils.test.mjs
git commit -m "feat: add utils.js for ID number/date parsing and formatting"
```

---

## Task 3: `excel.js` — Baca file & ekstrak raw sheet + merge info

**Files:**
- Create: `js/excel.js`
- Create: `test/fixtures/build-fixtures.mjs`
- Create: `test/excel.test.mjs`

**Interfaces:**
- Consumes: global `XLSX` (dari CDN di browser; dari `import XLSX from "xlsx"` di Node test).
- Produces (dipakai Task 4 `mapping.js`, Task 7 `app.js`):
  - `extractSheets(workbook): Array<{ sheetName: string, aoa: any[][], merges: Array<{s:{r:number,c:number}, e:{r:number,c:number}}> }>`
  - `readWorkbookFromFile(file: File): Promise<Workbook>` (browser-only, memakai `FileReader` + `XLSX.read`)
  - `readWorkbookFromArrayBuffer(buffer: ArrayBuffer): Workbook` (dipakai internal & bisa dites di Node)

- [ ] **Step 1: Tulis `js/excel.js`**

```js
// js/excel.js
// Baca file Excel/CSV dan ekstrak setiap sheet sebagai array-of-arrays mentah
// beserta informasi merge cell, tanpa melakukan interpretasi kolom (itu tugas mapping.js).

/* global XLSX */

/**
 * @param {ArrayBuffer} buffer
 * @returns {object} SheetJS workbook
 */
export function readWorkbookFromArrayBuffer(buffer) {
  return XLSX.read(buffer, { type: "array", cellDates: false });
}

/**
 * Baca File (dari <input type="file"> atau drag&drop) menjadi SheetJS workbook.
 * @param {File} file
 * @returns {Promise<object>}
 */
export function readWorkbookFromFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        resolve(readWorkbookFromArrayBuffer(event.target.result));
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(reader.error);
    reader.readAsArrayBuffer(file);
  });
}

/**
 * Ekstrak semua sheet dari workbook menjadi bentuk mentah (array-of-arrays)
 * plus daftar merge cell, tanpa asumsi struktur kolom.
 * @param {object} workbook
 * @returns {Array<{sheetName: string, aoa: any[][], merges: Array}>}
 */
export function extractSheets(workbook) {
  return workbook.SheetNames.map((sheetName) => {
    const sheet = workbook.Sheets[sheetName];
    const aoa = XLSX.utils.sheet_to_json(sheet, {
      header: 1,
      raw: true,
      defval: "",
      blankrows: false,
    });
    const merges = sheet["!merges"] || [];
    return { sheetName, aoa, merges };
  });
}

/** Validasi format file yang diizinkan sebelum diproses. */
export function isSupportedFile(file) {
  return /\.(xlsx|xls|csv)$/i.test(file.name);
}
```

- [ ] **Step 2: Tulis `test/fixtures/build-fixtures.mjs` (helper membangun workbook uji)**

```js
// test/fixtures/build-fixtures.mjs
// Helper untuk membangun workbook SheetJS sintetis dipakai di test excel.js dan mapping.js.
import XLSX from "xlsx";

/** Sheet flat: satu baris per tanggal, tanpa merge. */
export function buildFlatFixture() {
  const aoa = [
    ["TANGGAL", "REVENUE", "BPP", "OVERHEAD", "GPM", "% GPM", "BIAYA OPERASIONAL", "NPM", "% NPM"],
    ["01/07/2026", 20000000, 12000000, 1000000, 7000000, "35%", 2000000, 5000000, "25%"],
    ["02/07/2026", 25000000, 15000000, 500000, 9500000, "38%", 2500000, 7000000, "28%"],
    ["TOTAL", 45000000, 27000000, 1500000, 16500000, "37%", 4500000, 12000000, "27%"],
  ];
  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "JULI");
  return workbook;
}

/**
 * Sheet grouped (layout JUNI.pdf): 2 baris per tanggal (OMZET UMUM / OMZET REGULER),
 * kolom TANGGAL/SUBTOTAL/BPP/OVERHEAD/GPM/%GPM/BIAYA OPERASIONAL/NPM/%NPM di-merge vertikal.
 * Data 5 hari pertama ditranskrip dari JUNI.pdf (01/06/2026 - 05/06/2026).
 */
export function buildGroupedFixture() {
  const header = ["TANGGAL", "REVENUE", "TOTAL", "% REVENUE", "SUBTOTAL", "BPP", "OVERHEAD", "GPM", "% GPM", "BIAYA OPERASIONAL", "NPM", "% NPM"];
  const days = [
    { tgl: "01/06/2026", umum: 4325000, umumPct: "28%", reguler: 11130440, regulerPct: "72%", subtotal: 15455440, bpp: 22754421, overhead: 0, gpm: -7298981, gpmPct: "-47%", ops: 2139886, npm: -9438867, npmPct: "-61%" },
    { tgl: "02/06/2026", umum: 2606000, umumPct: "7%", reguler: 32963400, regulerPct: "93%", subtotal: 35569400, bpp: 25399704, overhead: 2163000, gpm: 8006696, gpmPct: "23%", ops: 2374985, npm: 5631711, npmPct: "16%" },
    { tgl: "03/06/2026", umum: 3759000, umumPct: "12%", reguler: 28694420, regulerPct: "88%", subtotal: 32453420, bpp: 23194621, overhead: 708000, gpm: 8550799, gpmPct: "26%", ops: 3060636, npm: 5490163, npmPct: "17%" },
    { tgl: "04/06/2026", umum: 23615000, umumPct: "45%", reguler: 28315460, regulerPct: "55%", subtotal: 51930460, bpp: 23173987, overhead: 5150000, gpm: 23606473, gpmPct: "45%", ops: 3339050, npm: 20267423, npmPct: "39%" },
    { tgl: "05/06/2026", umum: 9782000, umumPct: "22%", reguler: 34354540, regulerPct: "78%", subtotal: 44136540, bpp: 26559677, overhead: 2050000, gpm: 15526863, gpmPct: "35%", ops: 3863239, npm: 11663624, npmPct: "26%" },
  ];

  const aoa = [header];
  const merges = [];
  days.forEach((d, i) => {
    const r1 = 1 + i * 2; // baris OMZET UMUM
    const r2 = r1 + 1;    // baris OMZET REGULER
    aoa.push([d.tgl, "OMZET UMUM", d.umum, d.umumPct, d.subtotal, d.bpp, d.overhead, d.gpm, d.gpmPct, d.ops, d.npm, d.npmPct]);
    aoa.push(["", "OMZET REGULER", d.reguler, d.regulerPct, "", "", "", "", "", "", "", ""]);
    [0, 4, 5, 6, 7, 8, 9, 10, 11].forEach((col) => {
      merges.push({ s: { r: r1, c: col }, e: { r: r2, c: col } });
    });
  });
  aoa.push(["TOTAL", "", "", "", 179545260, 121082409, 8071000, 50392790, "28%", 13777776, 33613904, "19%"]);

  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  sheet["!merges"] = merges;
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "JUNI");
  return workbook;
}

/** Sheet kosong untuk uji error handling. */
export function buildEmptyFixture() {
  const sheet = XLSX.utils.aoa_to_sheet([]);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "KOSONG");
  return workbook;
}
```

- [ ] **Step 3: Tulis `test/excel.test.mjs`**

```js
// test/excel.test.mjs
import assert from "node:assert/strict";
import XLSX from "xlsx";
globalThis.XLSX = XLSX; // excel.js membaca XLSX sebagai global (meniru <script> CDN di browser)

const { extractSheets } = await import("../js/excel.js");
const { buildFlatFixture, buildGroupedFixture, buildEmptyFixture } = await import("./fixtures/build-fixtures.mjs");

// Flat fixture
const flatSheets = extractSheets(buildFlatFixture());
assert.equal(flatSheets.length, 1);
assert.equal(flatSheets[0].sheetName, "JULI");
assert.equal(flatSheets[0].aoa[0][0], "TANGGAL");
assert.equal(flatSheets[0].aoa[1][1], 20000000);
assert.deepEqual(flatSheets[0].merges, []);

// Grouped fixture
const groupedSheets = extractSheets(buildGroupedFixture());
assert.equal(groupedSheets[0].sheetName, "JUNI");
assert.ok(groupedSheets[0].merges.length > 0, "harus ada merge cell terdeteksi");
assert.equal(groupedSheets[0].merges[0].s.c, 0); // kolom TANGGAL
assert.equal(groupedSheets[0].aoa[1][0], "01/06/2026");
assert.equal(groupedSheets[0].aoa[2][0], ""); // baris kedua dari grup, tanggal blank (merged)

// Empty fixture
const emptySheets = extractSheets(buildEmptyFixture());
assert.equal(emptySheets[0].aoa.length, 0);

console.log("excel.test.mjs: semua assertion PASS");
```

- [ ] **Step 4: Jalankan test dan pastikan PASS**

Run: `node test/excel.test.mjs`
Expected: output `excel.test.mjs: semua assertion PASS`, exit code 0.

- [ ] **Step 5: Commit**

```bash
git add js/excel.js test/fixtures/build-fixtures.mjs test/excel.test.mjs
git commit -m "feat: add excel.js for raw sheet extraction with merge info"
```

---

## Task 4: `mapping.js` — Alias header, deteksi strategi, normalisasi record

**Files:**
- Create: `js/mapping.js`
- Create: `test/mapping.test.mjs`

**Interfaces:**
- Consumes: output `extractSheets()` dari Task 3 (`{sheetName, aoa, merges}`), fungsi `parseIndonesianNumber`, `parseIndonesianDate`, `excelSerialToDate`, `isBlank` dari `js/utils.js` (Task 2).
- Produces (dipakai Task 5 `analysis.js`, Task 7 `app.js`):
  - `normalizeSheet({sheetName, aoa, merges}): { records: NormalizedRecord[], warnings: string[] }`
  - `NormalizedRecord` shape:
    ```
    {
      tanggal: Date,
      omzetUmum: number, omzetUmumPct: number,
      omzetReguler: number, omzetRegulerPct: number,
      subtotal: number, bpp: number, overhead: number,
      gpm: number, gpmPct: number,
      biayaOperasional: number,
      npm: number, npmPct: number,
      sheetName: string,
    }
    ```
    Catatan: untuk sheet flat (tanpa breakdown Umum/Reguler), `omzetUmum`/`omzetReguler` diisi `NaN` dan `subtotal` diisi dari kolom Revenue.

- [ ] **Step 1: Tulis `js/mapping.js`**

```js
// js/mapping.js
// Deteksi header, alias mapping, forward-fill merged cell, dan normalisasi
// dua kemungkinan layout Excel (flat / grouped) menjadi record seragam.

import { parseIndonesianNumber, parseIndonesianDate, excelSerialToDate, isBlank } from "./utils.js";

const HEADER_ALIASES = {
  tanggal: ["TANGGAL", "TGL", "DATE"],
  revenue: ["REVENUE", "SUBTOTAL", "OMZET", "TOTAL REVENUE"],
  bpp: ["BPP", "HPP", "COGS"],
  overhead: ["OVERHEAD", "OH"],
  gpm: ["GPM"],
  gpmPct: ["% GPM", "GPM %", "GPM PERSEN"],
  biayaOperasional: ["BIAYA OPERASIONAL", "OPEX", "BIAYA OPS"],
  npm: ["NPM"],
  npmPct: ["% NPM", "NPM %", "NPM PERSEN"],
  revenueLabel: ["REVENUE"], // kolom label "OMZET UMUM"/"OMZET REGULER" di layout grouped
  revenueTotal: ["TOTAL"],
  revenuePct: ["% REVENUE"],
};

const SUMMARY_ROW_LABELS = ["TOTAL", "AVERAGE", "AVERAGE TOTAL", "AVERAGE OMZET UMUM", "AVERAGE OMZET REGULAR", "AVERAGE OMZET REGULER"];

function normalizeHeader(str) {
  return String(str).trim().toUpperCase().replace(/\s+/g, " ");
}

function resolveField(headerText) {
  const normalized = normalizeHeader(headerText);
  for (const [field, aliases] of Object.entries(HEADER_ALIASES)) {
    if (aliases.includes(normalized)) return field;
  }
  return null;
}

/** Cari baris header: baris pertama yang mengandung minimal kolom TANGGAL dan salah satu kolom nominal. */
function findHeaderRow(aoa) {
  for (let r = 0; r < aoa.length; r++) {
    const fields = aoa[r].map(resolveField);
    if (fields.includes("tanggal") && (fields.includes("revenue") || fields.includes("bpp"))) {
      return r;
    }
  }
  return -1;
}

/** Forward-fill nilai merged-cell dari sudut kiri-atas ke seluruh range merge, menghasilkan grid padat baru. */
function fillMerges(aoa, merges) {
  const grid = aoa.map((row) => [...row]);
  for (const { s, e } of merges) {
    const value = grid[s.r]?.[s.c];
    for (let r = s.r; r <= e.r; r++) {
      for (let c = s.c; c <= e.c; c++) {
        if (!grid[r]) grid[r] = [];
        grid[r][c] = value;
      }
    }
  }
  return grid;
}

function isSummaryRow(row, tanggalCol) {
  const label = normalizeHeader(row[tanggalCol] ?? "");
  return SUMMARY_ROW_LABELS.some((s) => label === s || label.startsWith(s));
}

function parseDateCell(raw) {
  if (typeof raw === "number") return excelSerialToDate(raw);
  return parseIndonesianDate(raw);
}

/**
 * @param {{sheetName: string, aoa: any[][], merges: Array}} sheetData
 * @returns {{records: object[], warnings: string[]}}
 */
export function normalizeSheet({ sheetName, aoa, merges }) {
  const warnings = [];
  if (!aoa || aoa.length === 0) {
    return { records: [], warnings: [`Sheet "${sheetName}" kosong.`] };
  }

  const headerRowIdx = findHeaderRow(aoa);
  if (headerRowIdx === -1) {
    return { records: [], warnings: [`Sheet "${sheetName}": kolom TANGGAL dan/atau REVENUE tidak ditemukan.`] };
  }

  const grid = fillMerges(aoa, merges);
  const headerRow = grid[headerRowIdx];
  const colIndex = {};
  headerRow.forEach((cell, idx) => {
    const field = resolveField(cell);
    if (field && !(field in colIndex)) colIndex[field] = idx;
  });

  const tanggalCol = colIndex.tanggal;
  const hasGroupedLabel = colIndex.revenueLabel !== undefined && colIndex.revenueTotal !== undefined;

  const dataRows = grid.slice(headerRowIdx + 1).filter((row) => row.some((c) => !isBlank(c)));

  const records = [];
  let skipped = 0;

  if (hasGroupedLabel) {
    // Layout grouped: kelompokkan baris berdasarkan tanggal yang identik setelah forward-fill.
    let i = 0;
    while (i < dataRows.length) {
      const row = dataRows[i];
      if (isSummaryRow(row, tanggalCol)) { i++; continue; }

      const tanggal = parseDateCell(row[tanggalCol]);
      if (!tanggal) { skipped++; i++; continue; }

      const group = [row];
      let j = i + 1;
      while (j < dataRows.length) {
        const nextTanggal = parseDateCell(dataRows[j][tanggalCol]);
        const sameGroup = nextTanggal && nextTanggal.getTime() === tanggal.getTime();
        if (!sameGroup) break;
        group.push(dataRows[j]);
        j++;
      }

      let omzetUmum = NaN, omzetUmumPct = NaN, omzetReguler = NaN, omzetRegulerPct = NaN;
      for (const r of group) {
        const label = normalizeHeader(r[colIndex.revenueLabel] ?? "");
        const total = parseIndonesianNumber(r[colIndex.revenueTotal]);
        const pct = colIndex.revenuePct !== undefined ? parseIndonesianNumber(r[colIndex.revenuePct]) : NaN;
        if (label.includes("UMUM")) { omzetUmum = total; omzetUmumPct = pct; }
        else if (label.includes("REGULER") || label.includes("REGULAR")) { omzetReguler = total; omzetRegulerPct = pct; }
      }

      records.push({
        tanggal,
        omzetUmum, omzetUmumPct, omzetReguler, omzetRegulerPct,
        subtotal: parseIndonesianNumber(row[colIndex.revenue]),
        bpp: parseIndonesianNumber(row[colIndex.bpp]),
        overhead: parseIndonesianNumber(row[colIndex.overhead]),
        gpm: parseIndonesianNumber(row[colIndex.gpm]),
        gpmPct: parseIndonesianNumber(row[colIndex.gpmPct]),
        biayaOperasional: parseIndonesianNumber(row[colIndex.biayaOperasional]),
        npm: parseIndonesianNumber(row[colIndex.npm]),
        npmPct: parseIndonesianNumber(row[colIndex.npmPct]),
        sheetName,
      });
      i = j;
    }
  } else {
    // Layout flat: satu baris = satu record.
    for (const row of dataRows) {
      if (isSummaryRow(row, tanggalCol)) continue;
      const tanggal = parseDateCell(row[tanggalCol]);
      if (!tanggal) { skipped++; continue; }

      records.push({
        tanggal,
        omzetUmum: NaN, omzetUmumPct: NaN, omzetReguler: NaN, omzetRegulerPct: NaN,
        subtotal: parseIndonesianNumber(row[colIndex.revenue]),
        bpp: parseIndonesianNumber(row[colIndex.bpp]),
        overhead: parseIndonesianNumber(row[colIndex.overhead]),
        gpm: parseIndonesianNumber(row[colIndex.gpm]),
        gpmPct: parseIndonesianNumber(row[colIndex.gpmPct]),
        biayaOperasional: parseIndonesianNumber(row[colIndex.biayaOperasional]),
        npm: parseIndonesianNumber(row[colIndex.npm]),
        npmPct: parseIndonesianNumber(row[colIndex.npmPct]),
        sheetName,
      });
    }
  }

  if (skipped > 0) {
    warnings.push(`Sheet "${sheetName}": ${skipped} baris dilewati karena tanggal tidak valid.`);
  }
  if (records.length === 0) {
    warnings.push(`Sheet "${sheetName}": tidak ada record valid yang bisa diekstrak.`);
  }

  return { records, warnings };
}
```

- [ ] **Step 2: Tulis `test/mapping.test.mjs`**

```js
// test/mapping.test.mjs
import assert from "node:assert/strict";
import XLSX from "xlsx";
globalThis.XLSX = XLSX;

const { extractSheets } = await import("../js/excel.js");
const { normalizeSheet } = await import("../js/mapping.js");
const { buildFlatFixture, buildGroupedFixture, buildEmptyFixture } = await import("./fixtures/build-fixtures.mjs");

// --- Flat layout ---
const [flatSheet] = extractSheets(buildFlatFixture());
const flatResult = normalizeSheet(flatSheet);
assert.equal(flatResult.warnings.length, 0);
assert.equal(flatResult.records.length, 2); // baris TOTAL harus dikecualikan
assert.equal(flatResult.records[0].subtotal, 20000000);
assert.equal(flatResult.records[0].bpp, 12000000);
assert.equal(flatResult.records[0].gpmPct, 0.35);
assert.equal(flatResult.records[1].npm, 7000000);
assert.equal(flatResult.records[0].tanggal.getTime(), new Date(2026, 6, 1).getTime());

// --- Grouped layout (JUNI.pdf, 5 hari pertama) ---
const [groupedSheet] = extractSheets(buildGroupedFixture());
const groupedResult = normalizeSheet(groupedSheet);
assert.equal(groupedResult.warnings.length, 0);
assert.equal(groupedResult.records.length, 5); // baris TOTAL dikecualikan, hanya 5 tanggal

const day1 = groupedResult.records[0];
assert.equal(day1.tanggal.getTime(), new Date(2026, 5, 1).getTime());
assert.equal(day1.omzetUmum, 4325000);
assert.equal(day1.omzetUmumPct, 0.28);
assert.equal(day1.omzetReguler, 11130440);
assert.equal(day1.omzetRegulerPct, 0.72);
assert.equal(day1.subtotal, 15455440);
assert.equal(day1.bpp, 22754421);
assert.equal(day1.overhead, 0);
assert.equal(day1.gpm, -7298981);
assert.equal(day1.gpmPct, -0.47);
assert.equal(day1.biayaOperasional, 2139886);
assert.equal(day1.npm, -9438867);
assert.equal(day1.npmPct, -0.61);
assert.equal(day1.sheetName, "JUNI");

const day4 = groupedResult.records[3]; // 04/06/2026
assert.equal(day4.subtotal, 51930460);
assert.equal(day4.npmPct, 0.39);

// Cross-check total 5 hari pertama terhadap subtotal manual
const sumSubtotal = groupedResult.records.reduce((acc, r) => acc + r.subtotal, 0);
assert.equal(sumSubtotal, 15455440 + 35569400 + 32453420 + 51930460 + 44136540);

// --- Empty sheet ---
const [emptySheet] = extractSheets(buildEmptyFixture());
const emptyResult = normalizeSheet(emptySheet);
assert.equal(emptyResult.records.length, 0);
assert.ok(emptyResult.warnings[0].includes("kosong"));

console.log("mapping.test.mjs: semua assertion PASS");
```

- [ ] **Step 3: Jalankan test dan pastikan PASS**

Run: `node test/mapping.test.mjs`
Expected: output `mapping.test.mjs: semua assertion PASS`, exit code 0. Jika gagal pada assertion grouped layout, cek urutan `fillMerges` dan logika pengelompokan baris berdasarkan tanggal di `normalizeSheet`.

- [ ] **Step 4: Commit**

```bash
git add js/mapping.js test/mapping.test.mjs
git commit -m "feat: add mapping.js for header alias resolution and layout normalization"
```

---

## Task 5: `analysis.js` — Agregasi & insight otomatis Bahasa Indonesia

**Files:**
- Create: `js/analysis.js`
- Create: `test/analysis.test.mjs`

**Interfaces:**
- Consumes: array `NormalizedRecord` dari Task 4.
- Produces (dipakai Task 7 `app.js`):
  - `computeSummary(records: NormalizedRecord[]): Summary`
  - `Summary` shape: `{ totalDays, totalRevenue, totalGpm, totalGpmPct, totalNpm, totalNpmPct, avgRevenue, avgGpm, avgNpm, gpmNegativeDays, npmNegativeDays }`
  - `generateInsights(records: NormalizedRecord[], summary: Summary): string[]`

- [ ] **Step 1: Tulis `js/analysis.js`**

```js
// js/analysis.js
// Agregasi metrik dan generator kalimat insight otomatis berbahasa Indonesia.

import { formatRupiah, formatPercent, formatDateID } from "./utils.js";

function sum(records, field) {
  return records.reduce((acc, r) => acc + (Number.isFinite(r[field]) ? r[field] : 0), 0);
}

function average(records, field) {
  const valid = records.filter((r) => Number.isFinite(r[field]));
  return valid.length ? sum(valid, field) / valid.length : NaN;
}

/**
 * @param {object[]} records
 * @returns {object} Summary
 */
export function computeSummary(records) {
  const totalDays = records.length;
  const totalRevenue = sum(records, "subtotal");
  const totalGpm = sum(records, "gpm");
  const totalNpm = sum(records, "npm");
  const totalBiayaOps = sum(records, "biayaOperasional");
  const totalBpp = sum(records, "bpp");
  const totalOverhead = sum(records, "overhead");

  return {
    totalDays,
    totalRevenue,
    totalGpm,
    totalGpmPct: totalRevenue ? totalGpm / totalRevenue : NaN,
    totalNpm,
    totalNpmPct: totalRevenue ? totalNpm / totalRevenue : NaN,
    totalBpp,
    totalOverhead,
    totalBiayaOps,
    avgRevenue: average(records, "subtotal"),
    avgGpm: average(records, "gpm"),
    avgNpm: average(records, "npm"),
    gpmNegativeDays: records.filter((r) => r.gpm < 0).length,
    npmNegativeDays: records.filter((r) => r.npm < 0).length,
  };
}

function findExtreme(records, field, comparator) {
  return records.reduce((best, r) => {
    if (!Number.isFinite(r[field])) return best;
    if (!best) return r;
    return comparator(r[field], best[field]) ? r : best;
  }, null);
}

function trendLabel(records, field) {
  const valid = records.filter((r) => Number.isFinite(r[field]));
  if (valid.length < 4) return "stabil";
  const mid = Math.floor(valid.length / 2);
  const firstHalfAvg = average(valid.slice(0, mid), field);
  const secondHalfAvg = average(valid.slice(mid), field);
  const delta = secondHalfAvg - firstHalfAvg;
  const threshold = Math.abs(firstHalfAvg) * 0.05; // toleransi 5%
  if (delta > threshold) return "naik";
  if (delta < -threshold) return "turun";
  return "stabil";
}

/**
 * @param {object[]} records
 * @param {object} summary
 * @returns {string[]} kalimat insight Bahasa Indonesia
 */
export function generateInsights(records, summary) {
  if (records.length === 0) {
    return ["Tidak ada data yang bisa dianalisis pada rentang/filter saat ini."];
  }

  const insights = [];

  insights.push(
    `Revenue total periode ini mencapai ${formatRupiah(summary.totalRevenue)} dengan rata-rata omzet harian ${formatRupiah(summary.avgRevenue)}.`
  );

  insights.push(
    `NPM sebesar ${formatPercent(summary.totalNpmPct)} menunjukkan bisnis ${summary.totalNpm >= 0 ? "masih menghasilkan laba bersih" : "mengalami kerugian bersih secara keseluruhan"}.`
  );

  const bestRevenue = findExtreme(records, "subtotal", (a, b) => a > b);
  const worstRevenue = findExtreme(records, "subtotal", (a, b) => a < b);
  if (bestRevenue) {
    insights.push(`Revenue tertinggi terjadi pada ${formatDateID(bestRevenue.tanggal)} sebesar ${formatRupiah(bestRevenue.subtotal)}.`);
  }
  if (worstRevenue) {
    insights.push(`Revenue terendah terjadi pada ${formatDateID(worstRevenue.tanggal)} sebesar ${formatRupiah(worstRevenue.subtotal)}.`);
  }

  const bestProfit = findExtreme(records, "npm", (a, b) => a > b);
  const worstProfit = findExtreme(records, "npm", (a, b) => a < b);
  if (bestProfit) {
    insights.push(`Profit (NPM) terbesar dicapai pada ${formatDateID(bestProfit.tanggal)} dengan NPM ${formatPercent(bestProfit.npmPct)}.`);
  }
  if (worstProfit && worstProfit.npm < 0) {
    insights.push(`Hari ${formatDateID(worstProfit.tanggal)} menjadi kerugian terbesar dengan NPM ${formatPercent(worstProfit.npmPct)}.`);
  }

  if (summary.gpmNegativeDays > 0) {
    insights.push(`Terdapat ${summary.gpmNegativeDays} hari dengan GPM negatif dari total ${summary.totalDays} hari, perlu evaluasi harga jual atau BPP.`);
  }
  if (summary.npmNegativeDays > 0) {
    insights.push(`Terdapat ${summary.npmNegativeDays} hari dengan NPM negatif sehingga perlu dilakukan evaluasi biaya operasional.`);
  }

  const revenueTrend = trendLabel(records, "subtotal");
  const npmTrend = trendLabel(records, "npmPct");
  insights.push(`Trend revenue pada periode ini cenderung ${revenueTrend}, sementara trend margin bersih (NPM) cenderung ${npmTrend}.`);

  return insights;
}
```

- [ ] **Step 2: Tulis `test/analysis.test.mjs`**

```js
// test/analysis.test.mjs
import assert from "node:assert/strict";
import { computeSummary, generateInsights } from "../js/analysis.js";

const records = [
  { tanggal: new Date(2026, 5, 1), subtotal: 15455440, bpp: 22754421, overhead: 0, gpm: -7298981, gpmPct: -0.47, biayaOperasional: 2139886, npm: -9438867, npmPct: -0.61 },
  { tanggal: new Date(2026, 5, 2), subtotal: 35569400, bpp: 25399704, overhead: 2163000, gpm: 8006696, gpmPct: 0.23, biayaOperasional: 2374985, npm: 5631711, npmPct: 0.16 },
  { tanggal: new Date(2026, 5, 4), subtotal: 51930460, bpp: 23173987, overhead: 5150000, gpm: 23606473, gpmPct: 0.45, biayaOperasional: 3339050, npm: 20267423, npmPct: 0.39 },
  { tanggal: new Date(2026, 5, 13), subtotal: 32092110, bpp: 13060201, overhead: 26500000, gpm: -7468091, gpmPct: -0.23, biayaOperasional: 15924603, npm: -23392694, npmPct: -0.73 },
];

const summary = computeSummary(records);
assert.equal(summary.totalDays, 4);
assert.equal(summary.totalRevenue, 15455440 + 35569400 + 51930460 + 32092110);
assert.equal(summary.gpmNegativeDays, 2);
assert.equal(summary.npmNegativeDays, 2);
assert.ok(Math.abs(summary.avgRevenue - summary.totalRevenue / 4) < 1e-6);

const insights = generateInsights(records, summary);
assert.ok(Array.isArray(insights));
assert.ok(insights.length >= 5);
assert.ok(insights[0].includes("Revenue total"));
assert.ok(insights.some((s) => s.includes("13 Juni 2026") && s.includes("kerugian")));
assert.ok(insights.some((s) => s.includes("2 hari dengan NPM negatif")));

// Kasus kosong
const emptySummary = computeSummary([]);
assert.equal(emptySummary.totalDays, 0);
const emptyInsights = generateInsights([], emptySummary);
assert.equal(emptyInsights.length, 1);
assert.ok(emptyInsights[0].includes("Tidak ada data"));

console.log("analysis.test.mjs: semua assertion PASS");
```

- [ ] **Step 3: Jalankan test dan pastikan PASS**

Run: `node test/analysis.test.mjs`
Expected: output `analysis.test.mjs: semua assertion PASS`, exit code 0.

- [ ] **Step 4: Commit**

```bash
git add js/analysis.js test/analysis.test.mjs
git commit -m "feat: add analysis.js for summary aggregation and Indonesian insights"
```

---

## Task 6: `charts.js` — Grafik dual-axis interaktif (Chart.js)

**Files:**
- Create: `js/charts.js`
- Create: `test/manual/chart-preview.html`

**Interfaces:**
- Consumes: global `Chart` (Chart.js + zoom plugin dari CDN), array `NormalizedRecord` dari Task 4, `formatRupiah`/`formatPercent`/`formatDateID` dari Task 2.
- Produces (dipakai Task 7 `app.js`):
  - `createProfitabilityChart(canvasEl: HTMLCanvasElement, records: NormalizedRecord[], visibleMetrics: string[]): Chart`
  - `updateProfitabilityChart(chart: Chart, records: NormalizedRecord[], visibleMetrics: string[]): void`
  - `METRIC_CONFIG` (exported const, dipakai `app.js` untuk membangun checkbox filter dinamis jika perlu)

Chart.js tidak bisa dites otomatis di Node (butuh `<canvas>`/DOM). Task ini diverifikasi manual lewat file HTML standalone.

- [ ] **Step 1: Tulis `js/charts.js`**

```js
// js/charts.js
// Konstruksi Chart.js line chart dual-axis (Rupiah kiri, persen kanan) dengan zoom/pan.

/* global Chart */
import { formatRupiah, formatPercent, formatDateID } from "./utils.js";

export const METRIC_CONFIG = {
  revenue: { label: "Revenue", field: "subtotal", axis: "y-rupiah", color: "#4f7cff", type: "rupiah" },
  bpp: { label: "BPP", field: "bpp", axis: "y-rupiah", color: "#e5484d", type: "rupiah" },
  overhead: { label: "Overhead", field: "overhead", axis: "y-rupiah", color: "#f5a623", type: "rupiah" },
  gpm: { label: "GPM %", field: "gpmPct", axis: "y-percent", color: "#1fa971", type: "percent" },
  npm: { label: "NPM %", field: "npmPct", axis: "y-percent", color: "#8e5cf7", type: "percent" },
};

function buildDatasets(records, visibleMetrics) {
  return visibleMetrics
    .filter((key) => METRIC_CONFIG[key])
    .map((key) => {
      const cfg = METRIC_CONFIG[key];
      return {
        label: cfg.label,
        data: records.map((r) => r[cfg.field]),
        borderColor: cfg.color,
        backgroundColor: cfg.color,
        yAxisID: cfg.axis,
        tension: 0.3,
        spanGaps: true,
      };
    });
}

function buildOptions() {
  return {
    responsive: true,
    maintainAspectRatio: false,
    interaction: { mode: "index", intersect: false },
    plugins: {
      legend: { position: "top" },
      tooltip: {
        callbacks: {
          label(ctx) {
            const cfg = Object.values(METRIC_CONFIG).find((c) => c.label === ctx.dataset.label);
            const value = ctx.parsed.y;
            const formatted = cfg?.type === "percent" ? formatPercent(value) : formatRupiah(value);
            return `${ctx.dataset.label}: ${formatted}`;
          },
        },
      },
      zoom: {
        zoom: { wheel: { enabled: true }, pinch: { enabled: true }, mode: "x" },
        pan: { enabled: true, mode: "x" },
      },
    },
    scales: {
      x: { title: { display: true, text: "Tanggal" } },
      "y-rupiah": {
        type: "linear",
        position: "left",
        title: { display: true, text: "Nominal (Rp)" },
        ticks: { callback: (v) => formatRupiah(v) },
      },
      "y-percent": {
        type: "linear",
        position: "right",
        title: { display: true, text: "Persentase (%)" },
        grid: { drawOnChartArea: false },
        ticks: { callback: (v) => formatPercent(v) },
      },
    },
  };
}

/**
 * @param {HTMLCanvasElement} canvasEl
 * @param {object[]} records
 * @param {string[]} visibleMetrics kunci dari METRIC_CONFIG, mis. ["revenue","gpm","npm"]
 * @returns {Chart}
 */
export function createProfitabilityChart(canvasEl, records, visibleMetrics) {
  return new Chart(canvasEl, {
    type: "line",
    data: {
      labels: records.map((r) => formatDateID(r.tanggal)),
      datasets: buildDatasets(records, visibleMetrics),
    },
    options: buildOptions(),
  });
}

/** Update chart yang sudah ada (dipanggil ulang saat filter berubah), tanpa membuat instance baru. */
export function updateProfitabilityChart(chart, records, visibleMetrics) {
  chart.data.labels = records.map((r) => formatDateID(r.tanggal));
  chart.data.datasets = buildDatasets(records, visibleMetrics);
  chart.update();
}
```

- [ ] **Step 2: Tulis halaman preview manual `test/manual/chart-preview.html`**

```html
<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <title>Preview Chart</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.4/dist/chart.umd.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-zoom@2.0.1/dist/chartjs-plugin-zoom.min.js"></script>
  <style>body { font-family: sans-serif; } #chart-container { height: 420px; }</style>
</head>
<body>
  <h1>Preview: Grafik Dual-Axis Profitabilitas</h1>
  <p>Scroll mouse di area chart untuk zoom, drag untuk pan. Klik legend untuk toggle series.</p>
  <div id="chart-container"><canvas id="profitability-chart"></canvas></div>

  <script type="module">
    import { createProfitabilityChart } from "../../js/charts.js";

    const records = [
      { tanggal: new Date(2026, 5, 1), subtotal: 15455440, bpp: 22754421, overhead: 0, gpmPct: -0.47, npmPct: -0.61 },
      { tanggal: new Date(2026, 5, 2), subtotal: 35569400, bpp: 25399704, overhead: 2163000, gpmPct: 0.23, npmPct: 0.16 },
      { tanggal: new Date(2026, 5, 4), subtotal: 51930460, bpp: 23173987, overhead: 5150000, gpmPct: 0.45, npmPct: 0.39 },
      { tanggal: new Date(2026, 5, 13), subtotal: 32092110, bpp: 13060201, overhead: 26500000, gpmPct: -0.23, npmPct: -0.73 },
    ];

    createProfitabilityChart(
      document.getElementById("profitability-chart"),
      records,
      ["revenue", "bpp", "overhead", "gpm", "npm"]
    );
  </script>
</body>
</html>
```

- [ ] **Step 3: Verifikasi manual di browser**

Buka `test/manual/chart-preview.html` langsung di browser. Expected: line chart tampil dengan 5 series (Revenue/BPP/Overhead di sumbu kiri Rupiah, GPM%/NPM% di sumbu kanan persen), tooltip muncul saat hover menampilkan format Rupiah/persen, scroll wheel melakukan zoom, drag melakukan pan, klik item legend menyembunyikan/menampilkan series. Tidak ada error di console.

- [ ] **Step 4: Commit**

```bash
git add js/charts.js test/manual/chart-preview.html
git commit -m "feat: add charts.js for dual-axis interactive line chart"
```

---

## Task 7: `app.js` — Orkestrasi: upload, sheet picker, mode, filter, render

**Files:**
- Create: `js/app.js`

**Interfaces:**
- Consumes: seluruh modul Task 2–6 (`utils.js`, `excel.js`, `mapping.js`, `analysis.js`, `charts.js`) + elemen DOM dari Task 1.
- Produces: aplikasi berjalan penuh di browser (tidak ada modul lain yang bergantung pada `app.js`).

- [ ] **Step 1: Tulis `js/app.js`**

```js
// js/app.js
// Entry point aplikasi: wiring upload, sheet picker, mode switching, filter, dan render.

import { readWorkbookFromFile, extractSheets, isSupportedFile } from "./excel.js";
import { normalizeSheet } from "./mapping.js";
import { computeSummary, generateInsights } from "./analysis.js";
import { createProfitabilityChart, updateProfitabilityChart, METRIC_CONFIG } from "./charts.js";
import { formatRupiah, formatPercent, formatDateID, MONTHS_ID } from "./utils.js";

const state = {
  sheets: [], // [{sheetName, records, warnings}]
  selectedSheets: new Set(),
  mode: "single", // "single" | "combined"
  filters: { month: "", year: "", dateStart: "", dateEnd: "", metrics: ["revenue", "bpp", "overhead", "gpm", "npm"] },
  chart: null,
  lastInsights: [],
};

const el = (id) => document.getElementById(id);

function showSection(id, visible = true) {
  el(id).hidden = !visible;
}

function setLoading(isLoading) {
  showSection("loading-indicator", isLoading);
}

function showWarnings(messages) {
  const list = el("warning-list");
  list.innerHTML = "";
  if (messages.length === 0) {
    showSection("warning-banner", false);
    return;
  }
  messages.forEach((msg) => {
    const li = document.createElement("li");
    li.textContent = msg;
    list.appendChild(li);
  });
  showSection("warning-banner", true);
}

async function handleFiles(fileList) {
  const file = fileList[0];
  if (!file) return;
  if (!isSupportedFile(file)) {
    showWarnings([`Format file "${file.name}" tidak didukung. Gunakan .xlsx, .xls, atau .csv.`]);
    return;
  }

  setLoading(true);
  try {
    const workbook = await readWorkbookFromFile(file);
    const rawSheets = extractSheets(workbook);
    if (rawSheets.length === 0) {
      showWarnings(["File tidak berisi data (tidak ada sheet)."]);
      return;
    }

    const allWarnings = [];
    state.sheets = rawSheets.map((raw) => {
      const { records, warnings } = normalizeSheet(raw);
      allWarnings.push(...warnings);
      return { sheetName: raw.sheetName, records, warnings };
    });

    state.selectedSheets = new Set(
      state.sheets.filter((s) => s.records.length > 0).map((s) => s.sheetName)
    );

    showWarnings(allWarnings);
    renderSheetPicker();
    populateMonthYearFilters();
    showSection("controls-section", true);
    render();
  } catch (err) {
    showWarnings([`Gagal membaca file: ${err.message}`]);
  } finally {
    setLoading(false);
  }
}

function renderSheetPicker() {
  const container = el("sheet-picker");
  container.innerHTML = "";
  state.sheets.forEach((sheet) => {
    const label = document.createElement("label");
    const input = document.createElement("input");
    input.type = state.mode === "single" ? "radio" : "checkbox";
    input.name = "sheet-picker-input";
    input.value = sheet.sheetName;
    input.disabled = sheet.records.length === 0;
    input.checked = state.selectedSheets.has(sheet.sheetName) && (state.mode === "combined" || isFirstSelected(sheet.sheetName));
    input.addEventListener("change", () => onSheetSelectionChange(sheet.sheetName, input.checked));
    label.appendChild(input);
    label.append(` ${sheet.sheetName}${sheet.records.length === 0 ? " (tidak ada data)" : ""}`);
    container.appendChild(label);
  });
}

function isFirstSelected(sheetName) {
  return [...state.selectedSheets][0] === sheetName;
}

function onSheetSelectionChange(sheetName, checked) {
  if (state.mode === "single") {
    state.selectedSheets = new Set(checked ? [sheetName] : []);
  } else {
    if (checked) state.selectedSheets.add(sheetName);
    else state.selectedSheets.delete(sheetName);
  }
  render();
}

function populateMonthYearFilters() {
  const allRecords = state.sheets.flatMap((s) => s.records);
  const years = [...new Set(allRecords.map((r) => r.tanggal.getFullYear()))].sort();

  const monthSelect = el("filter-month");
  monthSelect.innerHTML = '<option value="">Semua</option>' +
    MONTHS_ID.map((m, i) => `<option value="${i}">${m}</option>`).join("");

  const yearSelect = el("filter-year");
  yearSelect.innerHTML = '<option value="">Semua</option>' +
    years.map((y) => `<option value="${y}">${y}</option>`).join("");
}

function getFilteredRecords() {
  const active = state.sheets.filter((s) => state.selectedSheets.has(s.sheetName));
  let records = active.flatMap((s) => s.records);

  const { month, year, dateStart, dateEnd } = state.filters;
  if (month !== "") records = records.filter((r) => r.tanggal.getMonth() === Number(month));
  if (year !== "") records = records.filter((r) => r.tanggal.getFullYear() === Number(year));
  if (dateStart) records = records.filter((r) => r.tanggal >= new Date(dateStart));
  if (dateEnd) records = records.filter((r) => r.tanggal <= new Date(dateEnd));

  return records.slice().sort((a, b) => a.tanggal - b.tanggal);
}

function renderSummaryCards(summary) {
  const container = el("summary-cards");
  const cards = [
    ["Total Revenue", formatRupiah(summary.totalRevenue)],
    ["Total GPM", `${formatRupiah(summary.totalGpm)} (${formatPercent(summary.totalGpmPct)})`, summary.totalGpm],
    ["Total NPM", `${formatRupiah(summary.totalNpm)} (${formatPercent(summary.totalNpmPct)})`, summary.totalNpm],
    ["Hari GPM Negatif", `${summary.gpmNegativeDays} dari ${summary.totalDays} hari`],
    ["Hari NPM Negatif", `${summary.npmNegativeDays} dari ${summary.totalDays} hari`],
    ["Average Revenue", formatRupiah(summary.avgRevenue)],
    ["Average GPM", formatRupiah(summary.avgGpm)],
    ["Average NPM", formatRupiah(summary.avgNpm)],
  ];

  container.innerHTML = cards.map(([title, value, signal]) => `
    <div class="summary-card">
      <div class="title">${title}</div>
      <div class="value${signal !== undefined ? (signal >= 0 ? " positive" : " negative") : ""}">${value}</div>
    </div>
  `).join("");
}

function renderInsights(insights) {
  state.lastInsights = insights;
  const list = el("insights-list");
  list.innerHTML = insights.map((text) => `<li>${text}</li>`).join("");
}

function render() {
  const records = getFilteredRecords();
  const hasData = records.length > 0;

  showSection("summary-cards", hasData);
  showSection("chart-container", hasData);
  showSection("insights-section", hasData);
  showSection("export-section", hasData);

  if (!hasData) return;

  const summary = computeSummary(records);
  renderSummaryCards(summary);
  renderInsights(generateInsights(records, summary));

  const canvas = el("profitability-chart");
  if (state.chart) {
    updateProfitabilityChart(state.chart, records, state.filters.metrics);
  } else {
    state.chart = createProfitabilityChart(canvas, records, state.filters.metrics);
  }
}

function wireUploadEvents() {
  const dropzone = el("dropzone");
  const fileInput = el("file-input");

  el("browse-button").addEventListener("click", () => fileInput.click());
  fileInput.addEventListener("change", (e) => handleFiles(e.target.files));

  dropzone.addEventListener("dragover", (e) => { e.preventDefault(); dropzone.classList.add("dragover"); });
  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("dragover");
    handleFiles(e.dataTransfer.files);
  });

  el("warning-close").addEventListener("click", () => showSection("warning-banner", false));
}

function wireModeToggle() {
  const buttons = document.querySelectorAll("#mode-toggle button");
  buttons.forEach((btn) => {
    btn.addEventListener("click", () => {
      buttons.forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.mode = btn.dataset.mode;
      if (state.mode === "single" && state.selectedSheets.size > 1) {
        state.selectedSheets = new Set([[...state.selectedSheets][0]]);
      }
      renderSheetPicker();
      render();
    });
  });
}

function wireFilters() {
  el("filter-month").addEventListener("change", (e) => { state.filters.month = e.target.value; render(); });
  el("filter-year").addEventListener("change", (e) => { state.filters.year = e.target.value; render(); });
  el("filter-date-start").addEventListener("change", (e) => { state.filters.dateStart = e.target.value; render(); });
  el("filter-date-end").addEventListener("change", (e) => { state.filters.dateEnd = e.target.value; render(); });

  document.querySelectorAll('#filter-metrics input[type="checkbox"]').forEach((cb) => {
    cb.addEventListener("change", () => {
      state.filters.metrics = [...document.querySelectorAll('#filter-metrics input[type="checkbox"]:checked')]
        .map((c) => c.dataset.metric)
        .filter((m) => METRIC_CONFIG[m]);
      render();
    });
  });
}

function wireTheme() {
  const stored = localStorage.getItem("theme");
  const prefersDark = window.matchMedia("(prefers-color-scheme: dark)").matches;
  const initial = stored || (prefersDark ? "dark" : "light");
  document.documentElement.dataset.theme = initial;
  el("theme-toggle").textContent = initial === "dark" ? "☀️" : "🌙";

  el("theme-toggle").addEventListener("click", () => {
    const next = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
    document.documentElement.dataset.theme = next;
    localStorage.setItem("theme", next);
    el("theme-toggle").textContent = next === "dark" ? "☀️" : "🌙";
  });
}

function initApp() {
  wireUploadEvents();
  wireModeToggle();
  wireFilters();
  wireTheme();
}

document.addEventListener("DOMContentLoaded", initApp);

export { state, getFilteredRecords }; // diekspos untuk dipakai export.js
```

- [ ] **Step 2: Verifikasi manual end-to-end di browser**

1. Buka `index.html` di browser.
2. Buat file Excel uji cepat (bisa pakai Google Sheets/Excel) meniru struktur `test/fixtures/build-fixtures.mjs` (grouped, 5 baris tanggal) lalu download sebagai `.xlsx`, ATAU gunakan file `JUNI.xlsx` asli milik user jika tersedia.
3. Upload via drag & drop, lalu via tombol "Pilih File" — keduanya harus memicu parsing dan menampilkan `#controls-section`, `#summary-cards`, chart, dan insight.
4. Pilih sheet lain (jika ada lebih dari satu), ganti mode ke "Gabungan", pilih beberapa sheet — dashboard harus re-render tanpa reload halaman.
5. Ubah filter bulan/tahun/rentang tanggal/metric — chart & summary cards & insight harus berubah reaktif.
6. Toggle dark/light mode — reload halaman, tema harus tetap tersimpan (dari `localStorage`).
Expected: tidak ada error di console, semua interaksi di atas berjalan sesuai deskripsi.

- [ ] **Step 3: Commit**

```bash
git add js/app.js
git commit -m "feat: add app.js orchestrating upload, filters, and rendering"
```

---

## Task 8: `export.js` — Export PNG, PDF, dan teks analisis

**Files:**
- Create: `js/export.js`
- Modify: `js/app.js` (wiring tombol export)
- Modify: `index.html` (tambah `<script>` jspdf/html2canvas sudah ada dari Task 1, tidak perlu diubah — cek ulang saja)

**Interfaces:**
- Consumes: global `html2canvas`, global `jspdf.jsPDF` (dari CDN), `state`/`getFilteredRecords` dari Task 7, elemen `#dashboard-root`, `#profitability-chart`.
- Produces: fungsi dipakai `app.js`:
  - `exportChartPNG(chart: Chart, filename?: string): void`
  - `exportDashboardPDF(dashboardEl: HTMLElement, filename?: string): Promise<void>`
  - `exportInsightsText(insights: string[], filename?: string): void`

- [ ] **Step 1: Tulis `js/export.js`**

```js
// js/export.js
// Export dashboard ke PNG, PDF, dan teks analisis.

/* global html2canvas, jspdf */

function triggerDownload(href, filename) {
  const a = document.createElement("a");
  a.href = href;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
}

/** Export chart Chart.js sebagai PNG. */
export function exportChartPNG(chart, filename = "grafik-profitabilitas.png") {
  const url = chart.toBase64Image("image/png", 1);
  triggerDownload(url, filename);
}

/** Export seluruh dashboard (summary + chart + insight) sebagai PDF satu halaman. */
export async function exportDashboardPDF(dashboardEl, filename = "dashboard-profitabilitas.pdf") {
  const canvas = await html2canvas(dashboardEl, { scale: 2, useCORS: true });
  const imgData = canvas.toDataURL("image/png");

  const { jsPDF } = jspdf;
  const pdf = new jsPDF({ orientation: "portrait", unit: "pt", format: "a4" });
  const pageWidth = pdf.internal.pageSize.getWidth();
  const imgHeight = (canvas.height * pageWidth) / canvas.width;

  let heightLeft = imgHeight;
  let position = 0;
  pdf.addImage(imgData, "PNG", 0, position, pageWidth, imgHeight);
  heightLeft -= pdf.internal.pageSize.getHeight();

  while (heightLeft > 0) {
    position = heightLeft - imgHeight;
    pdf.addPage();
    pdf.addImage(imgData, "PNG", 0, position, pageWidth, imgHeight);
    heightLeft -= pdf.internal.pageSize.getHeight();
  }

  pdf.save(filename);
}

/** Export daftar insight sebagai file teks .txt. */
export function exportInsightsText(insights, filename = "analisis-profitabilitas.txt") {
  const content = insights.map((line, i) => `${i + 1}. ${line}`).join("\n");
  const blob = new Blob([content], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  triggerDownload(url, filename);
  URL.revokeObjectURL(url);
}
```

- [ ] **Step 2: Wiring tombol export di `js/app.js`**

Tambahkan import di bagian atas `js/app.js`:

```js
import { exportChartPNG, exportDashboardPDF, exportInsightsText } from "./export.js";
```

Tambahkan fungsi baru dan panggil dari `initApp()`:

```js
function wireExportButtons() {
  el("export-png").addEventListener("click", () => {
    if (state.chart) exportChartPNG(state.chart);
  });
  el("export-pdf").addEventListener("click", async () => {
    await exportDashboardPDF(el("dashboard-root"));
  });
  el("export-txt").addEventListener("click", () => {
    exportInsightsText(state.lastInsights);
  });
}
```

Tambahkan pemanggilan `wireExportButtons();` di dalam `initApp()`, sejajar dengan `wireUploadEvents(); wireModeToggle(); wireFilters(); wireTheme();`.

- [ ] **Step 3: Verifikasi manual di browser**

1. Upload file uji (sama seperti Task 7), pastikan dashboard terisi.
2. Klik "Export PNG" — file `grafik-profitabilitas.png` terdownload, buka file, pastikan berisi chart yang sama dengan yang tampil.
3. Klik "Export PDF" — file `dashboard-profitabilitas.pdf` terdownload, buka file, pastikan berisi summary card + chart + insight dalam satu dokumen.
4. Klik "Export Analisis" — file `analisis-profitabilitas.txt` terdownload, buka file, pastikan berisi daftar kalimat insight bernomor.
Expected: ketiga export berhasil tanpa error console, konten sesuai apa yang tampil di dashboard saat tombol diklik (termasuk state filter yang aktif).

- [ ] **Step 4: Commit**

```bash
git add js/export.js js/app.js
git commit -m "feat: add export.js for PNG/PDF/text export and wire buttons"
```

---

## Task 9: Error handling — sheet/kolom/angka/tanggal tidak valid

**Files:**
- Create: `test/fixtures/build-error-fixtures.mjs`
- Create: `test/mapping-errors.test.mjs`
- Modify: `js/mapping.js` (perkuat pesan warning jika ditemukan gap dari Task 4)

**Interfaces:**
- Consumes: `normalizeSheet` dari Task 4.
- Produces: memastikan kontrak error dari desain (`docs/superpowers/specs/2026-07-27-profitability-dashboard-design.md` bagian "Error Handling") terpenuhi dengan test eksplisit.

- [ ] **Step 1: Tulis `test/fixtures/build-error-fixtures.mjs`**

```js
// test/fixtures/build-error-fixtures.mjs
import XLSX from "xlsx";

/** Sheet tanpa kolom TANGGAL/REVENUE sama sekali. */
export function buildMissingColumnsFixture() {
  const aoa = [
    ["NAMA", "KETERANGAN"],
    ["Budi", "Test"],
  ];
  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "TIDAK_VALID");
  return workbook;
}

/** Sheet dengan sebagian tanggal rusak/kosong. */
export function buildBadDatesFixture() {
  const aoa = [
    ["TANGGAL", "REVENUE", "BPP", "OVERHEAD", "GPM", "% GPM", "BIAYA OPERASIONAL", "NPM", "% NPM"],
    ["01/07/2026", 20000000, 12000000, 1000000, 7000000, "35%", 2000000, 5000000, "25%"],
    ["31/02/2026", 10000000, 6000000, 0, 4000000, "40%", 1000000, 3000000, "30%"], // tanggal invalid
    ["", 5000000, 3000000, 0, 2000000, "40%", 500000, 1500000, "30%"], // tanggal kosong
    ["03/07/2026", 22000000, 13000000, 900000, 8100000, "37%", 2100000, 6000000, "27%"],
  ];
  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "TANGGAL_RUSAK");
  return workbook;
}
```

- [ ] **Step 2: Tulis `test/mapping-errors.test.mjs`**

```js
// test/mapping-errors.test.mjs
import assert from "node:assert/strict";
import XLSX from "xlsx";
globalThis.XLSX = XLSX;

const { extractSheets } = await import("../js/excel.js");
const { normalizeSheet } = await import("../js/mapping.js");
const { buildMissingColumnsFixture, buildBadDatesFixture } = await import("./fixtures/build-error-fixtures.mjs");

// Kolom wajib tidak ditemukan
const [missingColsSheet] = extractSheets(buildMissingColumnsFixture());
const missingResult = normalizeSheet(missingColsSheet);
assert.equal(missingResult.records.length, 0);
assert.ok(missingResult.warnings[0].includes("TANGGAL"));

// Tanggal sebagian rusak -> baris itu dilewati, sisanya tetap diproses
const [badDatesSheet] = extractSheets(buildBadDatesFixture());
const badDatesResult = normalizeSheet(badDatesSheet);
assert.equal(badDatesResult.records.length, 2); // hanya 01/07 dan 03/07 yang valid
assert.ok(badDatesResult.warnings.some((w) => w.includes("2 baris dilewati")));

console.log("mapping-errors.test.mjs: semua assertion PASS");
```

- [ ] **Step 3: Jalankan test, perbaiki `js/mapping.js` jika ada gap**

Run: `node test/mapping-errors.test.mjs`
Expected: PASS. Jika pesan warning "kolom TANGGAL tidak ditemukan" tidak sesuai format assertion, sesuaikan string di `findHeaderRow`/`normalizeSheet` pada `js/mapping.js` (Task 4) agar konsisten — JANGAN duplikasi logika, edit di tempat asal.

- [ ] **Step 4: Verifikasi manual banner error di browser**

Upload file Excel yang sengaja dirusak (hapus kolom TANGGAL, atau isi beberapa tanggal dengan teks acak) melalui UI. Expected: `#warning-banner` muncul berisi pesan yang jelas per sheet, sheet bermasalah tetap tercantum di `#sheet-picker` namun checkbox/radio-nya disabled (karena `records.length === 0`), aplikasi tidak crash.

- [ ] **Step 5: Commit**

```bash
git add test/fixtures/build-error-fixtures.mjs test/mapping-errors.test.mjs
git commit -m "test: verify error handling for missing columns and invalid dates"
```

---

## Task 10: Verifikasi akhir end-to-end terhadap data JUNI.pdf

**Files:**
- (Tidak ada file baru — verifikasi manual menyeluruh)

**Interfaces:**
- Consumes: seluruh aplikasi (Task 1–9).

- [ ] **Step 1: Siapkan file Excel penuh setara JUNI.pdf**

Jika user memiliki file `JUNI.xlsx` asli, gunakan itu. Jika tidak, rekonstruksi manual di Excel/Google Sheets mengikuti layout grouped (lihat `test/fixtures/build-fixtures.mjs` Task 3 sebagai referensi struktur) untuk seluruh 30 hari data pada `JUNI.pdf`, lalu simpan sebagai `.xlsx`.

- [ ] **Step 2: Upload dan verifikasi angka TOTAL**

Upload file tersebut ke dashboard (mode Per Sheet, tanpa filter tanggal). Bandingkan kartu summary dengan baris TOTAL di `JUNI.pdf`:
- Total Revenue harus mendekati `Rp 923.365.941` (ditampilkan sebagai `Rp 923,4 jt`)
- Total GPM % harus `27%`
- Total NPM % harus `8%`
- Hari GPM Negatif harus `9 dari 31 hari` (dari referensi gambar dashboard yang dilampirkan user) — jika sheet hanya berisi 30 hari Juni, jumlah pastinya divalidasi manual dengan menghitung baris GPM negatif di PDF (01, 06, 10, 13, 19, 20, 27 = periksa ulang manual saat data lengkap tersedia).

Expected: selisih pembulatan format tampilan (`Rp 923,4 jt` vs `923.365.941`) wajar, tapi angka dasar (sebelum diformat) harus identik dengan sumber PDF.

- [ ] **Step 3: Verifikasi insight otomatis**

Baca daftar insight yang dihasilkan, pastikan kalimat seperti:
- Hari revenue tertinggi/terendah sesuai data (cek manual dari PDF)
- Hari kerugian NPM terbesar menyebut tanggal 13 Juni (NPM -73%) atau 27 Juni (NPM -77%) sesuai data aktual yang diupload — sesuaikan ekspektasi dengan file yang benar-benar diupload.

- [ ] **Step 4: Verifikasi responsif & tema**

Resize browser ke lebar mobile (~375px) — layout `.card-grid` harus tetap terbaca (grid wrap), chart tidak overflow horizontal. Toggle dark mode — semua card, chart, dan teks tetap kontras terbaca.

- [ ] **Step 5: Commit (jika ada perbaikan bug ditemukan selama verifikasi)**

Jika langkah 1–4 menemukan bug, perbaiki di file terkait (`js/mapping.js`, `js/analysis.js`, dll.), lalu:

```bash
git add -A
git commit -m "fix: address issues found during end-to-end verification against JUNI data"
```

Jika tidak ada bug ditemukan, tidak perlu commit — lanjut ke selesai.

---

## Self-Review Checklist (sudah diverifikasi penulis plan)

- **Cakupan spec**: Upload (Task 1,7), parsing seluruh sheet + deteksi header (Task 3,4), Mode 1/Mode 2 (Task 7), Summary cards (Task 5,7), Grafik dual-axis+zoom+pan+tooltip+legend+responsive (Task 6), Filter sheet/bulan/tahun/rentang/metric (Task 7), Insight otomatis Bahasa Indonesia (Task 5), Export PNG/PDF/teks (Task 8), UI glassmorphism+dark/light+animasi (Task 1), Struktur folder modular ES6 (Task 1–8), Alias mapping kolom (Task 4), Error handling (Task 4, Task 9) — semua tercakup.
- **Placeholder scan**: tidak ada "TBD"/"implement later" — semua step berisi kode nyata atau instruksi verifikasi manual konkret.
- **Konsistensi tipe/nama**: `NormalizedRecord` dipakai konsisten di Task 4/5/6/7 dengan field yang sama persis (`tanggal, omzetUmum, omzetUmumPct, omzetReguler, omzetRegulerPct, subtotal, bpp, overhead, gpm, gpmPct, biayaOperasional, npm, npmPct, sheetName`); fungsi `formatRupiah/formatPercent/formatDateID` dari Task 2 dipakai identik di Task 5, 6, 7 tanpa re-implementasi.
