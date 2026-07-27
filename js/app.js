// js/app.js
// Entry point aplikasi: wiring upload, sheet picker, mode switching, filter, dan render.

import { readWorkbookFromFile, extractSheets, isSupportedFile } from "./excel.js";
import { normalizeSheet } from "./mapping.js";
import { computeSummary, generateInsights } from "./analysis.js";
import { createProfitabilityChart, updateProfitabilityChart, METRIC_CONFIG } from "./charts.js";
import { formatRupiah, formatPercent, formatDateID, MONTHS_ID } from "./utils.js";
import { exportChartPNG, exportDashboardPDF, exportInsightsText } from "./export.js";

const state = {
  sheets: [], // [{sheetName, records, warnings}]
  selectedSheets: new Set(),
  mode: "single", // "single" | "combined"
  filters: { month: "", year: "", dateStart: "", dateEnd: "", metrics: ["revenue", "bpp", "overhead", "gpm", "npm"] },
  chart: null,
  lastInsights: [],
};

const el = (id) => document.getElementById(id);

// Parse a "YYYY-MM-DD" date-only string (from <input type="date">) as LOCAL
// midnight, matching how r.tanggal is constructed in js/mapping.js
// (new Date(year, month-1, day)). Using `new Date(string)` directly would
// parse as UTC midnight per the ES spec, causing an off-by-one exclusion
// for timezones ahead of UTC.
function parseLocalDate(dateStr) {
  const [y, m, d] = dateStr.split("-").map(Number);
  return new Date(y, m - 1, d);
}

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
    state.sheets = [];
    state.selectedSheets = new Set();
    render();
    return;
  }

  setLoading(true);
  try {
    const workbook = await readWorkbookFromFile(file);
    const rawSheets = extractSheets(workbook);
    if (rawSheets.length === 0) {
      showWarnings(["File tidak berisi data (tidak ada sheet)."]);
      state.sheets = [];
      state.selectedSheets = new Set();
      render();
      return;
    }

    const allWarnings = [];
    state.sheets = rawSheets.map((raw) => {
      const { records, warnings } = normalizeSheet(raw);
      allWarnings.push(...warnings);
      return { sheetName: raw.sheetName, records, warnings };
    });

    const eligibleSheets = state.sheets.filter((s) => s.records.length > 0);
    state.selectedSheets = new Set(
      state.mode === "single"
        ? eligibleSheets.slice(0, 1).map((s) => s.sheetName)
        : eligibleSheets.map((s) => s.sheetName)
    );

    showWarnings(allWarnings);
    renderSheetPicker();
    populateMonthYearFilters();
    showSection("controls-section", true);
    render();
  } catch (err) {
    showWarnings([`Gagal membaca file: ${err.message}`]);
    state.sheets = [];
    state.selectedSheets = new Set();
    render();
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
  if (dateStart) records = records.filter((r) => r.tanggal >= parseLocalDate(dateStart));
  if (dateEnd) records = records.filter((r) => r.tanggal <= parseLocalDate(dateEnd));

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
      const previousMode = state.mode;
      buttons.forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.mode = btn.dataset.mode;
      if (state.mode === "single" && state.selectedSheets.size > 1) {
        state.selectedSheets = new Set([[...state.selectedSheets][0]]);
      } else if (state.mode === "combined" && previousMode === "single") {
        state.selectedSheets = new Set(
          state.sheets.filter((s) => s.records.length > 0).map((s) => s.sheetName)
        );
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

function wireExportButtons() {
  el("export-png").addEventListener("click", () => {
    if (state.chart) exportChartPNG(state.chart);
  });
  el("export-pdf").addEventListener("click", async () => {
    const button = el("export-pdf");
    button.disabled = true;
    setLoading(true);
    try {
      await exportDashboardPDF(el("export-capture-area"));
    } catch (err) {
      showWarnings([`Gagal membuat PDF: ${err.message}`]);
    } finally {
      setLoading(false);
      button.disabled = false;
    }
  });
  el("export-txt").addEventListener("click", () => {
    exportInsightsText(state.lastInsights);
  });
}

function initApp() {
  wireUploadEvents();
  wireModeToggle();
  wireFilters();
  wireTheme();
  wireExportButtons();
}

document.addEventListener("DOMContentLoaded", initApp);

export { state, getFilteredRecords }; // diekspos untuk dipakai export.js
