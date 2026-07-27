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
