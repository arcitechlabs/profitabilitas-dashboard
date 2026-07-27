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
