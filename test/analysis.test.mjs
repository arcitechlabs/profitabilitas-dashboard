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
