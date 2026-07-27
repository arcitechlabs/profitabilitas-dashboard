// test/mapping.test.mjs
import assert from "node:assert/strict";
import XLSX from "xlsx";
globalThis.XLSX = XLSX;

const { extractSheets } = await import("../js/excel.js");
const { normalizeSheet } = await import("../js/mapping.js");
const { buildFlatFixture, buildGroupedFixture, buildGroupedFixtureWithNumericDates, buildGroupedFixtureWithBlankSpacerRow, buildEmptyFixture } = await import("./fixtures/build-fixtures.mjs");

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

// --- Grouped layout dengan TANGGAL berupa Excel numeric date serial ---
// Regresi untuk excelSerialToDate: sebelum fix, tanggal ini bisa meleset satu
// hari di timezone non-UTC (lihat js/utils.js).
const [groupedNumericSheet] = extractSheets(buildGroupedFixtureWithNumericDates());
const groupedNumericResult = normalizeSheet(groupedNumericSheet);
assert.equal(groupedNumericResult.warnings.length, 0);
assert.equal(groupedNumericResult.records.length, 2);
assert.equal(groupedNumericResult.records[0].tanggal.getTime(), new Date(2026, 5, 1).getTime());
assert.equal(groupedNumericResult.records[0].subtotal, 15455440);
assert.equal(groupedNumericResult.records[1].tanggal.getTime(), new Date(2026, 5, 2).getTime());
assert.equal(groupedNumericResult.records[1].subtotal, 35569400);

// --- Grouped layout dengan baris kosong (spacer) sebelum header ---
// Regresi Important #3: blankrows:false di excel.js akan membuang baris
// spacer dari AOA sehingga indeks `!merges` (absolut) desinkron dari grid,
// membuat fillMerges() mengisi cell yang salah dan merusak omzetReguler.
const [spacerSheet] = extractSheets(buildGroupedFixtureWithBlankSpacerRow());
const spacerResult = normalizeSheet(spacerSheet);
assert.equal(spacerResult.warnings.length, 0);
assert.equal(spacerResult.records.length, 2);
assert.equal(spacerResult.records[0].tanggal.getTime(), new Date(2026, 5, 1).getTime());
assert.equal(spacerResult.records[0].omzetUmum, 4325000);
assert.equal(spacerResult.records[0].omzetReguler, 11130440);
assert.equal(spacerResult.records[0].subtotal, 15455440);
assert.equal(spacerResult.records[1].omzetReguler, 32963400);

// --- Empty sheet ---
const [emptySheet] = extractSheets(buildEmptyFixture());
const emptyResult = normalizeSheet(emptySheet);
assert.equal(emptyResult.records.length, 0);
assert.ok(emptyResult.warnings[0].includes("kosong"));

console.log("mapping.test.mjs: semua assertion PASS");
