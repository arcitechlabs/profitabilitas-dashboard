// test/mapping-errors.test.mjs
import assert from "node:assert/strict";
import XLSX from "xlsx";
globalThis.XLSX = XLSX;

const { extractSheets } = await import("../js/excel.js");
const { normalizeSheet } = await import("../js/mapping.js");
const { buildMissingColumnsFixture, buildBadDatesFixture, buildBadNumbersFixture } = await import("./fixtures/build-error-fixtures.mjs");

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

// Baris dengan tanggal valid tapi semua kolom nominal tidak bisa di-parse (NaN semua)
// tetap dipertahankan sebagai record (tidak dihapus), tapi harus memicu warning eksplisit.
const [badNumbersSheet] = extractSheets(buildBadNumbersFixture());
const badNumbersResult = normalizeSheet(badNumbersSheet);
assert.equal(badNumbersResult.records.length, 3); // tetap 3 record, tidak ada yang dihapus
assert.ok(Number.isNaN(badNumbersResult.records[1].subtotal));
assert.ok(Number.isNaN(badNumbersResult.records[1].npm));
assert.ok(badNumbersResult.warnings.some((w) => w.includes("1 baris memiliki data numerik yang tidak valid")));

console.log("mapping-errors.test.mjs: semua assertion PASS");
