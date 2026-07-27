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
