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

// excelSerialToDate (serial 46200 == 27/06/2026 di Excel/1900 date system)
const d = excelSerialToDate(46200);
assert.equal(d.getFullYear(), 2026);
assert.equal(d.getMonth(), 5);
assert.equal(d.getDate(), 27);

// excelSerialToDate harus menghasilkan LOCAL midnight yang identik dengan
// parseIndonesianDate untuk tanggal yang sama, tidak terpengaruh timezone
// runner (regresi: sebelumnya dibangun sebagai UTC-midnight instant, yang di
// timezone UTC-negatif seperti America/New_York menghasilkan getDate()===26
// alih-alih 27). Jalankan `TZ=America/New_York node test/utils.test.mjs`
// untuk memverifikasi fix ini.
assert.equal(
  excelSerialToDate(46200).getTime(),
  parseIndonesianDate("27/06/2026").getTime()
);
assert.equal(excelSerialToDate(46200).getHours(), 0); // harus LOCAL midnight, bukan UTC midnight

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
