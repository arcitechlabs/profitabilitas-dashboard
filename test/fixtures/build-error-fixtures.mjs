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

/** Sheet dengan tanggal valid tapi satu baris seluruh field finansialnya tidak bisa di-parse jadi angka. */
export function buildBadNumbersFixture() {
  const aoa = [
    ["TANGGAL", "REVENUE", "BPP", "OVERHEAD", "GPM", "% GPM", "BIAYA OPERASIONAL", "NPM", "% NPM"],
    ["01/07/2026", 20000000, 12000000, 1000000, 7000000, "35%", 2000000, 5000000, "25%"],
    // Baris ini tanggalnya valid tapi semua kolom nominal berisi teks acak -> NaN semua.
    ["02/07/2026", "N/A", "N/A", "N/A", "N/A", "N/A", "N/A", "N/A", "N/A"],
    ["03/07/2026", 22000000, 13000000, 900000, 8100000, "37%", 2100000, 6000000, "27%"],
  ];
  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "ANGKA_RUSAK");
  return workbook;
}
