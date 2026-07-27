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
