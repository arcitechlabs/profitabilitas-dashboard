// js/utils.js
// Utilitas parsing angka/tanggal format Indonesia dan formatter tampilan.

const MONTHS_ID = [
  "Januari", "Februari", "Maret", "April", "Mei", "Juni",
  "Juli", "Agustus", "September", "Oktober", "November", "Desember",
];

export function isBlank(value) {
  return value === null || value === undefined || String(value).trim() === "";
}

/**
 * Parse angka format Indonesia: "923.365.941", "-7.298.981", "47%",
 * "5.699.625,50", atau angka JS native (dari cell numerik Excel).
 * Mengembalikan NaN jika tidak bisa di-parse.
 */
export function parseIndonesianNumber(raw) {
  if (typeof raw === "number") return raw;
  if (isBlank(raw)) return NaN;

  let str = String(raw).trim();
  const isPercent = str.endsWith("%");
  if (isPercent) str = str.slice(0, -1).trim();

  const isNegative = /^-|^\(.*\)$/.test(str);
  str = str.replace(/^\(|\)$/g, "").replace(/^-/, "");

  // Format ID: '.' pemisah ribuan, ',' pemisah desimal.
  str = str.replace(/\./g, "").replace(/,/g, ".");

  let value = parseFloat(str);
  if (Number.isNaN(value)) return NaN;
  if (isNegative) value = -value;
  if (isPercent) value = value / 100;
  return value;
}

/**
 * Parse tanggal format "DD/MM/YYYY" atau Date object yang sudah valid.
 * Mengembalikan null jika tidak valid.
 */
export function parseIndonesianDate(raw) {
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) return raw;
  if (isBlank(raw)) return null;

  const str = String(raw).trim();
  const match = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) return null;

  const [, day, month, year] = match.map(Number);
  const date = new Date(year, month - 1, day);
  const valid =
    date.getFullYear() === year &&
    date.getMonth() === month - 1 &&
    date.getDate() === day;
  return valid ? date : null;
}

/**
 * Konversi Excel date serial number (basis 1899-12-30) ke Date JS LOCAL midnight.
 * Serial dihitung sebagai instant UTC lalu diproyeksikan ulang ke komponen
 * tahun/bulan/tanggal LOCAL, supaya konsisten dengan parseIndonesianDate()
 * yang membangun tanggal via `new Date(year, month-1, day)` (LOCAL midnight).
 * Tanpa ini, di timezone UTC-negatif hasilnya bisa mundur satu hari, dan di
 * timezone UTC-positif filter tanggal bisa salah exclude satu hari.
 */
export function excelSerialToDate(serial) {
  const utc = new Date(Math.round((serial - 25569) * 86400 * 1000));
  return new Date(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate());
}

/** Format Rupiah singkat: 923400000 -> "Rp 923,4 jt". */
export function formatRupiah(value) {
  if (!Number.isFinite(value)) return "-";
  const abs = Math.abs(value);
  const sign = value < 0 ? "-" : "";

  if (abs >= 1_000_000_000) return `${sign}Rp ${(abs / 1_000_000_000).toFixed(1).replace(".", ",")} M`;
  if (abs >= 1_000_000) return `${sign}Rp ${(abs / 1_000_000).toFixed(1).replace(".", ",")} jt`;
  if (abs >= 1_000) return `${sign}Rp ${(abs / 1_000).toFixed(1).replace(".", ",")} rb`;
  return `${sign}Rp ${abs.toFixed(0)}`;
}

/** Format persentase: 0.27 -> "27%", -0.61 -> "-61%". */
export function formatPercent(value, digits = 0) {
  if (!Number.isFinite(value)) return "-";
  return `${(value * 100).toFixed(digits)}%`;
}

/** Format tanggal Indonesia: Date(2026,5,27) -> "27 Juni 2026". */
export function formatDateID(date) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return "-";
  return `${date.getDate()} ${MONTHS_ID[date.getMonth()]} ${date.getFullYear()}`;
}

export { MONTHS_ID };
