// js/mapping.js
// Deteksi header, alias mapping, forward-fill merged cell, dan normalisasi
// dua kemungkinan layout Excel (flat / grouped) menjadi record seragam.

import { parseIndonesianNumber, parseIndonesianDate, excelSerialToDate, isBlank } from "./utils.js";

const HEADER_ALIASES = {
  tanggal: ["TANGGAL", "TGL", "DATE"],
  revenue: ["REVENUE", "SUBTOTAL", "OMZET", "TOTAL REVENUE"],
  bpp: ["BPP", "HPP", "COGS"],
  overhead: ["OVERHEAD", "OH"],
  gpm: ["GPM"],
  gpmPct: ["% GPM", "GPM %", "GPM PERSEN"],
  biayaOperasional: ["BIAYA OPERASIONAL", "OPEX", "BIAYA OPS"],
  npm: ["NPM"],
  npmPct: ["% NPM", "NPM %", "NPM PERSEN"],
  revenueLabel: ["REVENUE"], // kolom label "OMZET UMUM"/"OMZET REGULER" di layout grouped
  revenueTotal: ["TOTAL"],
  revenuePct: ["% REVENUE"],
};

const SUMMARY_ROW_LABELS = ["TOTAL", "AVERAGE", "AVERAGE TOTAL", "AVERAGE OMZET UMUM", "AVERAGE OMZET REGULAR", "AVERAGE OMZET REGULER"];

function normalizeHeader(str) {
  return String(str).trim().toUpperCase().replace(/\s+/g, " ");
}

function resolveField(headerText) {
  const normalized = normalizeHeader(headerText);
  for (const [field, aliases] of Object.entries(HEADER_ALIASES)) {
    if (aliases.includes(normalized)) return field;
  }
  return null;
}

/** Cari baris header: baris pertama yang mengandung minimal kolom TANGGAL dan salah satu kolom nominal. */
function findHeaderRow(aoa) {
  for (let r = 0; r < aoa.length; r++) {
    const fields = aoa[r].map(resolveField);
    if (fields.includes("tanggal") && (fields.includes("revenue") || fields.includes("bpp"))) {
      return r;
    }
  }
  return -1;
}

/** Forward-fill nilai merged-cell dari sudut kiri-atas ke seluruh range merge, menghasilkan grid padat baru. */
function fillMerges(aoa, merges) {
  const grid = aoa.map((row) => [...row]);
  for (const { s, e } of merges) {
    const value = grid[s.r]?.[s.c];
    for (let r = s.r; r <= e.r; r++) {
      for (let c = s.c; c <= e.c; c++) {
        if (!grid[r]) grid[r] = [];
        grid[r][c] = value;
      }
    }
  }
  return grid;
}

function isSummaryRow(row, tanggalCol) {
  const label = normalizeHeader(row[tanggalCol] ?? "");
  return SUMMARY_ROW_LABELS.some((s) => label === s || label.startsWith(s));
}

function parseDateCell(raw) {
  if (typeof raw === "number") return excelSerialToDate(raw);
  return parseIndonesianDate(raw);
}

const FINANCIAL_FIELDS = ["subtotal", "bpp", "overhead", "gpm", "npm"];

/** True jika seluruh field finansial utama record berupa NaN (data numerik gagal di-parse). */
function isAllNumericInvalid(record) {
  return FINANCIAL_FIELDS.every((field) => Number.isNaN(record[field]));
}

/**
 * @param {{sheetName: string, aoa: any[][], merges: Array}} sheetData
 * @returns {{records: object[], warnings: string[]}}
 */
export function normalizeSheet({ sheetName, aoa, merges }) {
  const warnings = [];
  if (!aoa || aoa.length === 0) {
    return { records: [], warnings: [`Sheet "${sheetName}" kosong.`] };
  }

  const headerRowIdx = findHeaderRow(aoa);
  if (headerRowIdx === -1) {
    return { records: [], warnings: [`Sheet "${sheetName}": kolom TANGGAL dan/atau REVENUE tidak ditemukan.`] };
  }

  const grid = fillMerges(aoa, merges);
  const headerRow = grid[headerRowIdx];
  const colIndex = {};
  headerRow.forEach((cell, idx) => {
    const field = resolveField(cell);
    if (field && !(field in colIndex)) colIndex[field] = idx;
  });

  // Catatan: alias "REVENUE" dipakai baik oleh field `revenue` (layout flat) maupun
  // `revenueLabel` (layout grouped, kolom berisi teks "OMZET UMUM"/"OMZET REGULER").
  // resolveField() mengembalikan match pertama (field `revenue`, karena urutan
  // HEADER_ALIASES), jadi kolom "REVENUE" selalu awalnya diklaim sebagai `revenue`
  // meski layout-nya grouped. Deteksi grouped di sini via kolom TOTAL + % REVENUE + SUBTOTAL
  // yang berhasil ter-resolve, lalu reassign: kolom "REVENUE" jadi label, kolom
  // "SUBTOTAL" jadi nilai revenue yang sebenarnya.
  if (colIndex.revenueTotal !== undefined && colIndex.revenuePct !== undefined) {
    const subtotalIdx = headerRow.findIndex((c) => normalizeHeader(c) === "SUBTOTAL");
    if (subtotalIdx !== -1) {
      colIndex.revenueLabel = colIndex.revenue;
      colIndex.revenue = subtotalIdx;
    }
  }

  const tanggalCol = colIndex.tanggal;
  const hasGroupedLabel = colIndex.revenueLabel !== undefined && colIndex.revenueTotal !== undefined;

  const dataRows = grid.slice(headerRowIdx + 1).filter((row) => row.some((c) => !isBlank(c)));

  const records = [];
  let skipped = 0;

  if (hasGroupedLabel) {
    // Layout grouped: kelompokkan baris berdasarkan tanggal yang identik setelah forward-fill.
    let i = 0;
    while (i < dataRows.length) {
      const row = dataRows[i];
      if (isSummaryRow(row, tanggalCol)) { i++; continue; }

      const tanggal = parseDateCell(row[tanggalCol]);
      if (!tanggal) { skipped++; i++; continue; }

      const group = [row];
      let j = i + 1;
      while (j < dataRows.length) {
        const nextTanggal = parseDateCell(dataRows[j][tanggalCol]);
        const sameGroup = nextTanggal && nextTanggal.getTime() === tanggal.getTime();
        if (!sameGroup) break;
        group.push(dataRows[j]);
        j++;
      }

      let omzetUmum = NaN, omzetUmumPct = NaN, omzetReguler = NaN, omzetRegulerPct = NaN;
      for (const r of group) {
        const label = normalizeHeader(r[colIndex.revenueLabel] ?? "");
        const total = parseIndonesianNumber(r[colIndex.revenueTotal]);
        const pct = colIndex.revenuePct !== undefined ? parseIndonesianNumber(r[colIndex.revenuePct]) : NaN;
        if (label.includes("UMUM")) { omzetUmum = total; omzetUmumPct = pct; }
        else if (label.includes("REGULER") || label.includes("REGULAR")) { omzetReguler = total; omzetRegulerPct = pct; }
      }

      records.push({
        tanggal,
        omzetUmum, omzetUmumPct, omzetReguler, omzetRegulerPct,
        subtotal: parseIndonesianNumber(row[colIndex.revenue]),
        bpp: parseIndonesianNumber(row[colIndex.bpp]),
        overhead: parseIndonesianNumber(row[colIndex.overhead]),
        gpm: parseIndonesianNumber(row[colIndex.gpm]),
        gpmPct: parseIndonesianNumber(row[colIndex.gpmPct]),
        biayaOperasional: parseIndonesianNumber(row[colIndex.biayaOperasional]),
        npm: parseIndonesianNumber(row[colIndex.npm]),
        npmPct: parseIndonesianNumber(row[colIndex.npmPct]),
        sheetName,
      });
      i = j;
    }
  } else {
    // Layout flat: satu baris = satu record.
    for (const row of dataRows) {
      if (isSummaryRow(row, tanggalCol)) continue;
      const tanggal = parseDateCell(row[tanggalCol]);
      if (!tanggal) { skipped++; continue; }

      records.push({
        tanggal,
        omzetUmum: NaN, omzetUmumPct: NaN, omzetReguler: NaN, omzetRegulerPct: NaN,
        subtotal: parseIndonesianNumber(row[colIndex.revenue]),
        bpp: parseIndonesianNumber(row[colIndex.bpp]),
        overhead: parseIndonesianNumber(row[colIndex.overhead]),
        gpm: parseIndonesianNumber(row[colIndex.gpm]),
        gpmPct: parseIndonesianNumber(row[colIndex.gpmPct]),
        biayaOperasional: parseIndonesianNumber(row[colIndex.biayaOperasional]),
        npm: parseIndonesianNumber(row[colIndex.npm]),
        npmPct: parseIndonesianNumber(row[colIndex.npmPct]),
        sheetName,
      });
    }
  }

  // Baris yang tanggalnya valid tapi SELURUH field finansial gagal di-parse
  // (NaN) tetap dipertahankan di `records` (tidak dikecualikan, konsisten
  // dengan perilaku sebelumnya dan supaya downstream Number.isFinite guard di
  // analysis.js tetap bisa memfilter dengan aman), tapi diberi peringatan
  // eksplisit di sini karena sebelumnya baris seperti ini hilang secara diam-diam.
  const invalidNumberRows = records.filter(isAllNumericInvalid).length;

  if (skipped > 0) {
    warnings.push(`Sheet "${sheetName}": ${skipped} baris dilewati karena tanggal tidak valid.`);
  }
  if (invalidNumberRows > 0) {
    warnings.push(`Sheet "${sheetName}": ${invalidNumberRows} baris memiliki data numerik yang tidak valid.`);
  }
  if (records.length === 0) {
    warnings.push(`Sheet "${sheetName}": tidak ada record valid yang bisa diekstrak.`);
  }

  return { records, warnings };
}
