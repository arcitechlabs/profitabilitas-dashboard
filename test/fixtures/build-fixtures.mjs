// test/fixtures/build-fixtures.mjs
// Helper untuk membangun workbook SheetJS sintetis dipakai di test excel.js dan mapping.js.
import XLSX from "xlsx";

/** Sheet flat: satu baris per tanggal, tanpa merge. */
export function buildFlatFixture() {
  const aoa = [
    ["TANGGAL", "REVENUE", "BPP", "OVERHEAD", "GPM", "% GPM", "BIAYA OPERASIONAL", "NPM", "% NPM"],
    ["01/07/2026", 20000000, 12000000, 1000000, 7000000, "35%", 2000000, 5000000, "25%"],
    ["02/07/2026", 25000000, 15000000, 500000, 9500000, "38%", 2500000, 7000000, "28%"],
    ["TOTAL", 45000000, 27000000, 1500000, 16500000, "37%", 4500000, 12000000, "27%"],
  ];
  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "JULI");
  return workbook;
}

/**
 * Sheet grouped (layout JUNI.pdf): 2 baris per tanggal (OMZET UMUM / OMZET REGULER),
 * kolom TANGGAL/SUBTOTAL/BPP/OVERHEAD/GPM/%GPM/BIAYA OPERASIONAL/NPM/%NPM di-merge vertikal.
 * Data 5 hari pertama ditranskrip dari JUNI.pdf (01/06/2026 - 05/06/2026).
 */
export function buildGroupedFixture() {
  const header = ["TANGGAL", "REVENUE", "TOTAL", "% REVENUE", "SUBTOTAL", "BPP", "OVERHEAD", "GPM", "% GPM", "BIAYA OPERASIONAL", "NPM", "% NPM"];
  const days = [
    { tgl: "01/06/2026", umum: 4325000, umumPct: "28%", reguler: 11130440, regulerPct: "72%", subtotal: 15455440, bpp: 22754421, overhead: 0, gpm: -7298981, gpmPct: "-47%", ops: 2139886, npm: -9438867, npmPct: "-61%" },
    { tgl: "02/06/2026", umum: 2606000, umumPct: "7%", reguler: 32963400, regulerPct: "93%", subtotal: 35569400, bpp: 25399704, overhead: 2163000, gpm: 8006696, gpmPct: "23%", ops: 2374985, npm: 5631711, npmPct: "16%" },
    { tgl: "03/06/2026", umum: 3759000, umumPct: "12%", reguler: 28694420, regulerPct: "88%", subtotal: 32453420, bpp: 23194621, overhead: 708000, gpm: 8550799, gpmPct: "26%", ops: 3060636, npm: 5490163, npmPct: "17%" },
    { tgl: "04/06/2026", umum: 23615000, umumPct: "45%", reguler: 28315460, regulerPct: "55%", subtotal: 51930460, bpp: 23173987, overhead: 5150000, gpm: 23606473, gpmPct: "45%", ops: 3339050, npm: 20267423, npmPct: "39%" },
    { tgl: "05/06/2026", umum: 9782000, umumPct: "22%", reguler: 34354540, regulerPct: "78%", subtotal: 44136540, bpp: 26559677, overhead: 2050000, gpm: 15526863, gpmPct: "35%", ops: 3863239, npm: 11663624, npmPct: "26%" },
  ];

  const aoa = [header];
  const merges = [];
  days.forEach((d, i) => {
    const r1 = 1 + i * 2; // baris OMZET UMUM
    const r2 = r1 + 1;    // baris OMZET REGULER
    aoa.push([d.tgl, "OMZET UMUM", d.umum, d.umumPct, d.subtotal, d.bpp, d.overhead, d.gpm, d.gpmPct, d.ops, d.npm, d.npmPct]);
    aoa.push(["", "OMZET REGULER", d.reguler, d.regulerPct, "", "", "", "", "", "", "", ""]);
    [0, 4, 5, 6, 7, 8, 9, 10, 11].forEach((col) => {
      merges.push({ s: { r: r1, c: col }, e: { r: r2, c: col } });
    });
  });
  aoa.push(["TOTAL", "", "", "", 179545260, 121082409, 8071000, 50392790, "28%", 13777776, 33613904, "19%"]);

  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  sheet["!merges"] = merges;
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "JUNI");
  return workbook;
}

/** Sheet kosong untuk uji error handling. */
export function buildEmptyFixture() {
  const sheet = XLSX.utils.aoa_to_sheet([]);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "KOSONG");
  return workbook;
}
