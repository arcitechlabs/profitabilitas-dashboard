// test/fixtures/build-juni-full.mjs
// Membangun JUNI.xlsx lengkap (30 hari, 01/06/2026 - 30/06/2026) dari data JUNI.pdf
// untuk verifikasi end-to-end Task 10 (angka TOTAL harus cocok dengan PDF asli).
import XLSX from "xlsx";
import fs from "node:fs";

const header = ["TANGGAL", "REVENUE", "TOTAL", "% REVENUE", "SUBTOTAL", "BPP", "OVERHEAD", "GPM", "% GPM", "BIAYA OPERASIONAL", "NPM", "% NPM"];

const days = [
  { tgl: "01/06/2026", umum: 4325000, umumPct: "28%", reguler: 11130440, regulerPct: "72%", subtotal: 15455440, bpp: 22754421, overhead: 0, gpm: -7298981, gpmPct: "-47%", ops: 2139886, npm: -9438867, npmPct: "-61%" },
  { tgl: "02/06/2026", umum: 2606000, umumPct: "7%", reguler: 32963400, regulerPct: "93%", subtotal: 35569400, bpp: 25399704, overhead: 2163000, gpm: 8006696, gpmPct: "23%", ops: 2374985, npm: 5631711, npmPct: "16%" },
  { tgl: "03/06/2026", umum: 3759000, umumPct: "12%", reguler: 28694420, regulerPct: "88%", subtotal: 32453420, bpp: 23194621, overhead: 708000, gpm: 8550799, gpmPct: "26%", ops: 3060636, npm: 5490163, npmPct: "17%" },
  { tgl: "04/06/2026", umum: 23615000, umumPct: "45%", reguler: 28315460, regulerPct: "55%", subtotal: 51930460, bpp: 23173987, overhead: 5150000, gpm: 23606473, gpmPct: "45%", ops: 3339050, npm: 20267423, npmPct: "39%" },
  { tgl: "05/06/2026", umum: 9782000, umumPct: "22%", reguler: 34354540, regulerPct: "78%", subtotal: 44136540, bpp: 26559677, overhead: 2050000, gpm: 15526863, gpmPct: "35%", ops: 3863239, npm: 11663624, npmPct: "26%" },
  { tgl: "06/06/2026", umum: 31656000, umumPct: "62%", reguler: 19667760, regulerPct: "38%", subtotal: 51323760, bpp: 24886381, overhead: 24505000, gpm: 1932379, gpmPct: "4%", ops: 21922844, npm: -19990465, npmPct: "-39%" },
  { tgl: "07/06/2026", umum: 26361000, umumPct: "69%", reguler: 13975720, regulerPct: "31%", subtotal: 40336720, bpp: 18526744, overhead: 4520000, gpm: 17289976, gpmPct: "43%", ops: 2255643, npm: 15034333, npmPct: "37%" },
  { tgl: "08/06/2026", umum: 966000, umumPct: "6%", reguler: 15669640, regulerPct: "94%", subtotal: 16635640, bpp: 15350936, overhead: 792000, gpm: 492704, gpmPct: "3%", ops: 1787766, npm: -1295062, npmPct: "-8%" },
  { tgl: "09/06/2026", umum: 832000, umumPct: "5%", reguler: 15865440, regulerPct: "95%", subtotal: 16697440, bpp: 12815733, overhead: 567000, gpm: 3314707, gpmPct: "20%", ops: 1053436, npm: 2261271, npmPct: "14%" },
  { tgl: "10/06/2026", umum: 4961000, umumPct: "24%", reguler: 15518580, regulerPct: "76%", subtotal: 20479580, bpp: 20441430, overhead: 5130000, gpm: -5091850, gpmPct: "-25%", ops: 2690850, npm: -7782700, npmPct: "-38%" },
  { tgl: "11/06/2026", umum: 27039000, umumPct: "61%", reguler: 15974090, regulerPct: "39%", subtotal: 43013090, bpp: 15828934, overhead: 3637000, gpm: 23547156, gpmPct: "55%", ops: 11935827, npm: 11611329, npmPct: "27%" },
  { tgl: "12/06/2026", umum: 3852000, umumPct: "19%", reguler: 15856170, regulerPct: "81%", subtotal: 19708170, bpp: 13053545, overhead: 955000, gpm: 5699625, gpmPct: "29%", ops: 6161541, npm: -461916, npmPct: "-2%" },
  { tgl: "13/06/2026", umum: 22495000, umumPct: "70%", reguler: 9597110, regulerPct: "30%", subtotal: 32092110, bpp: 13060201, overhead: 26500000, gpm: -7468091, gpmPct: "-23%", ops: 15924603, npm: -23392694, npmPct: "-73%" },
  { tgl: "14/06/2026", umum: 20429000, umumPct: "80%", reguler: 5198390, regulerPct: "20%", subtotal: 25627390, bpp: 15267894, overhead: 700000, gpm: 9659496, gpmPct: "38%", ops: 2563685, npm: 7095811, npmPct: "28%" },
  { tgl: "15/06/2026", umum: 5551000, umumPct: "27%", reguler: 15169100, regulerPct: "73%", subtotal: 20720100, bpp: 13122272, overhead: 827600, gpm: 6770228, gpmPct: "33%", ops: 3264303, npm: 3505925, npmPct: "17%" },
  { tgl: "16/06/2026", umum: 16243000, umumPct: "68%", reguler: 7717520, regulerPct: "32%", subtotal: 23960520, bpp: 12024807, overhead: 0, gpm: 11935713, gpmPct: "50%", ops: 1919638, npm: 10016075, npmPct: "42%" },
  { tgl: "17/06/2026", umum: 4750000, umumPct: "17%", reguler: 15768350, regulerPct: "83%", subtotal: 20518350, bpp: 12068557, overhead: 1339000, gpm: 7110793, gpmPct: "35%", ops: 3354317, npm: 3756476, npmPct: "18%" },
  { tgl: "18/06/2026", umum: 5285000, umumPct: "25%", reguler: 15396470, regulerPct: "75%", subtotal: 20681470, bpp: 9842428, overhead: 4660000, gpm: 6179042, gpmPct: "30%", ops: 8730986, npm: -2551944, npmPct: "-12%" },
  { tgl: "19/06/2026", umum: 0, umumPct: "0%", reguler: 15726410, regulerPct: "100%", subtotal: 15726410, bpp: 17663028, overhead: 846000, gpm: -2782618, gpmPct: "-18%", ops: 2180264, npm: -4962882, npmPct: "-32%" },
  { tgl: "20/06/2026", umum: 35875000, umumPct: "82%", reguler: 9087870, regulerPct: "18%", subtotal: 44962870, bpp: 18134548, overhead: 24712000, gpm: 2116322, gpmPct: "5%", ops: 18863235, npm: -16746913, npmPct: "-37%" },
  { tgl: "21/06/2026", umum: 10055000, umumPct: "66%", reguler: 5229950, regulerPct: "34%", subtotal: 15284950, bpp: 9224034, overhead: 0, gpm: 6060916, gpmPct: "40%", ops: 529000, npm: 5531916, npmPct: "36%" },
  { tgl: "22/06/2026", umum: 12690000, umumPct: "33%", reguler: 19925880, regulerPct: "67%", subtotal: 32615880, bpp: 17842763, overhead: 1450000, gpm: 13323117, gpmPct: "41%", ops: 4365255, npm: 8957862, npmPct: "27%" },
  { tgl: "23/06/2026", umum: 9679000, umumPct: "25%", reguler: 27039040, regulerPct: "75%", subtotal: 36718040, bpp: 20152706, overhead: 4535500, gpm: 12029834, gpmPct: "33%", ops: 2509735, npm: 9520099, npmPct: "26%" },
  { tgl: "24/06/2026", umum: 18969000, umumPct: "43%", reguler: 19785040, regulerPct: "57%", subtotal: 38754040, bpp: 20118143, overhead: 899000, gpm: 17736897, gpmPct: "46%", ops: 2517981, npm: 15218916, npmPct: "39%" },
  { tgl: "25/06/2026", umum: 11110000, umumPct: "37%", reguler: 19141180, regulerPct: "63%", subtotal: 30251180, bpp: 22139324, overhead: 620000, gpm: 7491856, gpmPct: "25%", ops: 2679510, npm: 4812346, npmPct: "16%" },
  { tgl: "26/06/2026", umum: 9540000, umumPct: "32%", reguler: 25360760, regulerPct: "73%", subtotal: 34900760, bpp: 17501210, overhead: 541000, gpm: 16858550, gpmPct: "48%", ops: 1781102, npm: 15077448, npmPct: "43%" },
  { tgl: "27/06/2026", umum: 29876000, umumPct: "86%", reguler: 11810820, regulerPct: "28%", subtotal: 41686820, bpp: 21875948, overhead: 29026400, gpm: -9215528, gpmPct: "-22%", ops: 22953687, npm: -32169215, npmPct: "-77%" },
  { tgl: "28/06/2026", umum: 19865000, umumPct: "65%", reguler: 10856340, regulerPct: "35%", subtotal: 30721340, bpp: 14400118, overhead: 100000, gpm: 16221222, gpmPct: "53%", ops: 1651384, npm: 14569838, npmPct: "47%" },
  { tgl: "29/06/2026", umum: 8616000, umumPct: "31%", reguler: 19302960, regulerPct: "69%", subtotal: 27918960, bpp: 22729188, overhead: 1054000, gpm: 4135772, gpmPct: "15%", ops: 1536349, npm: 2599423, npmPct: "9%" },
  { tgl: "30/06/2026", umum: 14038000, umumPct: "33%", reguler: 28447091, regulerPct: "67%", subtotal: 42485091, bpp: 21123745, overhead: 600000, gpm: 20761346, gpmPct: "49%", ops: 15672181, npm: 5089165, npmPct: "12%" },
];

const aoa = [header];
const merges = [];
days.forEach((d, i) => {
  const r1 = 1 + i * 2;
  const r2 = r1 + 1;
  aoa.push([d.tgl, "OMZET UMUM", d.umum, d.umumPct, d.subtotal, d.bpp, d.overhead, d.gpm, d.gpmPct, d.ops, d.npm, d.npmPct]);
  aoa.push(["", "OMZET REGULER", d.reguler, d.regulerPct, "", "", "", "", "", "", "", ""]);
  [0, 4, 5, 6, 7, 8, 9, 10, 11].forEach((col) => {
    merges.push({ s: { r: r1, c: col }, e: { r: r2, c: col } });
  });
});

// Baris TOTAL persis dari JUNI.pdf
aoa.push(["TOTAL", "", "", "", 923365941, 528577027, 148587500, 246201414, "27%", 175582918, 70618496, "8%"]);

const sheet = XLSX.utils.aoa_to_sheet(aoa);
sheet["!merges"] = merges;
const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(workbook, sheet, "JUNI");

// Verifikasi cross-check subtotal 30 hari terhadap TOTAL row PDF sebelum ditulis ke file
const sumSubtotal = days.reduce((a, d) => a + d.subtotal, 0);
const sumGpm = days.reduce((a, d) => a + d.gpm, 0);
const sumNpm = days.reduce((a, d) => a + d.npm, 0);
console.log("Cross-check 30 hari vs TOTAL PDF:");
console.log("  Sum Subtotal:", sumSubtotal, "vs PDF 923365941 ->", sumSubtotal === 923365941 ? "MATCH" : "MISMATCH");
console.log("  Sum GPM:", sumGpm, "vs PDF 246201414 ->", sumGpm === 246201414 ? "MATCH" : "MISMATCH");
console.log("  Sum NPM:", sumNpm, "vs PDF 70618496 ->", sumNpm === 70618496 ? "MATCH" : "MISMATCH");

fs.mkdirSync("test/manual", { recursive: true });
XLSX.writeFile(workbook, "test/manual/JUNI-full.xlsx");
console.log("Ditulis ke test/manual/JUNI-full.xlsx");
