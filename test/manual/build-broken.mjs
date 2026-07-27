import XLSX from "xlsx";
const aoa = [["NAMA", "KETERANGAN"], ["Budi", "Test"]];
const sheet = XLSX.utils.aoa_to_sheet(aoa);
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, sheet, "TIDAK_VALID");
XLSX.writeFile(wb, "test/manual/broken.xlsx");
console.log("written");
