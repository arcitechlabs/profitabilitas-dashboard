// js/export.js
// Export dashboard ke PNG, PDF, dan teks analisis.

/* global html2canvas, jspdf */

function triggerDownload(href, filename) {
  const a = document.createElement("a");
  a.href = href;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
}

/** Export chart Chart.js sebagai PNG. */
export function exportChartPNG(chart, filename = "grafik-profitabilitas.png") {
  const url = chart.toBase64Image("image/png", 1);
  triggerDownload(url, filename);
}

/** Export seluruh dashboard (summary + chart + insight) sebagai PDF satu halaman. */
export async function exportDashboardPDF(dashboardEl, filename = "dashboard-profitabilitas.pdf") {
  const canvas = await html2canvas(dashboardEl, { scale: 2, useCORS: true });
  const imgData = canvas.toDataURL("image/png");

  const { jsPDF } = jspdf;
  const pdf = new jsPDF({ orientation: "portrait", unit: "pt", format: "a4" });
  const pageWidth = pdf.internal.pageSize.getWidth();
  const imgHeight = (canvas.height * pageWidth) / canvas.width;

  let heightLeft = imgHeight;
  let position = 0;
  pdf.addImage(imgData, "PNG", 0, position, pageWidth, imgHeight);
  heightLeft -= pdf.internal.pageSize.getHeight();

  while (heightLeft > 0) {
    position = heightLeft - imgHeight;
    pdf.addPage();
    pdf.addImage(imgData, "PNG", 0, position, pageWidth, imgHeight);
    heightLeft -= pdf.internal.pageSize.getHeight();
  }

  pdf.save(filename);
}

/** Export daftar insight sebagai file teks .txt. */
export function exportInsightsText(insights, filename = "analisis-profitabilitas.txt") {
  const content = insights.map((line, i) => `${i + 1}. ${line}`).join("\n");
  const blob = new Blob([content], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  triggerDownload(url, filename);
  // Defer revoke: a.click() is synchronous in current browsers, but revoking
  // the object URL synchronously right after is a known-flaky pattern (some
  // browsers/extensions may still be reading the blob asynchronously).
  setTimeout(() => URL.revokeObjectURL(url), 0);
}
