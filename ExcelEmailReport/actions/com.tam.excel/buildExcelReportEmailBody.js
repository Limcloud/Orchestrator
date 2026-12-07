/**
 * Acción vRO : com.tam.excel/buildExcelReportEmailBody
 * Runtime    : JavaScript (Rhino)
 *
 * Construye el cuerpo HTML del correo que acompaña al reporte de Excel.
 *
 * Inputs:
 *   reportTitle (string)     Título del reporte
 *   description (string)     Opcional. Texto descriptivo adicional
 *   excelResult (Properties) Resultado de generateExcelReport
 *
 * Return type: string (HTML)
 */

function prop(p, key) {
    if (!p) return null;
    try {
        var v = p.get(key);
        if (v !== null && v !== undefined) return v;
    } catch (e) {}
    return p[key];
}

function escapeHtml(text) {
    return String(text === null || text === undefined ? "" : text)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
}

function formatSize(bytes) {
    var n = Number(bytes) || 0;
    if (n < 1024) return n + " B";
    if (n < 1024 * 1024) return (n / 1024).toFixed(1) + " KB";
    return (n / (1024 * 1024)).toFixed(2) + " MB";
}

var title = reportTitle ? String(reportTitle) : "Reporte";
var fileNameText = prop(excelResult, "fileName") || "reporte.xlsx";
var sizeText = formatSize(prop(excelResult, "sizeBytes"));
var rowCount = prop(excelResult, "rowCount") || 0;
var sheets = prop(excelResult, "sheets") || [];
var sheetList = [];
for (var i = 0; i < sheets.length; i++) {
    sheetList.push(String(sheets[i]));
}

var body = "";
body += "<div style='font-family:Arial,sans-serif;max-width:800px;margin:0 auto;'>";

// Header
body += "<div style='background:#2c3e50;padding:20px 30px;border-radius:8px 8px 0 0;'>";
body += "<h2 style='color:#ffffff;margin:0;font-size:20px;'>📊 " + escapeHtml(title) + "</h2>";
body += "<p style='color:#95a5a6;margin:5px 0 0 0;font-size:13px;'>Reporte generado el " + new Date().toLocaleString() + "</p>";
body += "</div>";

// Summary
body += "<div style='background:#27ae60;padding:15px 30px;'>";
body += "<p style='color:#ffffff;margin:0;font-size:15px;'>Se adjunta el archivo <strong>" + escapeHtml(fileNameText) + "</strong></p>";
body += "</div>";

// Details
body += "<div style='background:#ffffff;border:1px solid #dde1e7;border-top:none;border-radius:0 0 8px 8px;padding:20px;'>";
if (description && String(description).length > 0) {
    body += "<p style='color:#555;font-size:14px;margin:0 0 15px 0;'>" + escapeHtml(description) + "</p>";
}
body += "<table style='width:100%;border-collapse:collapse;font-size:13px;'>";
var rows = [
    ["Archivo", fileNameText],
    ["Tamaño", sizeText],
    ["Hojas", sheetList.length > 0 ? sheetList.join(", ") : "-"],
    ["Filas de datos", rowCount]
];
for (var r = 0; r < rows.length; r++) {
    var bg = (r % 2 === 0) ? "#ffffff" : "#f9fafb";
    body += "<tr style='background:" + bg + ";'>";
    body += "<td style='padding:11px 15px;color:#2c3e50;font-weight:bold;border-bottom:1px solid #eee;width:35%;'>" + escapeHtml(rows[r][0]) + "</td>";
    body += "<td style='padding:11px 15px;color:#555;border-bottom:1px solid #eee;'>" + escapeHtml(rows[r][1]) + "</td>";
    body += "</tr>";
}
body += "</table>";
body += "<p style='color:#95a5a6;font-size:11px;margin:20px 0 0 0;'>Este correo fue generado automáticamente por VMware Aria Orchestrator.</p>";
body += "</div>";
body += "</div>";

return body;
