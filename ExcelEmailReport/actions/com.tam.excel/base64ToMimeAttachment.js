/**
 * Acción vRO : com.tam.excel/base64ToMimeAttachment
 * Runtime    : JavaScript (Rhino)
 *
 * Convierte el contenido Base64 devuelto por la acción PowerShell
 * generateExcelReport en un MimeAttachment binario listo para adjuntar
 * a un EmailMessage.
 *
 * Inputs:
 *   base64Content (string) Contenido del archivo en Base64 (obligatorio)
 *   fileName      (string) Nombre del adjunto, ej. Reporte.xlsx (obligatorio)
 *   mimeType      (string) Opcional. Default: tipo MIME de .xlsx
 *
 * Return type: MimeAttachment
 *
 * Nota: usa java.util.Base64 a través de "Packages" (igual que parseCsvToArray).
 * Requiere la propiedad del sistema com.vmware.scripting.javascript.allow-native-object = true
 * (Control Center > System Properties) si su instancia aún no la tiene habilitada.
 */

var XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

if (!base64Content || String(base64Content).length === 0) {
    throw "base64ToMimeAttachment: el input 'base64Content' es obligatorio.";
}
if (!fileName || String(fileName).trim().length === 0) {
    throw "base64ToMimeAttachment: el input 'fileName' es obligatorio.";
}

// Eliminar saltos de línea/espacios que algunos sistemas insertan en Base64
var cleanBase64 = String(base64Content).replace(/\s+/g, "");

var bytes;
try {
    var Base64 = Packages.java.util.Base64;
    bytes = Base64.getDecoder().decode(cleanBase64);
} catch (e) {
    throw "base64ToMimeAttachment: no se pudo decodificar el Base64 con java.util.Base64. " +
          "Verifique que el acceso a objetos Java esté habilitado " +
          "(com.vmware.scripting.javascript.allow-native-object). Detalle: " + e;
}

if (!bytes || bytes.length === 0) {
    throw "base64ToMimeAttachment: el contenido decodificado está vacío.";
}

var attachment = new MimeAttachment();
attachment.name = String(fileName).trim();
attachment.mimeType = (mimeType && String(mimeType).length > 0) ? String(mimeType) : XLSX_MIME;
attachment.buffer = bytes; // contenido binario (byte[])

System.log("Adjunto creado: " + attachment.name + " (" + bytes.length + " bytes, " + attachment.mimeType + ")");

return attachment;
