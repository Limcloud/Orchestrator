/**
 * Acción vRO : com.tam/base64ToMimeAttachment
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
 * Nota: usa el tipo nativo de vRO ByteBuffer, que recibe directamente el contenido
 * en Base64 y lo guarda como binario en MimeAttachment.buffer.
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

var attachment = new MimeAttachment();
attachment.name = String(fileName).trim();
attachment.mimeType = (mimeType && String(mimeType).length > 0) ? String(mimeType) : XLSX_MIME;

try {
    // ByteBuffer decodifica el Base64 y conserva el contenido binario del archivo
    attachment.buffer = new ByteBuffer(cleanBase64);
} catch (e) {
    throw "base64ToMimeAttachment: no se pudo convertir el contenido Base64 a ByteBuffer " +
          "para el adjunto '" + attachment.name + "'. Detalle: " + e;
}

if (!attachment.buffer) {
    throw "base64ToMimeAttachment: el adjunto '" + attachment.name + "' quedó sin contenido.";
}

// Tamaño decodificado calculado a partir del Base64 (no depende de propiedades de ByteBuffer)
var padding = (cleanBase64.match(/=+$/) || [""])[0].length;
var decodedBytes = Math.floor(cleanBase64.length * 3 / 4) - padding;

System.log("Adjunto creado: " + attachment.name + " (" + decodedBytes + " bytes, " + attachment.mimeType + ")");

return attachment;
