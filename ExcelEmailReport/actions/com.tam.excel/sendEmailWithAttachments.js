/**
 * Acción vRO : com.tam.excel/sendEmailWithAttachments
 * Runtime    : JavaScript (Rhino) - Plug-in Mail
 *
 * Envía un correo HTML con uno o más adjuntos (MimeAttachment), tomando la
 * configuración SMTP de un Configuration Element.
 *
 * Inputs:
 *   mailConfig  (ConfigurationElement)  Config. SMTP (ver configurations/ExcelReportMailConfig.xml).
 *                                       También es compatible con "Aria Automation Mail Configuration".
 *   toAddress   (string)                Destinatarios separados por coma. Si viene vacío se usa
 *                                       el atributo defaultRecipients del Configuration Element.
 *   ccAddress   (string)                Opcional. Copia, separados por coma
 *   bccAddress  (string)                Opcional. Copia oculta, separados por coma
 *   subject     (string)                Asunto
 *   htmlBody    (string)                Cuerpo HTML
 *   attachments (Array/MimeAttachment)  Adjuntos
 *
 * Return type: void
 */

function attr(name) {
    if (!mailConfig) return null;
    var a = mailConfig.getAttributeWithKey(name);
    return (a && a.value !== null && a.value !== undefined && String(a.value).length > 0) ? a.value : null;
}

function firstAttr(names) {
    for (var i = 0; i < names.length; i++) {
        var v = attr(names[i]);
        if (v !== null) return v;
    }
    return null;
}

function normalizeList(list) {
    if (!list) return "";
    return String(list).split(/[;,]/)
        .map(function (s) { return s.trim(); })
        .filter(function (s) { return s.length > 0; })
        .join(",");
}

if (!mailConfig) {
    throw "sendEmailWithAttachments: el input 'mailConfig' es obligatorio.";
}

var to = normalizeList(toAddress) || normalizeList(firstAttr(["defaultRecipients"]));
if (!to) {
    throw "sendEmailWithAttachments: no hay destinatarios (toAddress vacío y sin defaultRecipients).";
}

var tlsProtocol = firstAttr(["tlsProtocol"]) || "TLSv1.2";
var message = new EmailMessage(tlsProtocol);

var smtpHost = firstAttr(["smtpHost"]);
var smtpPort = firstAttr(["smtpPort"]);
var username = firstAttr(["username", "smtpUsername"]);
var password = firstAttr(["password", "smtpPassword"]);
var fromName = firstAttr(["fromName"]);
var fromAddress = firstAttr(["fromAddress"]);
var useStartTls = firstAttr(["useStartTls", "UseStartTls"]);
var useSsl = firstAttr(["useSsl", "UseSsl"]);

if (smtpHost) message.smtpHost = smtpHost;
if (smtpPort) message.smtpPort = Number(smtpPort);
if (username) message.username = username;
if (password) message.password = password;
if (fromName) message.fromName = fromName;
if (fromAddress) message.fromAddress = fromAddress;
if (useStartTls === true || String(useStartTls) === "true") message.useStartTls = true;
if (useSsl === true || String(useSsl) === "true") message.useSsl = true;

message.toAddress = to;
var cc = normalizeList(ccAddress);
var bcc = normalizeList(bccAddress);
if (cc) message.ccAddress = cc;
if (bcc) message.bccAddress = bcc;

message.subject = subject ? String(subject) : "Reporte generado por Aria Orchestrator";
message.addMimePart(htmlBody ? String(htmlBody) : "", "text/html; charset=UTF-8");

var count = 0;
if (attachments) {
    for (var i = 0; i < attachments.length; i++) {
        var att = attachments[i];
        if (!att) continue;
        message.addMimePart(att, att.mimeType);
        System.log("Adjuntando: " + att.name);
        count++;
    }
}

System.log("Enviando correo vía " + message.smtpHost + ":" + message.smtpPort +
           " | de: " + message.fromAddress + " | para: " + to +
           (cc ? " | cc: " + cc : "") + " | adjuntos: " + count);

message.sendMessage();

System.log("Correo enviado correctamente.");
