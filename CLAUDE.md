# CLAUDE.md

Guía del repositorio **Orchestrator**: código fuente de workflows, acciones y paquetes de
VMware Aria Orchestrator (vRO) 8.x del equipo TAM.

## Estructura del repositorio

| Ruta | Contenido |
|------|-----------|
| Archivos sin extensión en la raíz (`emailBody`, `parseCsvToArray`, `CreateDNSRecord`, …) | Scripts de acciones o scriptable tasks (JavaScript o PowerShell) copiados desde vRO |
| `Packages/*.package` | Paquetes exportados desde vRO (ZIP firmados con el certificado de la instancia) |
| `vROExcel.zip` | Prueba de concepto original: `handler.ps1` + `Modules/ImportExcel/7.8.10` |
| `ExcelEmailReport/` | Solución completa para generar Excel con PowerShell y enviarlo por correo (ver abajo) |

### Convenciones

- Comentarios, mensajes de log y errores en **español**.
- Acciones PowerShell: `function Handler($context, $inputs)`, `$ErrorActionPreference = 'Stop'`,
  validación de inputs al inicio y `throw` con mensajes claros.
- Acciones JavaScript: validar inputs, usar `System.log` / `System.warn`; se permite
  `Packages.java.*` (la instancia tiene habilitado el acceso a objetos Java).
- Correos HTML con el estilo de `emailBody` (header `#2c3e50`, tablas con filas alternadas).
- Los `.package` van firmados: se versiona el **código fuente** y el paquete exportado se
  actualiza en `Packages/` después de crear los elementos en vRO.

---

## Trabajo realizado: Reporte Excel por correo (`ExcelEmailReport/`)

### Objetivo

Permitir que cualquier workflow de vRO genere un archivo Excel (`.xlsx`) usando el módulo
externo de PowerShell **ImportExcel** (empaquetado dentro de la acción, sin instalar nada en
el appliance) y lo envíe como adjunto por correo.

### Flujo

```
Obtener datos (JSON) → generateExcelReport (PowerShell + ImportExcel) → Base64
  → base64ToMimeAttachment → MimeAttachment
  → buildExcelReportEmailBody → HTML
  → sendEmailWithAttachments → correo con el .xlsx adjunto
```

### Elementos creados (módulo `com.tam`)

| Elemento | Archivo | Descripción |
|---|---|---|
| Acción `generateExcelReport` | `ExcelEmailReport/actions/com.tam/generateExcelReport/handler.ps1` | PowerShell 7.4, tipo ZIP. Crea el `.xlsx` desde JSON (una o varias hojas), como tabla con filtros, encabezado fijo y ancho de columnas calculado. Devuelve `Properties` con `fileName`, `base64`, `sizeBytes`, `sheets`, `rowCount` |
| Acción `base64ToMimeAttachment` | `ExcelEmailReport/actions/com.tam/base64ToMimeAttachment.js` | Decodifica el Base64 con `java.util.Base64` y crea un `MimeAttachment` binario |
| Acción `buildExcelReportEmailBody` | `ExcelEmailReport/actions/com.tam/buildExcelReportEmailBody.js` | Cuerpo HTML con el resumen del archivo |
| Acción `sendEmailWithAttachments` | `ExcelEmailReport/actions/com.tam/sendEmailWithAttachments.js` | Envía el correo con adjuntos usando un Configuration Element SMTP |
| Acción `getVmInventoryRows` | `ExcelEmailReport/actions/com.tam/getVmInventoryRows.js` | Fuente de datos de ejemplo: inventario de VMs de los vCenter |
| Configuration Element `ExcelReportMailConfig` | `ExcelEmailReport/configurations/ExcelReportMailConfig.xml` | SMTP: host, puerto, credenciales, TLS, remitente, destinatarios por defecto |
| Workflow `Generar Reporte Excel y Enviar por Correo` | `ExcelEmailReport/workflows/GenerarReporteExcelYEnviarCorreo.xml` | Orquesta todo el flujo en 5 scriptable tasks |
| Script de build | `ExcelEmailReport/build/build-bundle.sh` | Genera `ExcelEmailReport/dist/generateExcelReport.zip` (handler + ImportExcel) |
| Datos de prueba | `ExcelEmailReport/samples/*.json` | Ejemplos de una hoja y de varias hojas |

El detalle de inputs, tipos y orden de parámetros de cada acción está en
`ExcelEmailReport/README.md`.

### Decisiones técnicas

- **ImportExcel dentro del ZIP de la acción** (no instalado en el appliance): la acción es
  portable entre ambientes y no depende de acceso a PowerShell Gallery desde vRO.
- **Base64 como intercambio** entre PowerShell y JavaScript: las acciones Polyglot solo
  devuelven tipos serializables; JavaScript reconstruye el binario.
- **Sin AutoFit nativo**: el contenedor Linux de vRO no tiene `libgdiplus`, así que el ancho
  de columnas se calcula manualmente.
- **`sendEmailWithAttachments` compatible** con el Configuration Element existente
  *Aria Automation Mail Configuration* (`username`, `password`, `UseStartTls`).

### Estado y pendientes

- ⚠️ La acción PowerShell **no se ha ejecutado todavía** en un vRO real; las acciones
  JavaScript y los scripts del workflow solo tienen validación de sintaxis.
- ⚠️ Validar en DEV que `MimeAttachment.buffer` acepta el `byte[]` y que el `.xlsx` llega
  íntegro (se abre sin errores en Excel).
- Los XML del workflow y del Configuration Element son la **referencia** para crearlos en el
  cliente de vRO; no son un paquete importable.

---

## Paso a paso para implementar en Producción

> Recomendado: ejecutar primero todos los pasos en DEV/QA, validar la prueba del paso 7 y
> solo entonces repetir en PROD (o importar el paquete exportado desde DEV, paso 8).

### 1. Prerrequisitos

- [ ] Aria Orchestrator 8.x con el runtime **PowerShell 7.4** (Polyglot) habilitado.
- [ ] Plug-in **Mail** activo y salida desde vRO hacia el servidor SMTP (puerto 25/465/587 permitido en firewall).
- [ ] Cuenta SMTP (o relay autorizado) y dirección remitente aprobadas para PROD.
- [ ] Propiedad del sistema `com.vmware.scripting.javascript.allow-native-object = true`
      (Control Center → System Properties). Ya es necesaria para `parseCsvToArray`; verificar en PROD.
- [ ] Plug-in **vCenter** configurado (solo si se usa `getVmInventoryRows`).
- [ ] Ventana de cambio aprobada y respaldo: exportar el paquete `com.tam` actual de PROD antes de modificarlo.

### 2. Construir el ZIP de la acción PowerShell

Desde una máquina con el repositorio (branch con este código):

```bash
./ExcelEmailReport/build/build-bundle.sh
```

Resultado: `ExcelEmailReport/dist/generateExcelReport.zip` (~1.2 MB) con `handler.ps1` y
`Modules/ImportExcel/7.8.10`.

### 3. Crear la acción `com.tam/generateExcelReport`

1. Library → Actions → módulo `com.tam` → **New Action** → nombre `generateExcelReport`.
2. Runtime **PowerShell 7.4**, Type **Zip**, importar `generateExcelReport.zip`.
3. Entry handler: `handler.Handler`.
4. Inputs (en este orden, todos `string`): `dataJson`, `fileName`, `worksheetName`, `title`, `tableStyle`.
5. Return type: `Properties`.
6. Settings: Memory limit **512 MB**, Timeout **300 s** (aumentar para reportes grandes).
7. Guardar.

### 4. Crear las acciones JavaScript en `com.tam`

Para cada una: New Action → Runtime JavaScript → pegar el contenido del archivo → definir
inputs y return type:

| Acción | Inputs (en orden) | Return type |
|---|---|---|
| `base64ToMimeAttachment` | `base64Content` string, `fileName` string, `mimeType` string | `MimeAttachment` |
| `buildExcelReportEmailBody` | `reportTitle` string, `description` string, `excelResult` Properties | `string` |
| `sendEmailWithAttachments` | `mailConfig` ConfigurationElement, `toAddress` string, `ccAddress` string, `bccAddress` string, `subject` string, `htmlBody` string, `attachments` Array/MimeAttachment | `void` |
| `getVmInventoryRows` (opcional) | `vCenterFilter` string | `string` |

### 5. Crear el Configuration Element

1. Assets → Configurations → carpeta `TAM/Excel` → **New** → `ExcelReportMailConfig`.
2. Agregar los atributos de `ExcelEmailReport/configurations/ExcelReportMailConfig.xml` con los
   valores de **PROD**: `smtpHost`, `smtpPort`, `username`, `password` (SecureString),
   `fromName`, `fromAddress`, `useStartTls`, `useSsl`, `tlsProtocol`, `defaultRecipients`.
3. Alternativa: reutilizar *Aria Automation Mail Configuration* si ya apunta al SMTP de PROD.

### 6. Crear el workflow

1. Library → Workflows → carpeta TAM → **New Workflow** → `Generar Reporte Excel y Enviar por Correo`.
2. **Inputs** (string): `reportTitle`, `dataJson`, `vCenterFilter`, `fileName`, `toAddress`,
   `ccAddress`, `subject`, `description`. **Output**: `excelFileName` (string).
3. **Variables**: `mailConfig` (ConfigurationElement → `ExcelReportMailConfig`),
   `worksheetName` = `Datos`, `tableStyle` = `Medium2`, `reportData` (string),
   `excelResult` (Properties), `excelAttachment` (MimeAttachment), `emailBody` (string).
4. Agregar 5 **Scriptable Tasks** en secuencia y copiar el script y los bindings de cada
   `workflow-item` del XML:
   1. *Obtener datos* → 2. *Generar Excel (PowerShell)* → 3. *Crear adjunto* →
   4. *Construir cuerpo del correo* → 5. *Enviar correo*.
5. Input form: `reportTitle` y `toAddress` obligatorios; aumentar el largo máximo de `dataJson`.
6. Validar (Validate) y guardar.

### 7. Pruebas de aceptación

| # | Prueba | Resultado esperado |
|---|---|---|
| 1 | Ejecutar `generateExcelReport` sola con `samples/sample-single-sheet.json` | Devuelve `Properties` con `base64` no vacío y `rowCount = 3` |
| 2 | Workflow con `samples/sample-multi-sheet.json` y `toAddress` = buzón de prueba | Llega correo con `.xlsx` con hojas **VMs** y **Hosts**, abre sin errores |
| 3 | Workflow con `dataJson` vacío | Excel con el inventario de VMs |
| 4 | `dataJson` inválido | El workflow falla con "dataJson no es un JSON válido" |
| 5 | Reporte grande (≥ 5.000 filas) | Termina dentro del timeout; el correo no excede el límite de tamaño del SMTP |

### 8. Promoción a PROD

1. En DEV, agregar las 5 acciones, el Configuration Element y el workflow al paquete `com.tam`
   y **exportarlo** (opción: sin valores de Configuration Element / sin SecureStrings).
2. En PROD: importar el paquete, revisar el diff de elementos y aceptar solo los nuevos/actualizados.
3. Cargar los valores de PROD en `ExcelReportMailConfig` (en especial `password`).
4. Ejecutar las pruebas 2 y 3 del paso 7 contra un buzón interno.
5. Actualizar `Packages/com.tam.package` en este repositorio con el paquete exportado y hacer commit.

### 9. Rollback

- Eliminar el workflow y las 5 acciones nuevas de `com.tam` (no modifican elementos existentes), o
- Reimportar el paquete `com.tam` respaldado en el paso 1.

### 10. Operación

- Logs: pestaña *Logs* de la ejecución del workflow (cada paso registra tamaño, hojas, filas y destinatarios).
- Errores comunes:
  - `No se encontró el módulo ImportExcel` → el ZIP se subió sin la carpeta `Modules/`.
  - `no se pudo decodificar el Base64 con java.util.Base64` → falta `allow-native-object`.
  - Timeout de la acción PowerShell → subir timeout/memoria de `generateExcelReport`.
  - Error de autenticación SMTP → revisar `username`/`password`/`useStartTls` del Configuration Element.
