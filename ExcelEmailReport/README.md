# Reporte Excel por correo – VMware Aria Orchestrator

> **Ejemplo avanzado.** Para aprender el patrón básico (módulo externo de PowerShell en una
> acción de vRO) empiece por la guía [`../PowerShellExternalModules/README.md`](../PowerShellExternalModules/README.md).

Elementos de vRO para generar archivos de Excel (`.xlsx`) con el módulo externo de
PowerShell **ImportExcel** y enviarlos como adjunto por correo con el plug-in Mail.

```
 ┌──────────────┐   JSON   ┌──────────────────────────┐  Base64  ┌────────────────────────┐
 │ Obtener datos│ ───────► │ generateExcelReport (PS) │ ───────► │ base64ToMimeAttachment │
 └──────────────┘          │  ImportExcel / EPPlus    │          └───────────┬────────────┘
                           └──────────────────────────┘                      │ MimeAttachment
                     ┌───────────────────────────┐   HTML   ┌────────────────▼────────────┐
                     │ buildExcelReportEmailBody │ ───────► │ sendEmailWithAttachments    │
                     └───────────────────────────┘          └─────────────────────────────┘
```

## Contenido

| Ruta | Elemento vRO | Tipo |
|------|--------------|------|
| `actions/com.tam/generateExcelReport/handler.ps1` | Acción `com.tam/generateExcelReport` | PowerShell 7.4 (ZIP con módulo) |
| `actions/com.tam/base64ToMimeAttachment.js` | Acción `com.tam/base64ToMimeAttachment` | JavaScript |
| `actions/com.tam/buildExcelReportEmailBody.js` | Acción `com.tam/buildExcelReportEmailBody` | JavaScript |
| `actions/com.tam/sendEmailWithAttachments.js` | Acción `com.tam/sendEmailWithAttachments` | JavaScript |
| `actions/com.tam/getVmInventoryRows.js` | Acción `com.tam/getVmInventoryRows` (datos de ejemplo) | JavaScript |
| `configurations/ExcelReportMailConfig.xml` | Configuration Element `TAM/Excel/ExcelReportMailConfig` | Configuración SMTP |
| `workflows/GenerarReporteExcelYEnviarCorreo.xml` | Workflow `Generar Reporte Excel y Enviar por Correo` | Workflow |
| `build/build-bundle.sh` | Genera `dist/generateExcelReport.zip` para la acción PowerShell | Script |
| `samples/*.json` | Ejemplos de `dataJson` (una hoja / varias hojas) | Datos |

## 1. Construir el ZIP de la acción PowerShell

```bash
./ExcelEmailReport/build/build-bundle.sh
```

El script toma `Modules/ImportExcel/7.8.10` del `vROExcel.zip` que ya está en la raíz del
repositorio; si no existe, descarga ImportExcel desde PowerShell Gallery
(`IMPORTEXCEL_VERSION=7.8.10` por defecto). Resultado: `ExcelEmailReport/dist/generateExcelReport.zip`.

## 2. Crear las acciones (módulo `com.tam`)

### generateExcelReport (PowerShell)

* **Runtime:** PowerShell 7.4 · **Script type:** Zip · **Entry handler:** `handler.Handler`
* **Archivo:** importar `dist/generateExcelReport.zip`
* **Memoria recomendada:** 512 MB · **Timeout:** 300 s (subirlo para reportes grandes)
* **Return type:** `Properties`

| Input (en este orden) | Tipo | Obligatorio | Descripción |
|---|---|---|---|
| `dataJson` | string | Sí | Arreglo de objetos (1 hoja) u objeto `{ "Hoja": [...] }` (varias hojas) |
| `fileName` | string | No | Nombre del `.xlsx`. Default `Reporte_yyyyMMdd_HHmmss.xlsx` |
| `worksheetName` | string | No | Nombre de hoja cuando `dataJson` es arreglo. Default `Datos` |
| `title` | string | No | Título en la fila 1 de cada hoja |
| `tableStyle` | string | No | Estilo de tabla Excel. Default `Medium2` |

Salida (`Properties`): `fileName`, `base64`, `sizeBytes`, `sheets`, `rowCount`.

Cada hoja se genera como tabla de Excel con filtros, encabezado en negrita y fila
superior inmovilizada. En el contenedor Linux de vRO no existe `libgdiplus`, así que
ImportExcel no puede hacer *AutoFit*; la acción calcula el ancho de columnas manualmente.

Reglas de contenido:

- **Textos y números:** se usa `NoNumberConversion = '*'`. Un texto como `"00123"` queda como
  texto (conserva los ceros); los números del JSON (`4`, `2.5`) quedan como número.
- **Textos que empiezan con `=`:** Export-Excel los convierte en fórmula. La acción los
  reescribe como texto literal antes de guardar (`"=1+1"` se ve como `=1+1`, no como `2`).
- **Hojas vacías** (`[]`): muestran "Sin datos" pero suman 0 a `rowCount`.
- **Nombres de hoja:** se limpian (`: \ / ? * [ ]`), se recortan a 31 caracteres y se hacen
  únicos sin distinguir mayúsculas con sufijos `_2`, `_3`… (`VMs` y `vms` → `VMs`, `vms_2`).
- **Nombres de tabla:** también únicos (`A B` y `A_B` → `Tabla_A_B`, `Tabla_A_B_2`).
- **Claves que solo difieren en mayúsculas** (hojas o columnas) se conservan todas; no se
  sobrescriben datos.

### base64ToMimeAttachment (JavaScript)

| Input | Tipo |
|---|---|
| `base64Content` | string |
| `fileName` | string |
| `mimeType` | string |

**Return type:** `MimeAttachment`. Asigna `MimeAttachment.buffer = new ByteBuffer(base64)`,
el tipo nativo de vRO que recibe el Base64 y conserva el contenido binario del `.xlsx`.
No usa clases Java, así que **no requiere** `allow-native-object`.

### buildExcelReportEmailBody (JavaScript)

Inputs: `reportTitle` (string), `description` (string), `excelResult` (Properties) ·
**Return type:** `string` (HTML con el mismo estilo que `emailBody`).

### sendEmailWithAttachments (JavaScript)

| Input (en este orden) | Tipo |
|---|---|
| `mailConfig` | ConfigurationElement |
| `toAddress` | string |
| `ccAddress` | string |
| `bccAddress` | string |
| `subject` | string |
| `htmlBody` | string |
| `attachments` | Array/MimeAttachment |

**Return type:** `void`. Acepta varios destinatarios separados por `,` o `;`. Si `toAddress`
viene vacío usa `defaultRecipients` del Configuration Element. También funciona con el
Configuration Element existente **Aria Automation Mail Configuration** (lee `username`,
`password`, `UseStartTls`, etc.).

### getVmInventoryRows (JavaScript, opcional)

Input: `vCenterFilter` (string) · **Return type:** `string` (JSON). Fuente de datos de ejemplo:
inventario de VMs (vCenter, Cluster, VM, Estado, vCPU, MemoriaGB, SO, IP, Hostname, DiscoUsadoGB).

Para no enviar reportes incompletos:

- Falla (`throw`) si no hay vCenter registrados o si `vCenterFilter` no coincide con ninguno.
- Si falla la consulta de un vCenter, consulta los demás y al final falla indicando qué
  vCenter fallaron y por qué.
- Si falla la lectura de una VM individual, registra un warning, la omite y al final
  informa cuántas se omitieron.

## 3. Configuration Element

Crear `TAM/Excel/ExcelReportMailConfig` con los atributos de
`configurations/ExcelReportMailConfig.xml`: `smtpHost`, `smtpPort`, `username`, `password`
(SecureString), `fromName`, `fromAddress`, `useStartTls`, `useSsl`, `tlsProtocol`,
`defaultRecipients`.

## 4. Workflow

`workflows/GenerarReporteExcelYEnviarCorreo.xml` contiene la definición completa del workflow
(inputs, atributos, 5 *scriptable tasks*, bindings y presentación). Para crearlo en el cliente:

1. Inputs: `reportTitle`, `dataJson`, `vCenterFilter`, `fileName`, `toAddress`, `ccAddress`, `subject`, `description` (todos `string`).
2. Output: `excelFileName` (string).
3. Variables: `mailConfig` (ConfigurationElement → `ExcelReportMailConfig`), `worksheetName` = `Datos`,
   `tableStyle` = `Medium2`, `reportData` (string), `excelResult` (Properties),
   `excelAttachment` (MimeAttachment), `emailBody` (string).
4. Copiar el script de cada *scriptable task* del XML (Obtener datos → Generar Excel → Crear
   adjunto → Construir cuerpo → Enviar correo) con sus bindings.

> Los archivos `.package` exportados desde vRO van firmados con el certificado de la instancia,
> por eso aquí se versiona el código fuente. Una vez creados los elementos, agréguelos
> al paquete `com.tam` en vRO, expórtelo y actualice `Packages/com.tam.package`.

## Uso desde otros workflows

```javascript
var data = JSON.stringify(misFilas);   // [{...}, {...}]  o  {"Hoja1":[...], "Hoja2":[...]}
var excel = System.getModule("com.tam").generateExcelReport(data, "MiReporte.xlsx", "Datos", "Mi reporte", "Medium2");
var adjunto = System.getModule("com.tam").base64ToMimeAttachment(excel.get("base64"), excel.get("fileName"), null);
var cuerpo = System.getModule("com.tam").buildExcelReportEmailBody("Mi reporte", "Detalle...", excel);
System.getModule("com.tam").sendEmailWithAttachments(mailConfig, "equipo@midominio.com", null, null, "Mi reporte", cuerpo, [adjunto]);
```

## Prueba rápida

Ejecutar el workflow con `reportTitle = Prueba`, `toAddress = <su correo>` y como `dataJson` el
contenido de `samples/sample-multi-sheet.json`. Debe llegar un correo con `Prueba_<fecha>.xlsx`
con las hojas **VMs** y **Hosts**.

`samples/sample-edge-cases.json` reúne los casos límite (textos con ceros a la izquierda y con
`=`, nombres de hoja largos o repetidos, `VMs`/`vms`, hoja vacía). Las pruebas de aceptación
completas están en `CLAUDE.md` (paso 7).
