# CLAUDE.md

Guía del repositorio **Orchestrator**: código fuente de workflows, acciones y paquetes de
VMware Aria Orchestrator (vRO) 8.x del equipo TAM.

## Objetivo actual: material de enseñanza

Enseñar a clientes a usar **módulos externos de PowerShell** en acciones de vRO.
ImportExcel es solo el ejemplo: el cliente debe poder repetir el procedimiento con cualquier
módulo. Prioridades: **claridad y código corto** sobre funcionalidad.

- **Restricción air-gapped:** ni vRO ni las estaciones internas del cliente tienen Internet.
  Opción principal: módulo dentro del ZIP de la acción. Ningún laboratorio principal ni el
  ejercicio final pueden requerir Internet en el ambiente del cliente; todo se prepara y
  transfiere antes (ZIP + `.sha256` + `.manifest.txt` + licencias).
- Material principal: `PowerShellExternalModules/` (guía + laboratorios).
- Ejemplo avanzado: `ExcelEmailReport/` (no agregarle funciones; solo correcciones).
- Sin nombres, hostnames ni datos de clientes en el material.
- No inventar pantallas ni opciones de vRO: marcar con **VALIDAR EN LAB** lo no confirmado.
- No subir ZIPs generados (`dist/`, `Modules/` descargados).

## Estructura del repositorio

| Ruta | Contenido |
|------|-----------|
| Archivos sin extensión en la raíz (`emailBody`, `parseCsvToArray`, `CreateDNSRecord`, …) | Scripts de acciones o scriptable tasks (JavaScript o PowerShell) copiados desde vRO |
| `Packages/*.package` | Paquetes exportados desde vRO (ZIP firmados con el certificado de la instancia) |
| `vROExcel.zip` | Prueba de concepto original: `handler.ps1` + `Modules/ImportExcel/7.8.10` |
| `PowerShellExternalModules/` | **Guía para clientes**: módulos externos de PowerShell en vRO (ZIP, Environment, PowerShell host) |
| `PowerShellExternalModules/00-diagnostico/handler.ps1` | Acción de diagnóstico: versión de PowerShell, SO, `PSModulePath`, módulos disponibles |
| `PowerShellExternalModules/01-zip/handler.ps1` | Ejemplo mínimo: ImportExcel cargado desde `Modules/` del ZIP; devuelve Base64 |
| `PowerShellExternalModules/02-environment/handler.ps1` | Anexo: misma lógica con el módulo instalado por un Environment (solo cambia la carga) |
| `PowerShellExternalModules/build-zip.sh` | `./build-zip.sh [--offline] <Modulo> <Version> <carpeta>` (Linux): ZIP con `handler.ps1` y `Modules/` en la raíz + `.zip.sha256` + `.manifest.txt` en `dist/`. Usa `Modules/` local (exige la versión pedida) o descarga de PowerShell Gallery |
| `PowerShellExternalModules/build-zip.ps1` | Equivalente para Windows (PowerShell 7): `-Module -Version -HandlerDir [-Offline]`; descarga con `Save-Module` |
| `ExcelEmailReport/` | Ejemplo avanzado: generar Excel con PowerShell y enviarlo por correo (ver abajo) |

### Convenciones

- Comentarios, mensajes de log y errores en **español**.
- Acciones PowerShell: `function Handler($context, $inputs)`, `$ErrorActionPreference = 'Stop'`,
  validación de inputs al inicio y `throw` con mensajes claros.
- Acciones JavaScript: validar inputs, usar `System.log` / `System.warn`; compatibles con
  Rhino (ES5: sin `let`, `const` ni arrow functions). Preferir tipos nativos de vRO
  (`ByteBuffer`, `MimeAttachment`…) antes que `Packages.java.*`; `parseCsvToArray` es el único
  script que hoy usa clases Java y requiere `allow-native-object`.
- Correos HTML con el estilo de `emailBody` (header `#2c3e50`, tablas con filas alternadas).
- Los `.package` van firmados: se versiona el **código fuente** y el paquete exportado se
  actualiza en `Packages/` después de crear los elementos en vRO.

---

## Trabajo realizado: guía de módulos externos (`PowerShellExternalModules/`)

- Handlers de 4 pasos comentados: cargar módulo → leer inputs → usar el módulo → devolver resultado.
  `01-zip` y `02-environment` difieren solo en la línea que agrega `Modules/` a `PSModulePath`.
  Entry handler documentado por defecto: `handler.handler` (coincide con `function Handler`,
  PowerShell no distingue mayúsculas).
- `README.md` para el cliente, organizado para air-gapped: opción ZIP principal; "Antes de la
  sesión"; "Flujo air-gapped" (preparar con `Save-Module` + build `--offline` + prueba en
  contenedor Linux sin red → transferencia con hash/manifiesto/licencias → verificar hash e
  importar → actualización y rollback); Labs 1 (diagnóstico, entregable como archivo), 2 (ZIP)
  y 3 (workflow, con o sin SMTP); PowerShell host con copia manual del módulo; Environment en
  anexo (solo con repositorio interno). Fuentes oficiales enlazadas (8.18, 8.13, blog Linux,
  reporte de la comunidad 8.11.2).
- `build-zip.sh`: corregido el `grep` de dependencias que, con `set -euo pipefail`, terminaba
  el script sin ZIP si el módulo no declaraba dependencias; `--offline`; exige la versión pedida
  en la copia local y excluye otras versiones; genera `.zip.sha256` y `.manifest.txt`.

### Pendientes

- ⚠️ Los handlers y `build-zip.ps1` **no se han ejecutado** (no hubo `pwsh` en el entorno de
  desarrollo; `build-zip.ps1` ni siquiera tiene validación de sintaxis).
- `build-zip.sh` está probado con `curl` simulado y `.nupkg` locales y con copias locales; la
  descarga real desde PowerShell Gallery no se probó (host bloqueado por el proxy del entorno).
- Confirmar en un vRO real lo marcado **VALIDAR EN LAB**: opción para importar ZIP, entry handler
  inline, botón para ejecutar la acción, memoria/timeout por defecto, workflows y edición de
  PowerShell del plug-in PowerShell host, y el anexo de Environments con repositorio interno.

---

## Trabajo realizado: Reporte Excel por correo (`ExcelEmailReport/`) – ejemplo avanzado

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
| Acción `generateExcelReport` | `ExcelEmailReport/actions/com.tam/generateExcelReport/handler.ps1` | PowerShell 7.4, tipo ZIP. Crea el `.xlsx` desde JSON (una o varias hojas), como tabla con filtros, encabezado fijo y ancho de columnas calculado. Conserva textos (`"00123"`, `"=1+1"`) como texto, garantiza nombres de hoja y tabla únicos y no pierde claves que solo difieren en mayúsculas. Devuelve `Properties` con `fileName`, `base64`, `sizeBytes`, `sheets`, `rowCount` (las hojas vacías suman 0) |
| Acción `base64ToMimeAttachment` | `ExcelEmailReport/actions/com.tam/base64ToMimeAttachment.js` | Crea un `MimeAttachment` binario con `buffer = new ByteBuffer(base64)` (tipo nativo de vRO) |
| Acción `buildExcelReportEmailBody` | `ExcelEmailReport/actions/com.tam/buildExcelReportEmailBody.js` | Cuerpo HTML con el resumen del archivo |
| Acción `sendEmailWithAttachments` | `ExcelEmailReport/actions/com.tam/sendEmailWithAttachments.js` | Envía el correo con adjuntos usando un Configuration Element SMTP |
| Acción `getVmInventoryRows` | `ExcelEmailReport/actions/com.tam/getVmInventoryRows.js` | Fuente de datos de ejemplo: inventario de VMs de los vCenter. Falla si algún vCenter no responde, si no hay vCenter o si el filtro no coincide (no envía reportes incompletos) |
| Configuration Element `ExcelReportMailConfig` | `ExcelEmailReport/configurations/ExcelReportMailConfig.xml` | SMTP: host, puerto, credenciales, TLS, remitente, destinatarios por defecto |
| Workflow `Generar Reporte Excel y Enviar por Correo` | `ExcelEmailReport/workflows/GenerarReporteExcelYEnviarCorreo.xml` | Orquesta todo el flujo en 5 scriptable tasks |
| Script de build | `ExcelEmailReport/build/build-bundle.sh` | Genera `ExcelEmailReport/dist/generateExcelReport.zip` (handler + ImportExcel) |
| Datos de prueba | `ExcelEmailReport/samples/*.json` | Ejemplos de una hoja, de varias hojas y de casos límite (`sample-edge-cases.json`) |

El detalle de inputs, tipos y orden de parámetros de cada acción está en
`ExcelEmailReport/README.md`.

### Decisiones técnicas

- **ImportExcel dentro del ZIP de la acción** (no instalado en el appliance): la acción es
  portable entre ambientes y no depende de acceso a PowerShell Gallery desde vRO.
- **Base64 como intercambio** entre PowerShell y JavaScript: las acciones Polyglot solo
  devuelven tipos serializables; JavaScript reconstruye el binario con `new ByteBuffer(base64)`,
  sin clases Java, por lo que esta solución **no requiere** `allow-native-object`.
- **Textos literales:** `NoNumberConversion = '*'` evita que `"00123"` se convierta en número.
  Export-Excel convierte en fórmula todo texto que empieza con `=` (`Public/Export-Excel.ps1`,
  rama `elseif ($v[0] -eq '=')`), así que la acción reescribe esas celdas como texto sobre el
  paquete devuelto por `-PassThru` antes de cerrarlo.
- **Nombres únicos sin distinguir mayúsculas** para hojas (≤ 31 caracteres, sufijos `_2`, `_3`…)
  y tablas. Las hojas se guardan en una lista y no en `[ordered]@{}` (que no distingue
  mayúsculas), para que `"VMs"` y `"vms"` no se sobrescriban.
- **Sin reportes incompletos:** `getVmInventoryRows` falla si algún vCenter no responde.
- **Sin AutoFit nativo**: el contenedor Linux de vRO no tiene `libgdiplus`, así que el ancho
  de columnas se calcula manualmente.
- **`sendEmailWithAttachments` compatible** con el Configuration Element existente
  *Aria Automation Mail Configuration* (`username`, `password`, `UseStartTls`).

### Estado y pendientes

- ⚠️ **Pendiente validar en un vRO real.** La acción PowerShell no se ha ejecutado nunca (no
  hubo `pwsh` en el entorno de desarrollo): las correcciones de `rowCount`, `NoNumberConversion`,
  textos con `=` y nombres únicos solo están revisadas en código. Las acciones JavaScript tienen
  validación de sintaxis ES5 y pruebas con objetos simulados (mocks), no contra vRO.
- ⚠️ Validar en DEV que `new ByteBuffer(base64)` en `MimeAttachment.buffer` produce un `.xlsx`
  íntegro (se abre sin errores en Excel).
- ⚠️ Validar en DEV que reescribir las celdas con `=` (`Formula = ''` + `Value`) deja texto
  literal en EPPlus 4.5 (la acción falla con un error claro si la fórmula no se elimina).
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
- [ ] Esta solución **no requiere** `com.vmware.scripting.javascript.allow-native-object`
      (usa `ByteBuffer`, tipo nativo de vRO). Solo `parseCsvToArray` lo sigue necesitando.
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
| 6 | `generateExcelReport` con `dataJson = []` | Hoja con "Sin datos" y `rowCount = 0` |
| 7 | `generateExcelReport` con `[{"Id":"00123","Formula":"=1+1","Cantidad":4}]` | En Excel: `00123` como texto (con ceros), `=1+1` como texto literal (no muestra `2`), `4` como número |
| 8 | `generateExcelReport` con `samples/sample-edge-cases.json` | 7 hojas, todas con sus datos: las dos de nombre largo quedan en 31 caracteres (la segunda con `_2`); `A B` y `A_B` con tablas distintas (`Tabla_A_B`, `Tabla_A_B_2`); `VMs` y `vms_2`; `Vacia` con "Sin datos"; `rowCount = 6` |
| 9 | `getVmInventoryRows` con `vCenterFilter` que no coincide | Falla con "no coincide con ningún vCenter registrado" |
| 10 | `getVmInventoryRows` con un vCenter caído (p. ej. credenciales inválidas en DEV) | Falla indicando qué vCenter y por qué; no se envía correo |
| 11 | Workflow completo: abrir el `.xlsx` recibido por correo | El archivo abre sin aviso de reparación (valida `ByteBuffer`) |

### 8. Promoción a PROD

1. En DEV, agregar las 5 acciones, el Configuration Element y el workflow al paquete `com.tam`
   y **exportarlo** (opción: sin valores de Configuration Element / sin SecureStrings).
2. En PROD: importar el paquete, revisar el diff de elementos y aceptar solo los nuevos/actualizados.
3. Cargar los valores de PROD en `ExcelReportMailConfig` (en especial `password`).
4. Ejecutar las pruebas 2, 3 y 11 del paso 7 contra un buzón interno.
5. Actualizar `Packages/com.tam.package` en este repositorio con el paquete exportado y hacer commit.

### 9. Rollback

- Eliminar el workflow y las 5 acciones nuevas de `com.tam` (no modifican elementos existentes), o
- Reimportar el paquete `com.tam` respaldado en el paso 1.

### 10. Operación

- Logs: pestaña *Logs* de la ejecución del workflow (cada paso registra tamaño, hojas, filas y destinatarios).
- Errores comunes:
  - `No se encontró el módulo ImportExcel` → el ZIP se subió sin la carpeta `Modules/`.
  - `no se pudo convertir el contenido Base64 a ByteBuffer` → el Base64 llegó vacío o truncado
    desde `generateExcelReport`; revisar el log de esa acción.
  - `no se pudo consultar N de M vCenter` → revisar conectividad/credenciales del vCenter indicado
    en el plug-in de vCenter.
  - `no coincide con ningún vCenter registrado` → corregir `vCenterFilter`.
  - `No se pudo escribir como texto el valor '=...'` → EPPlus no eliminó la fórmula; reportar
    con el valor y la columna indicados.
  - Timeout de la acción PowerShell → subir timeout/memoria de `generateExcelReport`.
  - Error de autenticación SMTP → revisar `username`/`password`/`useStartTls` del Configuration Element.
