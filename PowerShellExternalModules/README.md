# Módulos externos de PowerShell en VMware Aria Orchestrator

Guía práctica para usar un módulo de PowerShell que **no viene incluido** en Aria Orchestrator
(vRO) dentro de una acción, en un ambiente **sin Internet (air-gapped)**. El ejemplo usa
**ImportExcel** (genera archivos `.xlsx`), pero el procedimiento es el mismo para cualquier
módulo de PowerShell Gallery.

> - Las etiquetas de pantallas y opciones pueden variar según la versión de vRO. Donde hay
>   documentación oficial se enlaza la fuente (sección [Fuentes](#fuentes)).
> - **VALIDAR EN LAB** marca lo que no está confirmado por documentación y debe revisarse en
>   su ambiente antes de documentarlo internamente.

## 1. Qué problema resuelve

Las acciones PowerShell de vRO se ejecutan en un contenedor **Linux** aislado [2]. El runtime
trae PowerShell con un conjunto fijo de módulos: el runtime **PowerCLI 13** también incluye
VMware.PowerCLI, PowerNSX y PowervRA [1]. Cualquier otro módulo no está disponible, y
`Import-Module <Modulo>` falla con *"The specified module '<Modulo>' was not loaded because no
valid module file was found in any module directory"*.

En un ambiente air-gapped la solución es llevar el módulo **dentro del ZIP de la acción**.

| Opción | Cómo llega el módulo | Cuándo usarla |
|---|---|---|
| **ZIP (principal)** | Viaja dentro del ZIP de la acción, en `Modules/` | Siempre que el módulo funcione en PowerShell 7 sobre Linux. No requiere Internet ni repositorio |
| **PowerShell host (alternativa)** | Se copia manualmente a un servidor Windows que vRO invoca por WinRM | El módulo **solo funciona en Windows** (p. ej. depende de RSAT o de .NET Framework) |
| **Environment ([anexo](#anexo-environment-solo-con-repositorio-interno-accesible-desde-vro))** | vRO lo descarga de un repositorio | Solo si existe un repositorio interno de PowerShell accesible desde vRO |

## 2. Contenido de esta carpeta

| Archivo | Qué es |
|---|---|
| `00-diagnostico/handler.ps1` | Acción que muestra versión de PowerShell, sistema operativo, `PSModulePath` y módulos disponibles |
| `01-zip/handler.ps1` | Opción principal: genera un Excel con ImportExcel cargado desde `Modules/` del ZIP |
| `02-environment/handler.ps1` | Anexo: la misma lógica, con el módulo instalado por un Environment |
| `build-zip.sh` | Arma el ZIP en Linux/macOS (bash, `zip`, `unzip`, `sha256sum`) |
| `build-zip.ps1` | Arma el ZIP en Windows (PowerShell 7) |

Cada handler sigue 4 pasos: **cargar el módulo → leer inputs → usar el módulo → devolver el
resultado**. El resultado es el `.xlsx` en **Base64** (`string`), porque una acción PowerShell
devuelve tipos simples; el workflow lo convierte en archivo. `01-zip` y `02-environment` solo
difieren en la carga del módulo:

```diff
-    # 1. Cargar el módulo: se agrega la carpeta Modules/ del ZIP a PSModulePath
-    $env:PSModulePath = (Join-Path $PSScriptRoot 'Modules') + [IO.Path]::PathSeparator + $env:PSModulePath
+    # 1. Cargar el módulo: el Environment ya lo instaló, se carga por nombre
     Import-Module ImportExcel
```

Los scripts de build generan en `dist/`:

| Archivo | Para qué |
|---|---|
| `<carpeta>-<Modulo>-<Version>.zip` | Se importa en la acción. `handler.ps1` y `Modules/` en la raíz |
| `<carpeta>-<Modulo>-<Version>.zip.sha256` | Verificar que el ZIP no cambió durante la transferencia |
| `<carpeta>-<Modulo>-<Version>.manifest.txt` | Módulos incluidos y sus versiones (para la aprobación) |

Opciones comunes: `--offline` (bash) / `-Offline` (PowerShell) falla si no hay copia local en
`<carpeta>/Modules` en lugar de descargar. Si la copia local no tiene exactamente
`Modules/<Modulo>/<Version>/<Modulo>.psd1`, el build falla; otras versiones del mismo módulo se
excluyen del ZIP (con varias, `Import-Module` cargaría la más alta).

## 3. Antes de la sesión

- [ ] **Módulo elegido y evaluado** (sección 8) para el ejercicio final, ya empaquetado.
- [ ] **Archivos ya transferidos** al ambiente aislado y aprobados: `00-diagnostico/handler.ps1`,
      los ZIP con su `.sha256` y `.manifest.txt`, y las licencias de los módulos.
- [ ] **Versión de vRO** anotada (las etiquetas de la interfaz cambian entre versiones).
- [ ] **Permisos** para crear acciones y workflows en vRO, y un módulo de acciones para el
      laboratorio (por ejemplo `com.lab.powershell`).
- [ ] **SMTP interno** configurado en el plug-in Mail y un buzón de prueba. Sin SMTP, la demo
      termina validando el Base64 (Lab 3, paso 4).

## 4. Flujo air-gapped

### 4.1 Máquina con Internet (preparación)

1. **Evaluar** el módulo con la lista de la sección 8.
2. **Descargar** la versión fija y sus dependencias (`Save-Module` también guarda las dependencias):

   ```powershell
   Save-Module -Name ImportExcel -RequiredVersion 7.8.10 -Path ./01-zip/Modules
   ```

3. **Armar el ZIP** desde esa copia, sin volver a descargar:

   ```bash
   ./build-zip.sh --offline ImportExcel 7.8.10 01-zip
   ```

   ```powershell
   ./build-zip.ps1 -Module ImportExcel -Version 7.8.10 -HandlerDir 01-zip -Offline
   ```

4. **Probar en PowerShell 7 sobre Linux sin red**, igual que lo ejecutará vRO. Ejemplo con un
   contenedor sin red (use la imagen de PowerShell 7.4 para Linux aprobada en su organización):

   ```bash
   docker run --rm --network none -v "$PWD/dist:/dist:ro" mcr.microsoft.com/powershell:7.4-ubuntu-22.04 \
     pwsh -NoProfile -Command '
       Expand-Archive /dist/01-zip-ImportExcel-7.8.10.zip -DestinationPath /tmp/accion
       . /tmp/accion/handler.ps1
       $r = Handler $null @{ dataJson = ''[{"Nombre":"VM01","CPU":4}]'' }
       "Base64 de $($r.Length) caracteres, inicio: $($r.Substring(0,5))"'
   ```

   Resultado esperado: `Excel generado: ... 1 filas.` y `inicio: UEsDB` (todo `.xlsx` es un ZIP;
   su firma en Base64 empieza así).
5. **Hash y manifiesto** quedan en `dist/` junto al ZIP. Revise el manifiesto: cada módulo
   listado necesita su licencia y su aprobación.

### 4.2 Transferencia

- Siga el proceso del cliente: escaneo antimalware, aprobación y medio autorizado.
- Entregue juntos: ZIP, `.zip.sha256`, `.manifest.txt`, licencias de cada módulo del manifiesto
  (por ejemplo `Modules/ImportExcel/7.8.10/LICENSE.txt`) y `00-diagnostico/handler.ps1`.

### 4.3 Ambiente aislado

1. **Verificar el hash** antes de usar el ZIP:

   ```bash
   sha256sum -c 01-zip-ImportExcel-7.8.10.zip.sha256
   ```

   ```powershell
   $esperado = (Get-Content .\01-zip-ImportExcel-7.8.10.zip.sha256).Split(' ')[0]
   $actual = (Get-FileHash .\01-zip-ImportExcel-7.8.10.zip -Algorithm SHA256).Hash
   if ($actual -eq $esperado) { 'OK' } else { 'HASH DISTINTO: no use el archivo' }
   ```

   `sha256sum` debe responder `OK`; `-eq` en PowerShell no distingue mayúsculas.
2. **Importar el ZIP** en la acción (Lab 2).
3. **Ejecutar la prueba** (Lab 2 y Lab 3).

### 4.4 Actualización y rollback

- **Actualizar:** repita 4.1 a 4.3 con la versión nueva (nuevo ZIP, hash y manifiesto) y reemplace
  el ZIP de la acción. Pruebe primero en un ambiente no productivo.
- **Rollback:** conserve el ZIP anterior con su `.sha256` y `.manifest.txt`; para volver atrás,
  verifique su hash e impórtelo de nuevo en la acción.

## 5. Laboratorio

Datos de prueba para todos los ejercicios:

```json
[{"Nombre":"VM01","CPU":4,"MemoriaGB":8},{"Nombre":"VM02","CPU":8,"MemoriaGB":16}]
```

Etiquetas documentadas para 8.18 [1]: runtime **PowerCLI 13 (PowerShell 7.4)**; entry handler por
defecto **`handler.handler`** (archivo `handler.ps1`, función `handler`). PowerShell no distingue
mayúsculas en nombres de función, por eso coincide con `function Handler` de estos ejemplos.

### Lab 1 – Diagnóstico

El handler se entrega como archivo (`00-diagnostico/handler.ps1`); no requiere módulos ni Internet.

1. Library → Actions → **New Action**. Nombre `diagnosticoPowerShell`, módulo `com.lab.powershell`.
2. Runtime **PowerCLI 13 (PowerShell 7.4)** [1].
3. Cargue el script de una de estas formas:
   - **ZIP:** cree un ZIP que tenga solo `handler.ps1` en la raíz e impórtelo (opción para importar
     un ZIP: **VALIDAR EN LAB**). Entry handler `handler.handler`.

     ```bash
     (cd 00-diagnostico && zip ../diagnostico.zip handler.ps1)
     ```

     ```powershell
     Compress-Archive -Path .\00-diagnostico\handler.ps1 -DestinationPath .\diagnostico.zip
     ```

   - **Inline:** pegue el contenido del archivo en el editor (entry handler en ese caso:
     **VALIDAR EN LAB**).
4. Return type `string`. Guarde y ejecute la acción (botón para ejecutarla: **VALIDAR EN LAB**).

**Resultado esperado:** un JSON con `powershellVersion` 7.4.x, `esLinux: true` [2], las rutas de
`psModulePath` y `modulosDisponibles`, donde aparecen VMware.PowerCLI, PowerNSX y PowervRA [1]
pero **no** ImportExcel. Guarde el resultado como referencia.

### Lab 2 – Módulo dentro del ZIP

1. Verifique el hash del ZIP (4.3, paso 1).
2. New Action `exportarExcelZip` en `com.lab.powershell`. Runtime **PowerCLI 13 (PowerShell 7.4)** [1]
   e importe `01-zip-ImportExcel-7.8.10.zip` (opción para importar un ZIP: **VALIDAR EN LAB**).
3. Entry handler `handler.handler` [1]. `handler.ps1` debe estar en la raíz del ZIP [1].
4. Input `dataJson` (string). Return type `string`.
5. Memoria y timeout: si la acción falla por memoria o tiempo, súbalos (valores por defecto y
   máximos: **VALIDAR EN LAB**).
6. Ejecute la acción con los datos de prueba.

**Resultado esperado:** el log muestra `Excel generado: N bytes, 2 filas.` y la acción devuelve un
texto Base64 que empieza con `UEsDB`.

### Lab 3 – Llamar la acción desde un workflow

1. Cree un workflow con un input `dataJson` (string) y, si hay SMTP, `destinatario` (string).
2. Agregue un **Scriptable task** con esos inputs y este código:

   ```javascript
   // 1. Ejecutar la acción PowerShell
   var base64 = System.getModule("com.lab.powershell").exportarExcelZip(dataJson);

   // 2. Validar el resultado: un .xlsx en Base64 empieza con "UEsDB"
   if (!base64 || base64.indexOf("UEsDB") !== 0) {
       throw "La acción no devolvió un archivo .xlsx en Base64.";
   }
   System.log("Excel recibido: " + base64.length + " caracteres Base64.");

   // 3. Convertir el Base64 en archivo (tipo nativo de vRO, sin clases Java)
   var archivo = new MimeAttachment();
   archivo.name = "reporte.xlsx";
   archivo.mimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
   archivo.buffer = new ByteBuffer(base64);

   // 4. Enviar por correo (solo si hay SMTP interno; usa la configuración del plug-in Mail)
   if (destinatario) {
       var mensaje = new EmailMessage();
       mensaje.toAddress = destinatario;
       mensaje.subject = "Reporte de laboratorio";
       mensaje.addMimePart("<p>Se adjunta el reporte.</p>", "text/html; charset=UTF-8");
       mensaje.addMimePart(archivo, archivo.mimeType);
       mensaje.sendMessage();
       System.log("Correo enviado a " + destinatario);
   }
   ```

3. Alternativa sin código: arrastre la acción al esquema como elemento de acción, enlace
   `dataJson` y guarde el resultado en una variable.
4. Ejecute el workflow con los datos de prueba.

**Resultado esperado:** el log muestra `Excel recibido: ...`. Con SMTP, llega un correo con
`reporte.xlsx` que abre sin aviso de reparación. Sin SMTP (`destinatario` vacío), la demo termina
al validar el Base64. Un flujo completo (varias hojas, cuerpo HTML, Configuration Element SMTP)
está en el **ejemplo avanzado**: [`../ExcelEmailReport/README.md`](../ExcelEmailReport/README.md).

## 6. Alternativa: PowerShell host (módulos solo para Windows)

Use esta opción solo si el módulo no funciona en PowerShell 7 sobre Linux.

1. **Máquina con Internet:** `Save-Module -Name <Modulo> -RequiredVersion <Version> -Path .\Modules`
   y transfiera la carpeta con el mismo proceso de la sección 4.2.
2. **Servidor Windows del ambiente aislado** (con WinRM habilitado): copie
   `Modules\<Modulo>\<Version>\` a una ruta de `PSModulePath` de la edición de PowerShell que usa
   la sesión remota: `C:\Program Files\WindowsPowerShell\Modules\` (Windows PowerShell 5.1) o
   `C:\Program Files\PowerShell\Modules\` (PowerShell 7). Qué edición usa la conexión de vRO:
   **VALIDAR EN LAB**. Desbloquee los archivos copiados desde el medio de transferencia:

   ```powershell
   Get-ChildItem 'C:\Program Files\WindowsPowerShell\Modules\<Modulo>' -Recurse | Unblock-File
   ```

3. Verifique en el servidor: `Import-Module <Modulo>; (Get-Module <Modulo>).Version`.
4. Registre el servidor en vRO con el workflow del plug-in PowerShell para agregar un host
   (nombre y ruta del workflow: **VALIDAR EN LAB**): WinRM, puerto, autenticación y cuenta de servicio.
5. Ejecute el workflow del plug-in para invocar un script en el host
   (**VALIDAR EN LAB**) con `Import-Module <Modulo>; (Get-Module <Modulo>).Version.ToString()`.

**Resultado esperado:** la salida muestra la versión copiada. Los archivos que genere el script
quedan en el servidor Windows: para devolverlos a vRO conviértalos a Base64 en el script (cómo leer
la salida del script en vRO: **VALIDAR EN LAB**).

## 7. Adaptar a otro módulo

1. Evalúe el módulo con la lista de la sección 8.
2. Copie `01-zip/` a una carpeta nueva.
3. En `handler.ps1` cambie solo:
   - el nombre en `Import-Module <Modulo>`;
   - la lectura de inputs (paso 2);
   - la llamada al módulo (paso 3);
   - el resultado (paso 4): `string`, número, booleano u objeto simple. Archivos: en Base64.
4. Siga el flujo air-gapped (sección 4) con `build-zip.sh` o `build-zip.ps1`.
5. Ejecute `00-diagnostico` si algo no carga, para ver qué ve la acción.

## 8. Lista para evaluar un módulo

- [ ] **PowerShell 7:** en PowerShell Gallery tiene la etiqueta `PSEdition_Core`
      (`PSEdition_Desktop` sola significa Windows PowerShell 5.1).
- [ ] **Linux:** tiene la etiqueta `Linux` o la documentación lo confirma; pruébelo igual en un
      contenedor Linux sin red (4.1, paso 4). Si solo funciona en Windows, use el PowerShell host.
- [ ] **Dependencias:** revise *Dependencies* en PowerShell Gallery y el manifiesto generado. Cada
      dependencia debe ir en `Modules/`. Revise también binarios nativos (`.so`/`.dll`).
- [ ] **¿Llama a servicios de Internet al ejecutarse?** (APIs, descargas, telemetría, validación de
      licencias). Empaquetarlo no resuelve eso: en un ambiente air-gapped esas funciones fallarán.
- [ ] **Licencia:** compatible con el uso en su organización; se entrega junto al ZIP.
- [ ] **Origen:** publicador confiable, proyecto mantenido, código fuente disponible.
- [ ] **Versión fija:** siempre `-RequiredVersion`, la misma en todos los ambientes.
- [ ] **Tamaño:** módulos grandes aumentan el ZIP y el tiempo de carga.

## 9. Errores comunes

| Síntoma | Causa | Solución |
|---|---|---|
| vRO no encuentra `handler.ps1` o la función | El ZIP tiene una **carpeta extra** (`01-zip/handler.ps1` en vez de `handler.ps1` en la raíz) | `handler.ps1` debe estar en la raíz [1]. Revise con `unzip -l`; use los scripts de build |
| *"The specified module '<Modulo>' was not loaded"* | Falta `Modules/<Modulo>/<Version>/` en el ZIP | Revise el `.manifest.txt` y el contenido del ZIP |
| La acción no encuentra el punto de entrada | El **entry handler** no coincide | `<archivo sin .ps1>.<función>`: `handler.handler` para `handler.ps1` con `function Handler` [1] |
| Error al importar el módulo o al usar un cmdlet, pero funciona en su PC | **Módulo solo para Windows** o para Windows PowerShell 5.1 | Pruébelo en Linux (4.1, paso 4); use el PowerShell host |
| La acción termina por tiempo o memoria | **Memoria o timeout** insuficientes | Suba memoria y timeout de la acción; pruebe con menos datos |
| Funciona en la máquina con Internet y falla en el ambiente aislado | El módulo **llama a Internet** al ejecutarse, o falta una dependencia | Sección 8; pruebe con `--network none` |
| Build falla con `--offline` | No hay copia local de la versión pedida | `Save-Module ... -Path <carpeta>/Modules` en la máquina con Internet |
| `sha256sum -c` responde `FAILED` | El ZIP cambió en la transferencia | No lo use; vuelva a transferirlo |
| Un texto como `"2026-01-15T10:00:00"` aparece como fecha | En PowerShell 7, **`ConvertFrom-Json` convierte a fecha los textos con formato ISO** | Si debe quedar como texto, envíe la fecha en otro formato (p. ej. `15/01/2026`). La opción `-DateKind String` existe recién en PowerShell 7.5 y el runtime documentado es 7.4 [1] |
| El archivo adjunto llega dañado | El Base64 se trató como texto | Use `new ByteBuffer(base64)` (Lab 3) |

## 10. Ejercicio final

El módulo se **elige, evalúa y empaqueta antes de la sesión** en la máquina con Internet
(secciones 4.1 y 8) y llega al ambiente aislado con su hash, manifiesto y licencia. Durante la
sesión no se usa Internet:

1. Verifique el hash del ZIP.
2. Ejecute `00-diagnostico` y confirme que el módulo **no** está en el runtime.
3. Cree la acción con el ZIP y ejecútela con datos de prueba.
4. Llámela desde un workflow; muestre el resultado en el log o envíelo por correo.
5. Documente: módulo, versión, licencia, por qué es compatible (sección 8), memoria/timeout
   configurados y cómo actualizar o volver atrás (4.4).

**Criterio de éxito:** otra persona del equipo reconstruye la acción en un ambiente nuevo solo con
su documentación y los archivos transferidos, y obtiene el mismo resultado.

## Anexo: Environment (solo con repositorio interno accesible desde vRO)

> **VALIDAR EN LAB.** Aplica solo si existe un repositorio interno de PowerShell al que vRO tenga
> acceso. Hay un reporte de la comunidad sobre fallos al usar repositorios propios de PowerShell en
> Environments en la versión 8.11.2 [4]; no se ha confirmado si sigue ocurriendo en versiones
> posteriores. Pruébelo en su versión antes de adoptarlo.

Pasos documentados para 8.13 [3]:

1. **Assets → Environments → New Environment**.
2. Pestaña **General**: nombre.
3. Pestaña **Definitions**: **Runtime Environment**, memoria, timeout y en **Dependencies → Add**
   el módulo (**Name** `ImportExcel`, **Version** `7.8.10`).
4. **Create** y revise **Download Logs** para confirmar que el módulo se descargó.
5. En la acción, elija el Environment en la lista **Runtime Environment** [3] y pegue
   `02-environment/handler.ps1`. Input `dataJson` (string), return type `string`.

Cómo apuntar el Environment a un repositorio interno en lugar de PowerShell Gallery:
**VALIDAR EN LAB**.

**Resultado esperado:** igual que el Lab 2; `00-diagnostico` ejecutado con ese Environment lista
ImportExcel.

## Fuentes

Las etiquetas pueden variar según la versión de vRO.

1. Automation Orchestrator 8.18 – acciones con PowerShell (runtime, entry handler, ZIP):
   https://docs.vmware.com/en/VMware-Aria-Automation/8.18/Using-Automation-Orchestrator/GUID-13E3704E-A325-4CB1-AF57-45FEBDBBD159.html
2. Blog de VMware – el runtime de las acciones polyglot es Linux:
   https://blogs.vmware.com/management/?p=30440
3. Automation Orchestrator 8.13 – Environments:
   https://docs.vmware.com/en/VMware-Aria-Automation/8.13/Using-Automation-Orchestrator/GUID-81352314-2C69-47B8-AE12-5DA88DB6372F.html
4. Comunidad VMware – reporte sobre repositorios propios de PowerShell en Environments (8.11.2):
   https://communities.vmware.com/t5/VMware-Aria-Automation/8-11-2-Unable-to-load-a-custom-PS-repo-to-script-environments/m-p/2961961
