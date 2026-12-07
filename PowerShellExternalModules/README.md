# Módulos externos de PowerShell en VMware Aria Orchestrator

Guía práctica para usar un módulo de PowerShell que **no viene incluido** en Aria Orchestrator
(vRO) dentro de una acción. El ejemplo usa **ImportExcel** (genera archivos `.xlsx`), pero el
procedimiento es el mismo para cualquier módulo de PowerShell Gallery.

> Las marcas **VALIDAR EN LAB** indican nombres de pantallas, opciones o valores que dependen
> de la versión de vRO y deben confirmarse en su ambiente antes de documentarlos internamente.

## 1. Qué problema resuelve

Las acciones PowerShell de vRO se ejecutan en un contenedor aislado que solo trae los módulos
base. Si el script hace `Import-Module ImportExcel` sin preparar nada, falla con un error del
tipo *"The specified module 'ImportExcel' was not loaded"*. Hay tres formas de resolverlo:

| Opción | Cómo llega el módulo | Úsela cuando… | Evítela cuando… |
|---|---|---|---|
| **A. ZIP** | El módulo viaja dentro del ZIP de la acción (`Modules/`) | vRO no tiene salida a Internet; quiere una versión fija y portable entre ambientes; una sola acción usa el módulo | El módulo es muy grande o lo usan muchas acciones (cada ZIP lleva su copia) |
| **B. Environment** | vRO descarga e instala el módulo desde un repositorio y varias acciones lo comparten | Varias acciones usan el mismo módulo; vRO tiene acceso a PowerShell Gallery o a un repositorio interno | No hay acceso al repositorio desde vRO |
| **C. PowerShell host** | El módulo se instala en un servidor Windows que vRO invoca por WinRM (plug-in PowerShell) | El módulo **solo funciona en Windows** (p. ej. depende de RSAT o de .NET Framework) o necesita estar en un dominio | El módulo funciona en Linux: A o B son más simples y no requieren un servidor extra |

## 2. Contenido de esta carpeta

| Archivo | Qué es |
|---|---|
| `00-diagnostico/handler.ps1` | Acción que muestra versión de PowerShell, sistema operativo, `PSModulePath` y módulos disponibles |
| `01-zip/handler.ps1` | Opción A: genera un Excel con ImportExcel cargado desde el ZIP |
| `02-environment/handler.ps1` | Opción B: la misma lógica, con el módulo instalado por un Environment |
| `build-zip.sh` | Arma el ZIP de una acción con cualquier módulo de PowerShell Gallery |

Los handlers de A y B son idénticos salvo la carga del módulo:

```diff
-    # 1. Cargar el módulo: se agrega la carpeta Modules/ del ZIP a PSModulePath
-    $env:PSModulePath = (Join-Path $PSScriptRoot 'Modules') + [IO.Path]::PathSeparator + $env:PSModulePath
+    # 1. Cargar el módulo: el Environment ya lo instaló, se carga por nombre
     Import-Module ImportExcel
```

Cada handler sigue los mismos 4 pasos: **cargar el módulo → leer inputs → usar el módulo →
devolver el resultado**. El resultado es el `.xlsx` en **Base64** (`string`), porque una
acción PowerShell devuelve tipos simples a vRO; el workflow lo convierte en archivo.

## 3. Laboratorio

Use un módulo de acciones propio para el laboratorio, por ejemplo `com.lab.powershell`.
Datos de prueba para todos los ejercicios:

```json
[{"Nombre":"VM01","CPU":4,"MemoriaGB":8},{"Nombre":"VM02","CPU":8,"MemoriaGB":16}]
```

### Lab 0 – Diagnóstico (antes de cualquier módulo)

1. Library → Actions → **New Action**. Nombre `diagnosticoPowerShell`, módulo `com.lab.powershell`.
2. En el script, Runtime **PowerShell 7.x** (el nombre exacto del runtime depende de la versión: **VALIDAR EN LAB**).
3. Pegue el contenido de `00-diagnostico/handler.ps1` como script. Return type `string`.
   Entry handler: el que vRO propone para la plantilla PowerShell (**VALIDAR EN LAB**).
4. Guarde y ejecute la acción (botón **Run**; **VALIDAR EN LAB**).

**Resultado esperado:** un JSON con `powershellVersion` 7.x, `sistemaOperativo` de Linux
(**VALIDAR EN LAB**), las rutas de `psModulePath` y la lista `modulosDisponibles`, en la que
**no** aparece ImportExcel. Guarde este resultado: es la referencia para comparar después.

### Lab A – Módulo dentro del ZIP

1. En una máquina con bash, `zip`, `unzip` y `curl`, genere el ZIP:

   ```bash
   ./build-zip.sh ImportExcel 7.8.10 01-zip
   ```

   Resultado: `dist/01-zip-ImportExcel-7.8.10.zip`, con `handler.ps1` y `Modules/` en la raíz.

   Sin Internet: en una máquina con acceso ejecute
   `Save-Module ImportExcel -RequiredVersion 7.8.10 -Path ./01-zip/Modules`,
   copie la carpeta y vuelva a ejecutar el script (usará la copia local).
2. New Action `exportarExcelZip` en `com.lab.powershell`. Runtime **PowerShell 7.x**, tipo de
   script **ZIP** e importe el archivo generado (nombres de las opciones: **VALIDAR EN LAB**).
3. Entry handler: `handler.Handler` (archivo `handler.ps1`, función `Handler`).
4. Input `dataJson` (string). Return type `string`.
5. Memoria y timeout: suba la memoria respecto del valor por defecto (por ejemplo 256 MB) y deje un
   timeout de al menos 120 s (valores por defecto y máximos: **VALIDAR EN LAB**).
6. Ejecute la acción con los datos de prueba.

**Resultado esperado:** el log muestra `Excel generado: N bytes, 2 filas.` y la acción devuelve
un texto Base64 que empieza con `UEsDB` (todo `.xlsx` es un ZIP y su firma en Base64 empieza así).

### Lab B – Módulo instalado por un Environment

1. Assets → **Environments** → **New Environment** (ubicación del menú: **VALIDAR EN LAB**).
2. Runtime **PowerShell 7.x** y, en las dependencias, agregue el módulo `ImportExcel` con la versión
   **fija** `7.8.10`. Si su organización tiene un repositorio interno de PowerShell, configúrelo como
   origen (campos exactos: **VALIDAR EN LAB**).
3. Guarde y espere a que el Environment termine de construirse; revise su log de descarga
   (**VALIDAR EN LAB**).
4. New Action `exportarExcelEnvironment`. En el runtime elija el **Environment** creado
   (**VALIDAR EN LAB**). Pegue `02-environment/handler.ps1`, input `dataJson` (string), return type `string`.
5. Ejecute con los datos de prueba.

**Resultado esperado:** el mismo que en el Lab A. Ejecute también la acción de diagnóstico con
el Environment: ahora ImportExcel debe aparecer en `modulosDisponibles`.

### Lab C – PowerShell host (módulos solo para Windows)

1. Prepare un servidor Windows con PowerShell, WinRM habilitado y el módulo instalado con versión fija:
   `Install-Module ImportExcel -RequiredVersion 7.8.10 -Scope AllUsers`.
2. Registre el servidor con el workflow del plug-in PowerShell **Add a PowerShell host**
   (Library → PowerShell → Configuration; **VALIDAR EN LAB**): tipo WinRM, puerto, autenticación y
   una cuenta de servicio.
3. Ejecute el workflow **Invoke a PowerShell script** sobre ese host con un script corto, por ejemplo
   `Import-Module ImportExcel; (Get-Module ImportExcel).Version.ToString()`.

**Resultado esperado:** la salida del workflow muestra `7.8.10`. Desde ahí, los workflows pueden
invocar scripts en el host. Tenga en cuenta que el archivo queda en el servidor Windows: para
devolverlo a vRO conviértalo a Base64 en el script (forma de leer la salida: **VALIDAR EN LAB**).

## 4. Llamar la acción desde un workflow

**Elemento de acción:** arrastre la acción al esquema, enlace el input `dataJson` y guarde el
resultado (`string`) en una variable del workflow.

**Scriptable task:**

```javascript
var base64 = System.getModule("com.lab.powershell").exportarExcelZip(dataJson);

// Convertir el Base64 en un archivo adjuntable (tipo nativo de vRO, sin clases Java)
var archivo = new MimeAttachment();
archivo.name = "reporte.xlsx";
archivo.mimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
archivo.buffer = new ByteBuffer(base64);
```

`archivo` se puede adjuntar a un correo con `EmailMessage.addMimePart(archivo, archivo.mimeType)`.
El flujo completo (generar, adjuntar y enviar) está en el **ejemplo avanzado**:
[`../ExcelEmailReport/README.md`](../ExcelEmailReport/README.md).

## 5. Adaptar a otro módulo

1. Revise el módulo con la lista de la sección 6.
2. Copie `01-zip/` (o `02-environment/`) a una carpeta nueva.
3. En `handler.ps1` cambie solo:
   - el nombre en `Import-Module <Modulo>`;
   - la lectura de inputs (paso 2);
   - la llamada al módulo (paso 3);
   - el resultado (paso 4): devuelva `string`, número, booleano o un objeto/hashtable simple
     (en vRO, `Properties`). Archivos binarios: siempre en Base64.
4. Opción A: `./build-zip.sh <Modulo> <Version> <carpeta>`. Opción B: cree un Environment con ese módulo.
5. Ejecute primero `00-diagnostico` para confirmar qué ve la acción.

## 6. Lista para evaluar un módulo

- [ ] **PowerShell 7:** en PowerShell Gallery el módulo tiene la etiqueta `PSEdition_Core`
      (`PSEdition_Desktop` sola significa Windows PowerShell 5.1).
- [ ] **Linux:** tiene la etiqueta `Linux` o la documentación del proyecto lo confirma; ejecútelo
      igual en el Lab 0/A antes de comprometerse. Si solo funciona en Windows, use la opción C.
- [ ] **Dependencias:** revise *Dependencies* en PowerShell Gallery. Cada dependencia también debe ir
      en `Modules/` (opción A; `build-zip.sh` avisa) o en el Environment (opción B).
      Revise también binarios nativos (`.so`/`.dll`) que necesite el sistema operativo.
- [ ] **Licencia:** compatible con el uso en su organización.
- [ ] **Origen:** autor/publicador confiable, proyecto mantenido, código fuente disponible.
- [ ] **Versión fija:** use siempre una versión exacta (`-RequiredVersion`), la misma en todos los
      ambientes; cambiarla es un cambio controlado.
- [ ] **Tamaño:** módulos grandes aumentan el ZIP y el tiempo de carga.

## 7. Errores comunes

| Síntoma | Causa | Solución |
|---|---|---|
| `The specified module '<Modulo>' was not loaded` en la opción A | El ZIP tiene una **carpeta extra** (`01-zip/handler.ps1` en lugar de `handler.ps1` en la raíz) o falta `Modules/` | Verifique con `unzip -l`: `handler.ps1` y `Modules/<Modulo>/<Version>/` deben estar en la raíz. Use `build-zip.sh` |
| La acción no encuentra la función o el archivo | El **entry handler** no coincide | Debe ser `<archivo sin .ps1>.<función>`: `handler.Handler` para `handler.ps1` con `function Handler` |
| Error al importar el módulo o al usar un cmdlet, pero funciona en su PC | **Módulo solo para Windows** (o para Windows PowerShell 5.1) | Revise la sección 6; use la opción C |
| La acción termina por tiempo o memoria | **Memoria o timeout** insuficientes para cargar el módulo y procesar los datos | Suba memoria y timeout de la acción; pruebe con menos datos |
| El Environment no termina de construirse / módulo no encontrado | vRO **sin acceso al repositorio** (PowerShell Gallery bloqueado por firewall o proxy) | Abra el acceso, use un repositorio interno o cambie a la opción A |
| `build-zip.sh` falla al descargar | La máquina de build no tiene acceso a PowerShell Gallery | Use `Save-Module` en otra máquina y la carpeta `Modules/` local |
| El archivo adjunto llega dañado | El Base64 se convirtió como texto | Use `new ByteBuffer(base64)` como en la sección 4 |

## 8. Ejercicio final

Elija un módulo de PowerShell Gallery que resuelva una necesidad real de su equipo e intégrelo:

1. Evalúelo con la lista de la sección 6 y decida la opción (A, B o C), justificando por qué.
2. Ejecute `00-diagnostico` en el runtime o Environment que va a usar.
3. Cree una acción a partir de `01-zip/` o `02-environment/` con los 4 pasos.
4. Llámela desde un workflow y muestre el resultado en el log o envíelo por correo.
5. Documente: módulo, versión, licencia, opción elegida, memoria/timeout configurados y cómo
   actualizar la versión.

**Criterio de éxito:** otra persona del equipo puede reconstruir la acción en un ambiente nuevo
solo con su documentación y obtener el mismo resultado.
