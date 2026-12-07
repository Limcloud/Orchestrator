/**
 * Acción vRO : com.tam/getVmInventoryRows
 * Runtime    : JavaScript (Rhino) - Plug-in vCenter
 *
 * Fuente de datos de ejemplo: obtiene el inventario de VMs de todos los
 * vCenter registrados en vRO y lo devuelve como JSON (arreglo de objetos)
 * listo para enviarse a generateExcelReport.
 *
 * Inputs:
 *   vCenterFilter (string) Opcional. Si se indica, solo se consultan los vCenter cuyo nombre lo contenga.
 *
 * Errores:
 *   - Si no hay vCenter registrados o vCenterFilter no coincide con ninguno -> throw.
 *   - Si falla la consulta de uno o más vCenter, se consultan los demás y al final
 *     se hace throw con el detalle (no se envía un reporte incompleto).
 *   - Si falla la lectura de una VM individual, se registra un warning y se informa
 *     al final cuántas se omitieron.
 *
 * Return type: string (JSON)
 */

var rows = [];
var failedVCenters = [];
var skippedVms = 0;
var matchedVCenters = 0;
var filter = (vCenterFilter && String(vCenterFilter).trim().length > 0)
    ? String(vCenterFilter).trim().toLowerCase()
    : null;

var connections = VcPlugin.allSdkConnections;
if (!connections || connections.length === 0) {
    throw "getVmInventoryRows: no hay vCenter registrados en el plug-in de vCenter.";
}

for (var c = 0; c < connections.length; c++) {
    var sdk = connections[c];
    var vcName = sdk.name || sdk.id;

    if (filter && String(vcName).toLowerCase().indexOf(filter) < 0) {
        continue;
    }
    matchedVCenters++;

    var vms;
    try {
        vms = sdk.getAllVirtualMachines(null, "");
    } catch (e) {
        System.warn("No se pudo consultar " + vcName + ": " + e);
        failedVCenters.push(vcName + ": " + e);
        continue;
    }

    for (var i = 0; i < vms.length; i++) {
        var vm = vms[i];
        try {
            if (vm.config && vm.config.template) continue;

            var cluster = "";
            try {
                var host = vm.runtime.host;
                if (host && host.parent && host.parent instanceof VcClusterComputeResource) {
                    cluster = host.parent.name;
                }
            } catch (eHost) {}

            rows.push({
                "vCenter":    String(vcName),
                "Cluster":    String(cluster),
                "VM":         String(vm.name),
                "Estado":     vm.runtime ? String(vm.runtime.powerState.value) : "",
                "vCPU":       vm.summary.config.numCpu,
                "MemoriaGB":  Math.round((vm.summary.config.memorySizeMB / 1024) * 100) / 100,
                "SistemaOperativo": vm.summary.config.guestFullName ? String(vm.summary.config.guestFullName) : "",
                "IP":         (vm.guest && vm.guest.ipAddress) ? String(vm.guest.ipAddress) : "",
                "Hostname":   (vm.guest && vm.guest.hostName) ? String(vm.guest.hostName) : "",
                "DiscoUsadoGB": Math.round(((vm.summary.storage ? vm.summary.storage.committed : 0) / 1073741824) * 100) / 100
            });
        } catch (eVm) {
            System.warn("Error leyendo VM " + vm.name + ": " + eVm);
            skippedVms++;
        }
    }
}

if (matchedVCenters === 0) {
    throw "getVmInventoryRows: el filtro '" + vCenterFilter + "' no coincide con ningún vCenter registrado.";
}

if (failedVCenters.length > 0) {
    throw "getVmInventoryRows: no se pudo consultar " + failedVCenters.length + " de " + matchedVCenters +
          " vCenter; no se genera un reporte incompleto. Detalle: " + failedVCenters.join(" | ");
}

if (skippedVms > 0) {
    System.warn("Se omitieron " + skippedVms + " VMs por errores de lectura (ver warnings anteriores).");
}

System.log("Inventario obtenido: " + rows.length + " VMs de " + matchedVCenters + " vCenter" +
           (skippedVms > 0 ? " (" + skippedVms + " omitidas)." : "."));

return JSON.stringify(rows);
