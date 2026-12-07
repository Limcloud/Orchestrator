/**
 * Acción vRO : com.tam.excel/getVmInventoryRows
 * Runtime    : JavaScript (Rhino) - Plug-in vCenter
 *
 * Fuente de datos de ejemplo: obtiene el inventario de VMs de todos los
 * vCenter registrados en vRO y lo devuelve como JSON (arreglo de objetos)
 * listo para enviarse a generateExcelReport.
 *
 * Inputs:
 *   vCenterFilter (string) Opcional. Si se indica, solo se consulta el vCenter cuyo nombre lo contenga.
 *
 * Return type: string (JSON)
 */

var rows = [];
var connections = VcPlugin.allSdkConnections;

for (var c = 0; c < connections.length; c++) {
    var sdk = connections[c];
    var vcName = sdk.name || sdk.id;

    if (vCenterFilter && String(vcName).toLowerCase().indexOf(String(vCenterFilter).toLowerCase()) < 0) {
        continue;
    }

    var vms;
    try {
        vms = sdk.getAllVirtualMachines(null, "");
    } catch (e) {
        System.warn("No se pudo consultar " + vcName + ": " + e);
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
        }
    }
}

System.log("Inventario obtenido: " + rows.length + " VMs.");

return JSON.stringify(rows);
