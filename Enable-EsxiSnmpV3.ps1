<#
.SYNOPSIS
    Configura y habilita SNMPv3 (authPriv) de forma masiva en hosts ESXi con PowerCLI.

.DESCRIPTION
    Automatiza el KB 392294 de Broadcom por medio de Get-EsxCli -V2 (no requiere SSH):
      1. Protocolos de autenticacion y privacidad (SHA1 / AES128)
      2. Calculo de hashes EN CADA HOST (dependen del engine ID, no se pueden reutilizar)
      3. Creacion del usuario SNMPv3 (y opcionalmente uno sin autenticacion)
      4. Habilitacion del agente, inicio automatico y regla de firewall
      5. Prueba del usuario y reporte CSV

.PARAMETER HostListFile
    Archivo de texto con un host por linea. Se ignoran lineas vacias y las que inician con #.
    Si se usa vCenter, los nombres deben coincidir con los del inventario.

.PARAMETER VCenter
    vCenter que administra los hosts. Si se omite, se conecta directo a cada ESXi.

.PARAMETER SnmpUser
    Nombre del usuario SNMPv3 (maximo 32 caracteres).

.PARAMETER NoAuthUser
    Opcional. Segundo usuario SIN autenticacion ni cifrado (paso "user2/-/-/none" del KB).

.PARAMETER AllowedIP
    Opcional. IPs o redes (CIDR) de los servidores de monitoreo que podran consultar SNMP.
    Se agregan a las que ya existan. Si se omite, no se cambia la lista de IPs permitidas.

.PARAMETER ReplaceUsers
    Permite reemplazar usuarios SNMPv3 distintos que ya existan. Sin este switch, esos hosts se omiten.

.PARAMETER RemoveCommunities
    Elimina las comunidades SNMP v1/v2c existentes.

.PARAMETER AuditOnly
    Solo lee y reporta el estado actual. No cambia nada.

.PARAMETER ExportHashes
    Agrega al CSV las columnas AuthHash y PrivHash del usuario -SnmpUser en cada host.
    Son datos confidenciales: permiten acceder por SNMP a ese host. Proteja el archivo.
    Con -AuditOnly exporta los hashes ya configurados, sin cambiar nada ni pedir passwords SNMP.

.EXAMPLE
    .\Enable-EsxiSnmpV3.ps1 -HostListFile .\hosts.txt -VCenter vcsa.lab.local -AuditOnly

.EXAMPLE
    .\Enable-EsxiSnmpV3.ps1 -HostListFile .\hosts.txt -VCenter vcsa.lab.local -SnmpUser monitor -AuditOnly -ExportHashes

.EXAMPLE
    .\Enable-EsxiSnmpV3.ps1 -HostListFile .\hosts.txt -VCenter vcsa.lab.local -SnmpUser monitor -AllowedIP 10.0.0.50,10.0.1.0/24

.EXAMPLE
    .\Enable-EsxiSnmpV3.ps1 -HostListFile .\hosts.txt -SnmpUser monitor
    (sin vCenter: conexion directa a cada ESXi con la misma credencial)
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$HostListFile,

    [string]$VCenter,

    [ValidatePattern('^[A-Za-z0-9_.-]{1,32}$')]
    [string]$SnmpUser,

    [ValidatePattern('^[A-Za-z0-9_.-]{1,32}$')]
    [string]$NoAuthUser,

    [string]$AuthProtocol = 'SHA1',
    [string]$PrivProtocol = 'AES128',

    [string[]]$AllowedIP,

    [switch]$ReplaceUsers,
    [switch]$RemoveCommunities,
    [switch]$AuditOnly,
    [switch]$ExportHashes,

    [pscredential]$Credential,
    [securestring]$AuthPassword,
    [securestring]$PrivPassword,

    [string]$ReportPath = ".\SNMPv3_Report_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
)

$ErrorActionPreference = 'Stop'

# ------------------------------------------------------------------ Funciones

function ConvertTo-PlainText([securestring]$Secure) {
    [System.Net.NetworkCredential]::new('', $Secure).Password
}

# snmpd tarda unos segundos en responder al iniciar ("Agent not responding").
function Invoke-WithRetry([scriptblock]$Action, [int]$MaxAttempts = 5, [int]$DelaySeconds = 3) {
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            return (& $Action)
        }
        catch {
            if ($attempt -eq $MaxAttempts -or "$_" -notmatch 'not responding|snmp\.ctl') { throw }
            Start-Sleep -Seconds $DelaySeconds
        }
    }
}

function Get-SnmpUserName($Config) {
    @($Config.users) | Where-Object { $_ } |
        ForEach-Object { "$_" -split ',' } |
        ForEach-Object { ($_ -split '/')[0].Trim() } |
        Where-Object { $_ }
}

# ------------------------------------------------------------------ Validaciones

if (-not (Get-Command Connect-VIServer -ErrorAction SilentlyContinue)) {
    throw 'PowerCLI no esta instalado o no se pudo cargar.'
}

$hostNames = @(Get-Content -LiteralPath $HostListFile |
    ForEach-Object { $_.Trim() } |
    Where-Object { $_ -and $_ -notmatch '^#' } |
    Select-Object -Unique)
if ($hostNames.Count -eq 0) { throw "No hay hosts en $HostListFile" }

if ($ExportHashes -and -not $SnmpUser) { throw '-ExportHashes requiere -SnmpUser.' }

if (-not $AuditOnly) {
    if (-not $SnmpUser) { throw 'Indique -SnmpUser (o use -AuditOnly para solo revisar).' }
    if ($NoAuthUser -and $NoAuthUser -eq $SnmpUser) { throw '-NoAuthUser debe ser distinto de -SnmpUser.' }

    if (-not $AuthPassword) { $AuthPassword = Read-Host 'Password de autenticacion SNMPv3' -AsSecureString }
    if (-not $PrivPassword) { $PrivPassword = Read-Host 'Password de privacidad SNMPv3' -AsSecureString }
    if ($AuthPassword.Length -lt 8 -or $PrivPassword.Length -lt 8) {
        throw 'Los passwords SNMPv3 deben tener al menos 8 caracteres.'
    }
    $authPlain = ConvertTo-PlainText $AuthPassword
    $privPlain = ConvertTo-PlainText $PrivPassword
}

if (-not $Credential) {
    $target = if ($VCenter) { $VCenter } else { 'los hosts ESXi' }
    $Credential = Get-Credential -Message "Credenciales para $target"
}

# ------------------------------------------------------------------ Proceso

$results  = [System.Collections.Generic.List[object]]::new()
$vcServer = $null

try {
    if ($VCenter) {
        $vcServer = Connect-VIServer -Server $VCenter -Credential $Credential -NotDefault
    }

    $i = 0
    foreach ($name in $hostNames) {
        $i++
        Write-Host "[$i/$($hostNames.Count)] $name ... " -NoNewline

        $row = [pscustomobject]@{
            Host = $name; Version = ''; Estado = ''; Paso = 'Conexion'; SnmpHabilitado = ''
            Usuarios = ''; Auth = ''; Priv = ''; EngineId = ''; TieneComunidadesV1V2c = ''
            ReglaFirewall = ''; Prueba = ''; Detalle = ''
        }
        if ($ExportHashes) {
            $row | Add-Member -NotePropertyMembers @{ AuthHash = ''; PrivHash = '' }
        }
        $server = $vcServer

        try {
            if (-not $VCenter) {
                $server = Connect-VIServer -Server $name -Credential $Credential -NotDefault
                $vmhost = Get-VMHost -Server $server
            }
            else {
                $vmhost = Get-VMHost -Name $name -Server $server
            }
            if (@($vmhost).Count -ne 1) { throw 'El nombre no corresponde a un unico host.' }
            $row.Version = "$($vmhost.Version) build $($vmhost.Build)"
            if ("$($vmhost.ConnectionState)" -notin 'Connected', 'Maintenance') {
                throw "Host en estado $($vmhost.ConnectionState)."
            }

            $esxcli = Get-EsxCli -VMHost $vmhost -Server $server -V2
            $snmp   = $esxcli.system.snmp

            $row.Paso = 'Lectura de configuracion'
            $config = Invoke-WithRetry { $snmp.get.Invoke() }

            if ($AuditOnly) {
                $row.Estado = 'AUDITADO'
            }
            else {
                # "set --users" define la lista completa: proteger usuarios existentes
                $wanted = @($SnmpUser, $NoAuthUser) | Where-Object { $_ }
                $others = @(Get-SnmpUserName $config | Where-Object { $_ -notin $wanted })
                if ($others.Count -gt 0 -and -not $ReplaceUsers) {
                    $row.Estado  = 'OMITIDO'
                    $row.Detalle = "Ya existen otros usuarios SNMPv3: $($others -join ', '). Use -ReplaceUsers para reemplazarlos."
                }
                else {
                    # 1. Protocolos
                    $row.Paso = 'Protocolos'
                    $null = Invoke-WithRetry {
                        $snmp.set.Invoke(@{ authentication = $AuthProtocol; privacy = $PrivProtocol })
                    }

                    # 2 y 3. Hashes y usuarios
                    $hashArgs = @{ authhash = $authPlain; privhash = $privPlain; rawsecret = $true }
                    $row.Paso = 'Hashes'
                    $hash = Invoke-WithRetry { $snmp.hash.Invoke($hashArgs) }
                    if (-not $hash.authhash -or -not $hash.privhash) { throw 'El host no devolvio los hashes.' }

                    $row.Paso = 'Usuarios'
                    $users = "$SnmpUser/$($hash.authhash)/$($hash.privhash)/priv"
                    if ($NoAuthUser) { $users += ",$NoAuthUser/-/-/none" }
                    $null = Invoke-WithRetry { $snmp.set.Invoke(@{ users = $users }) }

                    if ($RemoveCommunities -and @($config.communities | Where-Object { $_ }).Count -gt 0) {
                        $row.Paso = 'Eliminar comunidades v1/v2c'
                        $null = Invoke-WithRetry { $snmp.set.Invoke(@{ communities = 'reset' }) }
                    }

                    # 4. Firewall: restringir IPs antes de habilitar el agente
                    $row.Paso = 'Firewall (IPs permitidas)'
                    $ruleset = $esxcli.network.firewall.ruleset
                    if ($AllowedIP) {
                        $current = @($ruleset.allowedip.list.Invoke(@{ rulesetid = 'snmp' }) |
                            ForEach-Object { $_.AllowedIPAddresses } |
                            ForEach-Object { "$_" -split ',' } |
                            ForEach-Object { $_.Trim() })
                        if ($current -contains 'All') {
                            $null = $ruleset.set.Invoke(@{ rulesetid = 'snmp'; allowedall = $false })
                        }
                        foreach ($ip in $AllowedIP) {
                            if ($current -notcontains $ip) {
                                $null = $ruleset.allowedip.add.Invoke(@{ rulesetid = 'snmp'; ipaddress = $ip })
                            }
                        }
                    }

                    # 5. Habilitar agente e inicio automatico con el host
                    $row.Paso = 'Habilitar SNMP'
                    $null = Invoke-WithRetry { $snmp.set.Invoke(@{ enable = $true }) }
                    $service = Get-VMHostService -VMHost $vmhost -Server $server | Where-Object { $_.Key -eq 'snmpd' }
                    $null = Set-VMHostService -HostService $service -Policy On -Confirm:$false

                    # En algunas versiones la regla "snmp" pertenece al servicio y se abre sola al
                    # habilitarlo. Solo se activa manualmente si sigue cerrada.
                    $row.Paso = 'Firewall (regla snmp)'
                    Start-Sleep -Seconds 2
                    $rule = $ruleset.list.Invoke(@{ rulesetid = 'snmp' })
                    if ("$($rule.Enabled)" -ne 'true') {
                        try {
                            $null = $ruleset.set.Invoke(@{ rulesetid = 'snmp'; enabled = $true })
                        }
                        catch {
                            if ("$_" -notmatch 'owned by system service') { throw }
                        }
                        $rule = $ruleset.list.Invoke(@{ rulesetid = 'snmp' })
                    }
                    $row.ReglaFirewall = "$($rule.Enabled)"

                    # Si el engine ID se genero al habilitar, los hashes cambian: recalcular
                    $row.Paso = 'Verificar hashes'
                    $newHash = Invoke-WithRetry { $snmp.hash.Invoke($hashArgs) }
                    if ($newHash.authhash -ne $hash.authhash -or $newHash.privhash -ne $hash.privhash) {
                        $users = "$SnmpUser/$($newHash.authhash)/$($newHash.privhash)/priv"
                        if ($NoAuthUser) { $users += ",$NoAuthUser/-/-/none" }
                        $null = Invoke-WithRetry { $snmp.set.Invoke(@{ users = $users }) }
                    }

                    # 6. Prueba del usuario
                    $row.Paso = 'Prueba'
                    $test = Invoke-WithRetry {
                        $snmp.test.Invoke(@{
                            user = $SnmpUser; authhash = $authPlain; privhash = $privPlain; rawsecret = $true
                        })
                    }
                    $row.Prueba = (($test | Out-String) -replace '\s+', ' ').Trim()
                    $row.Estado = if ($row.Prueba -match 'validated correctly') { 'OK' } else { 'REVISAR' }

                    $config = Invoke-WithRetry { $snmp.get.Invoke() }
                    if ("$($config.enable)" -ne 'true') {
                        $row.Estado  = 'REVISAR'
                        $row.Detalle = 'SNMP no aparece habilitado despues de configurarlo.'
                    }
                    elseif ($row.ReglaFirewall -ne 'true') {
                        $row.Estado  = 'REVISAR'
                        $row.Detalle = 'SNMP quedo habilitado, pero la regla de firewall snmp sigue cerrada.'
                    }
                }
            }

            $row.SnmpHabilitado = "$($config.enable)"
            $row.Usuarios       = @(Get-SnmpUserName $config) -join ', '
            $row.Auth           = "$($config.authentication)"
            $row.Priv           = "$($config.privacy)"
            $row.EngineId       = "$($config.engineid)"
            $row.TieneComunidadesV1V2c = @($config.communities | Where-Object { $_ }).Count -gt 0
            if ($ExportHashes) {
                # Formato de cada usuario: nombre/authhash/privhash/modelo
                $entry = @($config.users) | Where-Object { $_ } |
                    ForEach-Object { "$_" -split ',' } |
                    ForEach-Object { $_.Trim() } |
                    Where-Object { ($_ -split '/')[0] -ceq $SnmpUser } |
                    Select-Object -First 1
                if ($entry) {
                    $parts = $entry -split '/'
                    $row.AuthHash = $parts[1]
                    $row.PrivHash = $parts[2]
                }
                elseif (-not $row.Detalle) {
                    $row.Detalle = "No se encontro el usuario $SnmpUser en el host."
                }
            }
            if ($row.Estado -in 'OK', 'AUDITADO') { $row.Paso = 'Completado' }
        }
        catch {
            $row.Estado  = 'ERROR'
            $row.Detalle = ("$_" -replace '\s+', ' ').Trim()
        }
        finally {
            if (-not $VCenter -and $server) {
                Disconnect-VIServer -Server $server -Confirm:$false -Force -ErrorAction SilentlyContinue
            }
        }

        $color = switch ($row.Estado) { 'OK' { 'Green' } 'AUDITADO' { 'Cyan' } 'ERROR' { 'Red' } default { 'Yellow' } }
        Write-Host $row.Estado -ForegroundColor $color
        if ($row.Detalle) { Write-Host "      [$($row.Paso)] $($row.Detalle)" -ForegroundColor DarkGray }
        $results.Add($row)
    }
}
finally {
    if ($vcServer) { Disconnect-VIServer -Server $vcServer -Confirm:$false -Force -ErrorAction SilentlyContinue }
    $authPlain = $privPlain = $hashArgs = $null
    if ($results.Count -gt 0) {
        $results | Export-Csv -Path $ReportPath -NoTypeInformation -Encoding UTF8
        $results | Group-Object Estado | Select-Object @{ n = 'Estado'; e = { $_.Name } }, Count |
            Format-Table -AutoSize | Out-Host
        Write-Host "Reporte: $ReportPath"
        if ($ExportHashes) {
            Write-Host 'El reporte contiene hashes SNMPv3: es confidencial.' -ForegroundColor Yellow
        }
    }
}
