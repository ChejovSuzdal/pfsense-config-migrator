# ==============================================================================
# pfSense-Core.ps1 - Motor XML e Inteligencia de Dependencias (Modulo de Apoyo)
# Proyecto:    pfSense Hardware Migration Studio (pfsense-config-migrator)
# Descripcion: Nucleo logico de procesamiento XML. Incluye analisis de roles
#              de interfaz (WAN/LAN/VLAN/PPPoE/VPN), deteccion de paquetes
#              huerfanos o desinstalados, fusion de referencias en reglas/NAT/DHCP,
#              validacion de integridad de red y generacion del XML migrado.
#              Invocado desde pfSense-GUI.ps1.
#
# Autor:       [ChejovSuzdal]
# Repositorio: https://github.com/ChejovSuzdal/pfsense-config-migrator
# Licencia:    Dual (CC BY-NC-SA 4.0 No Comercial / Licencia Comercial)
#              - Uso no comercial: libre citando autoria ("Basado en el trabajo
#              de ChejovSuzdal - agr.suzdal@gmail.com") e indicando modificaciones.
#              - Uso comercial: requiere acuerdo previo ([agr.suzdal@gmail.com]).
#
# AVISO:       Herramienta de administracion critica. Realiza siempre backup
#              completo antes de restaurar en produccion. Se entrega "tal cual".
# ==============================================================================

function Get-NodeText {
    param($ParentNode, [string]$ChildName)
    if ($null -eq $ParentNode) { return "" }
    $child = $ParentNode.SelectSingleNode("*[local-name()='$ChildName']")
    if ($null -ne $child) { return $child.InnerText.Trim() }
    return ""
}

function Format-XmlNodes {
    param([System.Xml.XmlNode[]]$Nodes)
    if ($null -eq $Nodes -or $Nodes.Count -eq 0) { return "" }
    $sw = New-Object System.IO.StringWriter
    $xw = New-Object System.Xml.XmlTextWriter($sw)
    $xw.Formatting = [System.Xml.Formatting]::Indented
    $xw.Indentation = 2
    foreach ($n in $Nodes) {
        if ($null -ne $n) { $n.WriteTo($xw) }
    }
    return $sw.ToString()
}

function Test-SectionExistsInXml {
    param([xml]$XmlDoc, [string]$SectionKey)
    return (@(Get-SectionNodes -XmlDoc $XmlDoc -SectionKey $SectionKey).Count -gt 0)
}

function Get-SectionNodes {
    param([xml]$XmlDoc, [string]$SectionKey)
    $result = New-Object System.Collections.Generic.List[System.Xml.XmlNode]
    if ($null -eq $XmlDoc -or $null -eq $XmlDoc.DocumentElement) { return @() }

    if ($SectionKey -like "installedpackages/*") {
        $targetUpper = $SectionKey.Substring(18).ToUpper()
        $pkgRoot = $XmlDoc.DocumentElement.SelectSingleNode("installedpackages")
        if ($null -ne $pkgRoot) {
            foreach ($child in $pkgRoot.ChildNodes) {
                if ($child.NodeType -eq "Element" -and $child.Name.ToUpper() -eq $targetUpper) {
                    $result.Add($child)
                }
            }
        }
    } else {
        $targetUpper = $SectionKey.ToUpper()
        foreach ($child in $XmlDoc.SelectNodes("/pfsense/*")) {
            if ($child.NodeType -eq "Element" -and $child.Name.ToUpper() -eq $targetUpper) {
                $result.Add($child)
            }
        }
    }
    return $result.ToArray()
}

function Get-SectionCategory {
    param([string]$SectionKey)
    if ($SectionKey -like "installedpackages/*") { return "Paquetes" }
    if ($SectionKey -in @("system", "sysctl", "rrd", "cron", "notifications", "diag", "widgets", "revision", "sshdata", "certs", "cert", "cas", "ca", "users", "groups", "version", "wizardtemp", "lastchange", "theme", "schedules")) { return "Sistema" }
    if ($SectionKey -in @("interfaces", "vlans", "qinqs", "bridges", "bridge", "gifs", "gres", "laggs", "ppps", "wireless", "gateways", "staticroutes", "filter", "nat", "aliases", "shaper", "ezshaper", "virtualip", "ipsec", "openvpn", "ovpnserver", "ovpnclient", "ovpncsc", "wol", "ifgroups", "proxyarp")) { return "Red y Firewall" }
    return "Servicios"
}

function Get-InstalledPackageNames {
    param([xml]$XmlDoc)
    $names = New-Object System.Collections.Generic.List[string]
    if ($null -eq $XmlDoc) { return $names }
    foreach ($p in $XmlDoc.SelectNodes("/pfsense/installedpackages/package")) {
        $n = (Get-NodeText $p "name").ToLower()
        $cfg = (Get-NodeText $p "configurationfile").ToLower()
        if ($n -and -not $names.Contains($n)) { $names.Add($n) }
        if ($cfg) {
            $baseCfg = [System.IO.Path]::GetFileNameWithoutExtension($cfg)
            if ($baseCfg -and -not $names.Contains($baseCfg)) { $names.Add($baseCfg) }
        }
    }
    return $names
}

function Test-IsOrphanPackageSection {
    param([string]$SectionKey, [xml]$OldXml, [xml]$NewXml)
    if ($SectionKey -notlike "installedpackages/*") { return $false }
    $sub = $SectionKey.Substring(18).ToLower()

    # Nodos estructurales de pfSense
    if ($sub -in @("package", "menu", "service", "tab")) { return $false }

    $oldPkgs = Get-InstalledPackageNames $OldXml
    $newPkgs = Get-InstalledPackageNames $NewXml
    $allInstalled = @($oldPkgs + $newPkgs | Select-Object -Unique)

    # Si no hay lista <package> en ninguno de los dos XML, no asumir huerfano
    if ($allInstalled.Count -eq 0) { return $false }

    $prefixMap = @{
        "squid"           = "squid"
        "havp"            = "havp"
        "snort"           = "snort"
        "suricata"        = "suricata"
        "pfblocker"       = "pfblockerng"
        "pfb_"            = "pfblockerng"
        "bind"            = "bind"
        "dnssec"          = "bind"
        "zeek"            = "zeek"
        "arpwatch"        = "arpwatch"
        "haproxy"         = "haproxy"
        "acme"            = "acme"
        "wireguard"       = "wireguard"
        "zabbix"          = "zabbix"
        "syslog"          = "syslog-ng"
        "shellcmd"        = "shellcmd"
        "servicewatchdog" = "servicewatchdog"
        "service watchdog"= "servicewatchdog"
        "darkstat"        = "darkstat"
        "vpn_openvpn"     = "openvpn-client-export"
        "openvpn"         = "openvpn-client-export"
        "rrd"             = "rrd"
        "nmap"            = "nmap"
        "mailreport"      = "mailreport"
        "email report"    = "mailreport"
        "telegraf"        = "telegraf"
        "traffic_graph"   = "traffic_graphs"
        "miniupnpd"       = "miniupnpd"
        "patches"         = "system_patches"
        "system patches"  = "system_patches"
        "cron"            = "cron"
    }

    foreach ($prefix in $prefixMap.Keys) {
        if ($sub -like "$prefix*") {
            $expectedPkg = $prefixMap[$prefix]
            $cleanPrefix = $prefix -replace "[\s_-]", ""
            $cleanExpected = $expectedPkg -replace "[\s_-]", ""
            $isInstalled = ($allInstalled | Where-Object {
                $cleanInstalled = $_ -replace "[\s_-]", ""
                ($cleanInstalled -like "*$cleanExpected*") -or ($cleanInstalled -like "*$cleanPrefix*")
            }).Count -gt 0
            return (-not $isInstalled)
        }
    }

    $cleanSub = $sub -replace "[\s_-]", ""
    $matchDirect = ($allInstalled | Where-Object {
        $cleanInst = $_ -replace "[\s_-]", ""
        ($cleanInst -like "*$cleanSub*") -or ($cleanSub -like "*$cleanInst*")
    }).Count -gt 0
    return (-not $matchDirect)
}

function Get-AllSectionKeys {
    param([xml]$XmlDoc)
    $keys = New-Object System.Collections.Generic.List[string]
    if ($null -eq $XmlDoc) { return $keys }

    foreach ($node in $XmlDoc.SelectNodes("/pfsense/*")) {
        if ($node.NodeType -ne "Element") { continue }
        if ($node.Name -eq "installedpackages") {
            foreach ($sub in $node.ChildNodes) {
                if ($sub.NodeType -ne "Element") { continue }
                $fullKey = "installedpackages/$($sub.Name)"
                if (-not $keys.Contains($fullKey)) { $keys.Add($fullKey) }
            }
        } else {
            if (-not $keys.Contains($node.Name)) { $keys.Add($node.Name) }
        }
    }
    return $keys
}

# Funcion UNIFICADA: Calcula Status + Decision + Motivo de forma 100% coherente
function Get-UnifiedSectionEvaluation {
    param(
        [string]$SectionKey,
        [xml]$OldXml,
        [xml]$NewXml,
        [hashtable]$ActiveInterfacesMap
    )

    $hasOld = Test-SectionExistsInXml -XmlDoc $OldXml -SectionKey $SectionKey
    $hasNew = Test-SectionExistsInXml -XmlDoc $NewXml -SectionKey $SectionKey

    $oldStr = if ($hasOld) { Format-XmlNodes (Get-SectionNodes $OldXml $SectionKey) } else { "" }
    $newStr = if ($hasNew) { Format-XmlNodes (Get-SectionNodes $NewXml $SectionKey) } else { "" }

    # Determinar Estado real
    $status = if ($hasOld -and $hasNew) {
        if ($oldStr -eq $newStr) { "Igual" } else { "Diferente" }
    } elseif ($hasOld) {
        "Solo en Antiguo"
    } else {
        "Solo en Nuevo"
    }

    # 0. Paquete residual / huerfano (desinstalado en ambos)
    if (Test-IsOrphanPackageSection -SectionKey $SectionKey -OldXml $OldXml -NewXml $NewXml) {
        return @{
            Status   = $status
            Advice   = "EXCLUDE"
            IsOrphan = $true
            Reason   = "[RESIDUAL / HUERFANO] Paquete desinstalado. Recomendado NO MIGRAR."
        }
    }

    # 1. REGLA INQUEBRANTABLE: Si es "Solo en Nuevo" -> SIEMPRE Conservar Nuevo
    if (-not $hasOld -and $hasNew) {
        $msg = if ($SectionKey -like "installedpackages/*") {
            "Paquete/menu instalado en el Nuevo (mantener)."
        } else {
            "Seccion base del XML Nuevo (mantener)."
        }
        return @{
            Status   = "Solo en Nuevo"
            Advice   = "NEW"
            IsOrphan = $false
            Reason   = $msg
        }
    }

    # 2. REGLA INQUEBRANTABLE: Si es "Igual" -> Conservar Nuevo
    if ($status -eq "Igual") {
        return @{
            Status   = "Igual"
            Advice   = "NEW"
            IsOrphan = $false
            Reason   = "Configuracion identica en ambos firewalls."
        }
    }

    # 3. A partir de aqui solo entran secciones "Diferente" o "Solo en Antiguo"
    $activeIfValues = @($ActiveInterfacesMap.Values | ForEach-Object { $_.ToLower() })
    $activeLogicalIds = @($ActiveInterfacesMap.Keys | ForEach-Object { $_.ToLower() })

    # 3a. Dependencias por interfaz activa (WireGuard, PPPoE, OpenVPN)
    if ($SectionKey -like "installedpackages/wireguard*") {
        $hasWg = ($activeIfValues | Where-Object { $_ -like "tun_wg*" }).Count -gt 0
        if ($hasWg) { return @{ Status = $status; Advice = "OLD"; IsOrphan = $false; Reason = "[OBLIGATORIO] Tienes interfaces tun_wg activas." } }
        return @{ Status = $status; Advice = "EXCLUDE"; IsOrphan = $false; Reason = "No recomendado: No hay interfaces WireGuard (tun_wg) activas." }
    }
    if ($SectionKey -eq "ppps") {
        $hasPpp = ($activeIfValues | Where-Object { $_ -like "pppoe*" }).Count -gt 0
        if ($hasPpp) { return @{ Status = $status; Advice = "OLD"; IsOrphan = $false; Reason = "[OBLIGATORIO] Tienes una interfaz PPPoE activa." } }
        return @{ Status = $status; Advice = "EXCLUDE"; IsOrphan = $false; Reason = "No recomendado: No usas interfaces PPPoE." }
    }
    if ($SectionKey -in @("openvpn", "ovpnserver", "ovpnclient", "ovpncsc")) {
        $hasOvpn = ($activeIfValues | Where-Object { $_ -like "ovpn*" }).Count -gt 0
        if ($hasOvpn) { return @{ Status = $status; Advice = "OLD"; IsOrphan = $false; Reason = "[OBLIGATORIO] Tienes interfaces OpenVPN asignadas." } }
        return @{ Status = $status; Advice = "OLD"; IsOrphan = $false; Reason = "Recomendado: Hay configuracion OpenVPN en el Antiguo." }
    }

    # 3b. Suricata vinculado a interfaces logicas activas
    if ($SectionKey -like "installedpackages/suricata*") {
        $suriIfs = @()
        if ($null -ne $OldXml) {
            foreach ($n in $OldXml.SelectNodes("/pfsense/installedpackages/suricata//interface")) {
                if ($n.InnerText) { $suriIfs += $n.InnerText.Trim().ToLower() }
            }
        }
        if ($suriIfs.Count -gt 0) {
            $matched = @($suriIfs | Where-Object { $activeLogicalIds -contains $_ })
            if ($matched.Count -eq 0) {
                return @{ Status = $status; Advice = "EXCLUDE"; IsOrphan = $false; Reason = "No recomendado: Suricata escuchaba en ($($suriIfs -join ', ')), interfaces descartadas." }
            }
            return @{ Status = $status; Advice = "OLD"; IsOrphan = $false; Reason = "Recomendado: Suricata protege interfaces activas ($($matched -join ', '))." }
        }
        if ($hasNew) { return @{ Status = $status; Advice = "NEW"; IsOrphan = $false; Reason = "Suricata sin reglas en antiguo; mantener base del Nuevo." } }
    }

    # 3c. Hardware y sistema base del Nuevo
    if ($SectionKey -in @("system", "sysctl", "rrd", "revision", "version", "lastchange", "wizardtemp")) {
        if ($hasNew) { return @{ Status = $status; Advice = "NEW"; IsOrphan = $false; Reason = "Recomendado conservar del Nuevo (drivers, hardware y metadatos base)." } }
        return @{ Status = $status; Advice = "EXCLUDE"; IsOrphan = $false; Reason = "Metadato interno antiguo; no migrar." }
    }

    # 3d. Resto de configuraciones activas del Antiguo (reglas, alias, certificados, paquetes)
    if ($status -eq "Solo en Antiguo") {
        return @{ Status = $status; Advice = "OLD"; IsOrphan = $false; Reason = "Configuracion activa en el Antiguo (recomendado migrar)." }
    }
    return @{ Status = $status; Advice = "OLD"; IsOrphan = $false; Reason = "Diferente entre ambos firewalls (recomendado migrar del Antiguo)." }
}

function Merge-LogicalInterfaceReferences {
    param(
        [hashtable]$SectionPlan,
        [string]$SourceLogicalId,
        [string]$TargetLogicalId
    )
    $src = $SourceLogicalId.Trim().ToLower()
    $dst = $TargetLogicalId.Trim().ToLower()
    if (-not $src -or -not $dst -or $src -eq $dst) { return }

    foreach ($secKey in @($SectionPlan.Keys)) {
        if ($secKey -in @("interfaces", "vlans")) { continue }
        $xmlTxt = $SectionPlan[$secKey].CustomXml
        if ([string]::IsNullOrWhiteSpace($xmlTxt)) { continue }

        $updated = $xmlTxt -replace "(<interface>)$([regex]::Escape($src))(</interface>)", "`$1$dst`$2"
        $updated = $updated -replace "(<network>)$([regex]::Escape($src))(</network>)", "`$1$dst`$2"
        $updated = $updated -replace "(<network>)$([regex]::Escape($src))ip(</network>)", "`$1${dst}ip`$2"
        $updated = $updated -replace "(<members>.*?\b)$([regex]::Escape($src))(\b.*?</members>)", "`$1$dst`$2"

        if ($secKey -eq "dhcpd") {
            try {
                [xml]$dhcpDoc = "<root>$updated</root>"
                $dhcpRoot = $dhcpDoc.root.SelectSingleNode("dhcpd")
                if ($null -ne $dhcpRoot) {
                    $srcDhcp = $dhcpRoot.SelectSingleNode($src)
                    $dstDhcp = $dhcpRoot.SelectSingleNode($dst)
                    if ($null -ne $srcDhcp) {
                        if ($null -eq $dstDhcp) {
                            $newNode = $dhcpDoc.CreateElement($dst)
                            $newNode.InnerXml = $srcDhcp.InnerXml
                            [void]$dhcpRoot.ReplaceChild($newNode, $srcDhcp)
                        } else {
                            [void]$dhcpRoot.RemoveChild($srcDhcp)
                        }
                        $updated = Format-XmlNodes @($dhcpRoot)
                    }
                }
            } catch { }
        }

        if ($updated -ne $xmlTxt) {
            $SectionPlan[$secKey].CustomXml = $updated
        }
    }
}

function Get-InterfaceRoleAndSuggestion {
    param([xml]$OldXml, [xml]$NewXml, [string]$OldPhysName, [string[]]$AvailableTargets)

    $oldRoles = New-Object System.Collections.Generic.List[string]
    $pppPortsMap = @{}
    $vlanParentMap = @{}

    if ($null -ne $OldXml) {
        foreach ($v in $OldXml.SelectNodes("/pfsense/vlans/vlan")) {
            $vIf = Get-NodeText $v "vlanif"
            $vPar = Get-NodeText $v "if"
            $vTag = Get-NodeText $v "tag"
            if (-not $vIf -and $vPar -and $vTag) { $vIf = "$vPar.$vTag" }
            if ($vIf -and $vPar) { $vlanParentMap[$vIf] = $vPar }
            if ($vPar -eq $OldPhysName -and $vTag) {
                if (-not $oldRoles.Contains("VLAN $vTag")) { $oldRoles.Add("VLAN $vTag") }
            }
        }
        foreach ($ppp in $OldXml.SelectNodes("/pfsense/ppps/ppp")) {
            $pIf = Get-NodeText $ppp "if"
            $pPortRaw = Get-NodeText $ppp "ports"
            $pBase = if ($vlanParentMap.ContainsKey($pPortRaw)) { $vlanParentMap[$pPortRaw] } else { $pPortRaw.Split(".")[0] }
            if ($pIf -and $pBase) { $pppPortsMap[$pIf] = $pBase }
        }
        foreach ($ifNode in $OldXml.SelectNodes("/pfsense/interfaces/*")) {
            $rawIf = Get-NodeText $ifNode "if"
            $base = $rawIf.Split(".")[0]
            $directMatch = ($base -eq $OldPhysName)
            $indirectBase = if ($pppPortsMap.ContainsKey($base)) { $pppPortsMap[$base] } else { $base }
            if ($directMatch -or ($indirectBase -eq $OldPhysName)) {
                $descr = Get-NodeText $ifNode "descr"
                $tag = if ($descr) { "$($ifNode.Name.ToUpper()) ($descr)" } else { $ifNode.Name.ToUpper() }
                if (-not $oldRoles.Contains($tag)) { $oldRoles.Add($tag) }
            }
        }
    }
    $roleSummary = if ($oldRoles.Count -gt 0) { $oldRoles -join ", " } else { "Sin asignar" }

    $suggested = "(NO MIGRAR)"
    if ($AvailableTargets -contains $OldPhysName) {
        $suggested = $OldPhysName
    } elseif ($null -ne $NewXml) {
        $newPppMap = @{}
        foreach ($ppp in $NewXml.SelectNodes("/pfsense/ppps/ppp")) {
            $pIf = Get-NodeText $ppp "if"; $pPort = (Get-NodeText $ppp "ports").Split(".")[0]
            if ($pIf -and $pPort) { $newPppMap[$pIf] = $pPort }
        }
        $isOldWan = ($oldRoles | Where-Object { $_ -like "WAN*" }).Count -gt 0
        $isOldLan = ($oldRoles | Where-Object { $_ -like "LAN*" }).Count -gt 0

        if ($isOldWan) {
            $nWan = (Get-NodeText ($NewXml.SelectSingleNode("/pfsense/interfaces/wan")) "if").Split(".")[0]
            if ($newPppMap.ContainsKey($nWan)) { $nWan = $newPppMap[$nWan] }
            if ($nWan -and ($AvailableTargets -contains $nWan)) { $suggested = $nWan }
        } elseif ($isOldLan) {
            $nLan = (Get-NodeText ($NewXml.SelectSingleNode("/pfsense/interfaces/lan")) "if").Split(".")[0]
            if ($newPppMap.ContainsKey($nLan)) { $nLan = $newPppMap[$nLan] }
            if ($nLan -and ($AvailableTargets -contains $nLan)) { $suggested = $nLan }
        }
    }

    return @{ Roles = $roleSummary; Suggested = $suggested }
}

function Sync-GeneratedNetworkSections {
    param(
        [hashtable]$SectionPlan,
        [System.Data.DataTable]$IfTable,
        [System.Data.DataTable]$VlanTable,
        [xml]$OldXml,
        [xml]$NewXml
    )
    if ($null -eq $IfTable -or $null -eq $VlanTable) { return }

    [xml]$tmpDoc = "<pfsense></pfsense>"
    $physChangeMap = @{}
    $removedLogicalIds = New-Object System.Collections.Generic.List[string]
    $hasPppoe = $false

    $ifRoot = $tmpDoc.CreateElement("interfaces")
    foreach ($row in $IfTable.Rows) {
        $id = "$($row['ID Logico'])".Trim()
        $oldPhys = "$($row['Interfaz Antiguo'])".Trim()
        $newPhys = "$($row['Interfaz Migrada'])".Trim()
        $newDescr = "$($row['Descripcion'])".Trim()

        if ($oldPhys -and $newPhys -and $newPhys -ne "(NO MIGRAR)") {
            $oldBase = $oldPhys.Split(".")[0]
            $newBase = $newPhys.Split(".")[0]
            if ($oldBase -ne $newBase) { $physChangeMap[$oldBase] = $newBase }
        }
        if ($newPhys -eq "(NO MIGRAR)" -or [string]::IsNullOrWhiteSpace($newPhys)) {
            $removedLogicalIds.Add($id.ToLower())
            continue
        }
        if ($newPhys.ToLower() -like "pppoe*") { $hasPppoe = $true }

        $srcIf = if ($null -ne $OldXml) { $OldXml.SelectSingleNode("/pfsense/interfaces/*[local-name()='$id']") } else { $null }
        if ($null -eq $srcIf -and $null -ne $NewXml) { $srcIf = $NewXml.SelectSingleNode("/pfsense/interfaces/*[local-name()='$id']") }
        if ($null -ne $srcIf) {
            $imp = $tmpDoc.ImportNode($srcIf, $true)
            if ($null -ne $imp.SelectSingleNode("if")) { $imp.SelectSingleNode("if").InnerText = $newPhys }
            if ($null -ne $imp.SelectSingleNode("descr")) { $imp.SelectSingleNode("descr").InnerText = $newDescr }
            [void]$ifRoot.AppendChild($imp)
        }
    }
    if ($SectionPlan.ContainsKey("interfaces")) {
        if ($ifRoot.ChildNodes.Count -gt 0) {
            $SectionPlan["interfaces"].Decision = "OLD"
            $SectionPlan["interfaces"].CustomXml = Format-XmlNodes @($ifRoot)
            $SectionPlan["interfaces"].IsMandatory = $true
            $SectionPlan["interfaces"].Note = "[OBLIGATORIO] Regenerado automaticamente desde Revision 1 ($($ifRoot.ChildNodes.Count) interfaces)."
        } else {
            $SectionPlan["interfaces"].Decision = "EXCLUDE"
            $SectionPlan["interfaces"].CustomXml = ""
            $SectionPlan["interfaces"].IsMandatory = $false
            $SectionPlan["interfaces"].Note = "No recomendado: Todas las interfaces se marcaron como (NO MIGRAR)."
        }
    }

    $vlanRoot = $tmpDoc.CreateElement("vlans")
    foreach ($row in $VlanTable.Rows) {
        $tag = "$($row['VLAN Tag'])".Trim()
        $oldParent = "$($row['Padre Antiguo'])".Trim()
        $newParent = "$($row['Padre Migrado'])".Trim()
        $newDescr = "$($row['Descripcion'])".Trim()

        if ($oldParent -and $newParent -and $newParent -ne "(NO MIGRAR)" -and $oldParent -ne $newParent) {
            $physChangeMap[$oldParent] = $newParent
        }
        if ($newParent -eq "(NO MIGRAR)" -or [string]::IsNullOrWhiteSpace($newParent)) { continue }

        $srcVlan = if ($null -ne $OldXml) { $OldXml.SelectSingleNode("/pfsense/vlans/vlan[tag='$tag' and if='$oldParent']") } else { $null }
        if ($null -eq $srcVlan -and $null -ne $OldXml) { $srcVlan = $OldXml.SelectSingleNode("/pfsense/vlans/vlan[tag='$tag']") }
        if ($null -eq $srcVlan -and $null -ne $NewXml) { $srcVlan = $NewXml.SelectSingleNode("/pfsense/vlans/vlan[tag='$tag']") }
        if ($null -ne $srcVlan) {
            $impV = $tmpDoc.ImportNode($srcVlan, $true)
            if ($null -ne $impV.SelectSingleNode("if")) { $impV.SelectSingleNode("if").InnerText = $newParent }
            if ($null -ne $impV.SelectSingleNode("vlanif")) { $impV.SelectSingleNode("vlanif").InnerText = "$newParent.$tag" }
            if ($null -ne $impV.SelectSingleNode("descr")) { $impV.SelectSingleNode("descr").InnerText = $newDescr }
            [void]$vlanRoot.AppendChild($impV)
        }
    }
    if ($SectionPlan.ContainsKey("vlans")) {
        if ($vlanRoot.ChildNodes.Count -gt 0) {
            $SectionPlan["vlans"].Decision = "OLD"
            $SectionPlan["vlans"].CustomXml = Format-XmlNodes @($vlanRoot)
            $SectionPlan["vlans"].IsMandatory = $true
            $SectionPlan["vlans"].Note = "[OBLIGATORIO] VLANs regeneradas con los nuevos padres (Revision 1)."
        } else {
            $SectionPlan["vlans"].Decision = "EXCLUDE"
            $SectionPlan["vlans"].CustomXml = ""
            $SectionPlan["vlans"].IsMandatory = $false
            $SectionPlan["vlans"].Note = "Sin VLANs activas seleccionadas."
        }
    }

    if ($SectionPlan.ContainsKey("ppps")) {
        if ($hasPppoe) {
            $pppXml = $SectionPlan["ppps"].CustomXml
            if ([string]::IsNullOrWhiteSpace($pppXml)) { $pppXml = Format-XmlNodes (Get-SectionNodes $OldXml "ppps") }
            foreach ($oldKey in $physChangeMap.Keys) {
                $pppXml = $pppXml -replace "(<ports>)$([regex]::Escape($oldKey))(\.\d+)?(</ports>)", "`$1$($physChangeMap[$oldKey])`$2`$3"
            }
            $SectionPlan["ppps"].Decision = "OLD"
            $SectionPlan["ppps"].CustomXml = $pppXml
            $SectionPlan["ppps"].IsMandatory = $true
            $SectionPlan["ppps"].Note = "[OBLIGATORIO] PPPoE activo con puertos actualizados."
        } else {
            $SectionPlan["ppps"].IsMandatory = $false
            $SectionPlan["ppps"].Decision = "EXCLUDE"
            $SectionPlan["ppps"].CustomXml = ""
            $SectionPlan["ppps"].Note = "No recomendado: No hay interfaces PPPoE seleccionadas."
        }
    }

    if ($SectionPlan.ContainsKey("dhcpd") -and -not [string]::IsNullOrWhiteSpace($SectionPlan["dhcpd"].CustomXml) -and $removedLogicalIds.Count -gt 0) {
        try {
            [xml]$dDoc = "<root>$($SectionPlan['dhcpd'].CustomXml)</root>"
            $dRoot = $dDoc.root.SelectSingleNode("dhcpd")
            if ($null -ne $dRoot) {
                foreach ($rem in $removedLogicalIds) {
                    $dead = $dRoot.SelectSingleNode("*[local-name()='$rem']")
                    if ($null -ne $dead) { [void]$dRoot.RemoveChild($dead) }
                }
                $SectionPlan["dhcpd"].CustomXml = Format-XmlNodes @($dRoot)
            }
        } catch { }
    }
}

function Test-NetworkConfigurationIntegrity {
    param(
        [System.Data.DataTable]$IfTable,
        [System.Data.DataTable]$VlanTable,
        [hashtable]$SectionPlan
    )
    $errors = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]

    if ($null -eq $IfTable) { return @{ Errors = $errors; Warnings = $warnings } }

    $activeVlanIfs = New-Object System.Collections.Generic.List[string]
    if ($null -ne $VlanTable) {
        foreach ($vr in $VlanTable.Rows) {
            $tag = "$($vr['VLAN Tag'])".Trim()
            $par = "$($vr['Padre Migrado'])".Trim()
            if ($par -and $par -ne "(NO MIGRAR)") { $activeVlanIfs.Add("$par.$tag") }
        }
    }

    $activeLogicalIds = New-Object System.Collections.Generic.List[string]
    $hasPppoe = $false
    foreach ($ir in $IfTable.Rows) {
        $id = "$($ir['ID Logico'])".Trim().ToLower()
        $phys = "$($ir['Interfaz Migrada'])".Trim()
        if (-not $phys -or $phys -eq "(NO MIGRAR)") { continue }

        $activeLogicalIds.Add($id)
        if ($phys.ToLower() -like "pppoe*") { $hasPppoe = $true }

        if ($phys -match "^([^\.]+)\.(\d+)$") {
            if (-not $activeVlanIfs.Contains($phys)) {
                $errors.Add("Interfaz '$($id.ToUpper())' usa '$phys', pero la VLAN $($Matches[2]) sobre '$($Matches[1])' no existe o esta en (NO MIGRAR).")
            }
        }
    }

    if ($activeLogicalIds.Count -eq 0) {
        $errors.Add("CRITICO: No hay ninguna interfaz seleccionada. El firewall quedara incomunicado.")
    } else {
        if (-not $activeLogicalIds.Contains("lan")) { $warnings.Add("No hay interfaz 'LAN' activa (asegurate de tener acceso WebGUI por otra OPTx).") }
        if (-not $activeLogicalIds.Contains("wan")) { $warnings.Add("No hay interfaz 'WAN' activa.") }
    }

    if ($hasPppoe -and $SectionPlan.ContainsKey("ppps") -and $SectionPlan["ppps"].CustomXml) {
        try {
            [xml]$pDoc = "<root>$($SectionPlan['ppps'].CustomXml)</root>"
            foreach ($portN in $pDoc.SelectNodes("//ppp/ports")) {
                $pTarget = $portN.InnerText.Trim()
                if ($pTarget -match "^([^\.]+)\.(\d+)$" -and (-not $activeVlanIfs.Contains($pTarget))) {
                    $errors.Add("PPPoE apunta a '$pTarget', pero esa VLAN no esta activa en la tabla de VLANs.")
                }
            }
        } catch { }
    }

    return @{ Errors = $errors; Warnings = $warnings }
}

function Export-MigratedXml {
    param(
        [string]$FilePath,
        [hashtable]$SectionPlan,
        [System.Data.DataTable]$IfTable,
        [System.Data.DataTable]$VlanTable,
        [xml]$OldXml
    )

    [xml]$outXml = "<pfsense></pfsense>"
    $pkgContainer = $outXml.CreateElement("installedpackages")
    $hasPackages = $false

    $excludedTokens = New-Object System.Collections.Generic.List[string]
    foreach ($k in $SectionPlan.Keys) {
        if ($k -like "installedpackages/*" -and $SectionPlan[$k].Decision -eq "EXCLUDE") {
            $subName = $k.Substring(18).ToLower()
            if ($subName -notin @("package", "menu", "service", "tab")) {
                if (-not $excludedTokens.Contains($subName)) { $excludedTokens.Add($subName) }
                foreach ($rootPkg in @("squid", "havp", "snort", "suricata", "pfblocker", "bind", "dnssec", "zeek", "arpwatch", "haproxy", "acme", "wireguard", "zabbix", "syslogng", "shellcmd", "darkstat")) {
                    if ($subName -like "$rootPkg*" -and -not $excludedTokens.Contains($rootPkg)) { $excludedTokens.Add($rootPkg) }
                }
            }
        }
    }

    foreach ($key in $SectionPlan.Keys) {
        $plan = $SectionPlan[$key]
        if ($plan.Decision -eq "EXCLUDE" -or [string]::IsNullOrWhiteSpace($plan.CustomXml)) { continue }

        $cleanXmlText = [regex]::Replace($plan.CustomXml, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
        try { [xml]$frag = "<root>$cleanXmlText</root>" }
        catch { throw "Error de sintaxis XML en la seccion '$key': $($_.Exception.Message)" }

        foreach ($child in $frag.root.ChildNodes) {
            if ($child.NodeType -ne "Element") { continue }

            if ($key -in @("installedpackages/package", "installedpackages/menu", "installedpackages/service", "installedpackages/tab") -and $excludedTokens.Count -gt 0) {
                $innerBlob = $child.InnerXml.ToLower()
                $isDeadEntry = $false
                foreach ($ex in $excludedTokens) {
                    if ($innerBlob -match "\b$([regex]::Escape($ex))") { $isDeadEntry = $true; break }
                }
                if ($isDeadEntry) { continue }
            }

            $imported = $outXml.ImportNode($child, $true)
            if ($key -like "installedpackages/*") {
                [void]$pkgContainer.AppendChild($imported)
                $hasPackages = $true
            } else {
                [void]$outXml.DocumentElement.AppendChild($imported)
            }
        }
    }

    if ($null -ne $OldXml -and $hasPackages) {
        $existingPkgNames = New-Object System.Collections.Generic.List[string]
        foreach ($ep in $pkgContainer.SelectNodes("package/name")) { $existingPkgNames.Add($ep.InnerText.Trim().ToLower()) }
        foreach ($k in $SectionPlan.Keys) {
            if ($k -like "installedpackages/*" -and $SectionPlan[$k].Decision -eq "OLD") {
                $sub = $k.Substring(18).ToLower()
                if ($sub -in @("package", "menu", "service", "tab")) { continue }
                foreach ($oldPkgNode in $OldXml.SelectNodes("/pfsense/installedpackages/package")) {
                    $pName = (Get-NodeText $oldPkgNode "name").ToLower()
                    $pCfg  = (Get-NodeText $oldPkgNode "configurationfile").ToLower()
                    if (($pName -and $sub -like "*$pName*") -or ($pCfg -and $pCfg -like "*$sub*")) {
                        if (-not $existingPkgNames.Contains($pName)) {
                            $impPkg = $outXml.ImportNode($oldPkgNode, $true)
                            [void]$pkgContainer.AppendChild($impPkg)
                            $existingPkgNames.Add($pName)
                        }
                    }
                }
            }
        }
    }

    if ($hasPackages) {
        $byLowerName = @{}
        foreach ($node in @($pkgContainer.ChildNodes)) {
            if ($node.Name -in @("package", "menu", "service", "tab")) { continue }
            $low = $node.Name.ToLower()
            if ($byLowerName.ContainsKey($low)) {
                $existing = $byLowerName[$low]
                if ([string]::IsNullOrWhiteSpace($existing.InnerXml) -and -not [string]::IsNullOrWhiteSpace($node.InnerXml)) {
                    [void]$pkgContainer.RemoveChild($existing)
                    $byLowerName[$low] = $node
                } elseif ([string]::IsNullOrWhiteSpace($node.InnerXml)) {
                    [void]$pkgContainer.RemoveChild($node)
                }
            } else { $byLowerName[$low] = $node }
        }
        [void]$outXml.DocumentElement.AppendChild($pkgContainer)
    }

    $physChangeMap = @{}
    $removedLogicalIds = New-Object System.Collections.Generic.List[string]

    if ($null -ne $IfTable -and $IfTable.Rows.Count -gt 0) {
        $ifRoot = $outXml.SelectSingleNode("/pfsense/interfaces")
        if ($null -eq $ifRoot) { $ifRoot = $outXml.CreateElement("interfaces"); [void]$outXml.DocumentElement.AppendChild($ifRoot) }
        foreach ($row in $IfTable.Rows) {
            $id = "$($row['ID Logico'])".Trim()
            $oldPhys = "$($row['Interfaz Antiguo'])".Trim()
            $newPhys = "$($row['Interfaz Migrada'])".Trim()
            $newDescr = "$($row['Descripcion'])".Trim()

            if ($oldPhys -and $newPhys -and $newPhys -ne "(NO MIGRAR)") {
                $oldBase = $oldPhys.Split(".")[0]; $newBase = $newPhys.Split(".")[0]
                if ($oldBase -ne $newBase) { $physChangeMap[$oldBase] = $newBase }
            }

            $ifNode = $ifRoot.SelectSingleNode("*[local-name()='$id']")
            if ($newPhys -eq "(NO MIGRAR)" -or [string]::IsNullOrWhiteSpace($newPhys)) {
                if ($null -ne $ifNode) { [void]$ifRoot.RemoveChild($ifNode) }
                if (-not $removedLogicalIds.Contains($id.ToLower())) { $removedLogicalIds.Add($id.ToLower()) }
                continue
            }

            if ($null -eq $ifNode -and $null -ne $OldXml) {
                $srcIf = $OldXml.SelectSingleNode("/pfsense/interfaces/*[local-name()='$id']")
                if ($null -ne $srcIf) { $ifNode = $outXml.ImportNode($srcIf, $true); [void]$ifRoot.AppendChild($ifNode) }
            }
            if ($null -ne $ifNode) {
                if ($null -ne $ifNode.SelectSingleNode("if")) { $ifNode.SelectSingleNode("if").InnerText = $newPhys }
                if ($null -ne $ifNode.SelectSingleNode("descr")) { $ifNode.SelectSingleNode("descr").InnerText = $newDescr }
            }
        }
    }

    if ($removedLogicalIds.Count -gt 0) {
        $dhcpRoot = $outXml.SelectSingleNode("/pfsense/dhcpd")
        if ($null -ne $dhcpRoot) {
            foreach ($remId in $removedLogicalIds) {
                $deadDhcp = $dhcpRoot.SelectSingleNode("*[local-name()='$remId']")
                if ($null -ne $deadDhcp) { [void]$dhcpRoot.RemoveChild($deadDhcp) }
            }
        }
        $gwRoot = $outXml.SelectSingleNode("/pfsense/gateways")
        if ($null -ne $gwRoot) {
            foreach ($gwItem in @($gwRoot.SelectNodes("gateway_item"))) {
                $gwIf = (Get-NodeText $gwItem "interface").ToLower()
                if ($removedLogicalIds.Contains($gwIf)) { [void]$gwRoot.RemoveChild($gwItem) }
            }
        }
    }

    if ($null -ne $VlanTable -and $VlanTable.Rows.Count -gt 0) {
        $vlanRoot = $outXml.SelectSingleNode("/pfsense/vlans")
        if ($null -eq $vlanRoot) { $vlanRoot = $outXml.CreateElement("vlans"); [void]$outXml.DocumentElement.AppendChild($vlanRoot) }
        foreach ($row in $VlanTable.Rows) {
            $tag = "$($row['VLAN Tag'])".Trim()
            $oldParent = "$($row['Padre Antiguo'])".Trim()
            $newParent = "$($row['Padre Migrado'])".Trim()
            $newDescr = "$($row['Descripcion'])".Trim()

            if ($oldParent -and $newParent -and $newParent -ne "(NO MIGRAR)" -and $oldParent -ne $newParent) { $physChangeMap[$oldParent] = $newParent }

            $vNode = $vlanRoot.SelectSingleNode("vlan[tag='$tag' and (if='$oldParent' or if='$newParent')]")
            if ($null -eq $vNode) { $vNode = $vlanRoot.SelectSingleNode("vlan[tag='$tag']") }

            if ($newParent -eq "(NO MIGRAR)" -or [string]::IsNullOrWhiteSpace($newParent)) {
                if ($null -ne $vNode) { [void]$vlanRoot.RemoveChild($vNode) }
                continue
            }

            if ($null -eq $vNode -and $null -ne $OldXml) {
                $srcVlan = $OldXml.SelectSingleNode("/pfsense/vlans/vlan[tag='$tag' and if='$oldParent']")
                if ($null -eq $srcVlan) { $srcVlan = $OldXml.SelectSingleNode("/pfsense/vlans/vlan[tag='$tag']") }
                if ($null -ne $srcVlan) { $vNode = $outXml.ImportNode($srcVlan, $true); [void]$vlanRoot.AppendChild($vNode) }
            }
            if ($null -ne $vNode) {
                if ($null -ne $vNode.SelectSingleNode("if")) { $vNode.SelectSingleNode("if").InnerText = $newParent }
                if ($null -ne $vNode.SelectSingleNode("vlanif")) { $vNode.SelectSingleNode("vlanif").InnerText = "$newParent.$tag" }
                if ($null -ne $vNode.SelectSingleNode("descr")) { $vNode.SelectSingleNode("descr").InnerText = $newDescr }
            }
        }
    }

    if ($physChangeMap.Count -gt 0) {
        foreach ($portNode in $outXml.SelectNodes("/pfsense/ppps/ppp/ports")) {
            $pVal = $portNode.InnerText.Trim()
            if ($pVal -match "^([^\.]+)(\.\d+)?$" -and $physChangeMap.ContainsKey($Matches[1])) {
                $portNode.InnerText = "$($physChangeMap[$Matches[1]])$($Matches[2])"
            }
        }
    }

    foreach ($emptyTag in @("vlans", "ppps", "qinqs", "bridges", "laggs", "gifs", "gres")) {
        $nCheck = $outXml.SelectSingleNode("/pfsense/$emptyTag")
        if ($null -ne $nCheck -and $nCheck.ChildNodes.Count -eq 0) { [void]$outXml.DocumentElement.RemoveChild($nCheck) }
    }

    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true; $settings.IndentChars = "  "; $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $writer = [System.Xml.XmlWriter]::Create($FilePath, $settings)
    $outXml.Save($writer); $writer.Close()
}
