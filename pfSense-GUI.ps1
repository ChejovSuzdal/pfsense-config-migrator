# ==============================================================================
# pfSense-GUI.ps1 - Interfaz Grafica Principal (Punto de Entrada)
# Proyecto:    pfSense Hardware Migration Studio (pfsense-config-migrator)
# Descripcion: Ventana principal en Windows Forms. Gestiona la carga de los
#              XML antiguo y nuevo, las pestanas de mapeo de red (Interfaces y
#              VLANs), el comparador/editor Diff XML por secciones y la
#              validacion final antes de exportar.
#              Requiere pfSense-Core.ps1 y pfSense-Wizard.ps1 en la misma ruta.
#
# Ejecucion:   powershell -ExecutionPolicy Bypass -File .\pfSense-GUI.ps1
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

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

. "$PSScriptRoot\pfSense-Core.ps1"
. "$PSScriptRoot\pfSense-Wizard.ps1"

$script:OldXml = $null
$script:NewXml = $null
$script:SectionPlan = @{}
$script:ActiveCategory = "Todas"
$script:AvailableTargets = @()

$form = New-Object System.Windows.Forms.Form
$form.Text = "pfSense Hardware Migration Studio v3 (Wizard + ComboBox + Diff)"
$form.Size = New-Object System.Drawing.Size(1380, 860)
$form.StartPosition = "CenterScreen"
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

# --- BARRA SUPERIOR ---
$topPanel = New-Object System.Windows.Forms.Panel
$topPanel.Dock = "Top"; $topPanel.Height = 54; $topPanel.BackColor = [System.Drawing.Color]::FromArgb(238, 242, 247)

$btnLoadOld = New-Object System.Windows.Forms.Button
$btnLoadOld.Text = "1. Cargar XML Antiguo"; $btnLoadOld.Location = New-Object System.Drawing.Point(10, 11); $btnLoadOld.Size = New-Object System.Drawing.Size(165, 32)

$lblOldFile = New-Object System.Windows.Forms.Label
$lblOldFile.Text = "Sin cargar"; $lblOldFile.Location = New-Object System.Drawing.Point(180, 18); $lblOldFile.Size = New-Object System.Drawing.Size(150, 20); $lblOldFile.ForeColor = [System.Drawing.Color]::DarkRed

$btnLoadNew = New-Object System.Windows.Forms.Button
$btnLoadNew.Text = "2. Cargar XML Nuevo"; $btnLoadNew.Location = New-Object System.Drawing.Point(335, 11); $btnLoadNew.Size = New-Object System.Drawing.Size(165, 32)

$lblNewFile = New-Object System.Windows.Forms.Label
$lblNewFile.Text = "Sin cargar"; $lblNewFile.Location = New-Object System.Drawing.Point(505, 18); $lblNewFile.Size = New-Object System.Drawing.Size(150, 20); $lblNewFile.ForeColor = [System.Drawing.Color]::DarkRed

$btnWizard = New-Object System.Windows.Forms.Button
$btnWizard.Text = "Asistente Paso a Paso (Wizard)"
$btnWizard.Location = New-Object System.Drawing.Point(675, 10); $btnWizard.Size = New-Object System.Drawing.Size(230, 34)
$btnWizard.BackColor = [System.Drawing.Color]::FromArgb(30, 90, 165); $btnWizard.ForeColor = [System.Drawing.Color]::White
$btnWizard.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)

$btnExport = New-Object System.Windows.Forms.Button
$btnExport.Text = "3. Validar y Exportar XML Migrado..."
$btnExport.Location = New-Object System.Drawing.Point(1080, 10); $btnExport.Size = New-Object System.Drawing.Size(270, 34)
$btnExport.BackColor = [System.Drawing.Color]::FromArgb(40, 130, 80); $btnExport.ForeColor = [System.Drawing.Color]::White
$btnExport.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)

$topPanel.Controls.AddRange(@($btnLoadOld, $lblOldFile, $btnLoadNew, $lblNewFile, $btnWizard, $btnExport))
$form.Controls.Add($topPanel)

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Dock = "Fill"
$form.Controls.Add($tabs)
$tabs.BringToFront()

# ==============================================================================
# PESTANA 1: INTERFACES Y VLANS CON COMBOBOX REALES
# ==============================================================================
$tabNet = New-Object System.Windows.Forms.TabPage
$tabNet.Text = "Revision 1: Interfaces y VLANs (Con Desplegables)"

$netSplit = New-Object System.Windows.Forms.SplitContainer
$netSplit.Dock = "Fill"; $netSplit.Orientation = "Horizontal"; $netSplit.SplitterDistance = 230
$tabNet.Controls.Add($netSplit)

$grpNicMap = New-Object System.Windows.Forms.GroupBox
$grpNicMap.Text = "A) Equivalencia de Tarjetas Fisicas y Tuneles (Haz clic en la celda derecha para abrir el desplegable)"
$grpNicMap.Dock = "Fill"

# TableLayoutPanel de 2 columnas: Izquierda (100% para la tabla) | Derecha (340px fijos para el boton)
$nicLayout = New-Object System.Windows.Forms.TableLayoutPanel
$nicLayout.Dock = "Fill"
$nicLayout.ColumnCount = 2
$nicLayout.RowCount = 1
[void]$nicLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$nicLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 345)))
[void]$nicLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))

$dgvNicMap = New-Object System.Windows.Forms.DataGridView
$dgvNicMap.Dock = "Fill"
$dgvNicMap.AllowUserToAddRows = $false
$dgvNicMap.RowHeadersVisible = $false
$dgvNicMap.AutoSizeColumnsMode = "Fill"
$dgvNicMap.EditMode = "EditOnEnter"

$nicRightPanel = New-Object System.Windows.Forms.Panel
$nicRightPanel.Dock = "Fill"

$btnApplyNicMap = New-Object System.Windows.Forms.Button
$btnApplyNicMap.Text = "Aplicar Mapeo y Comprobar Duplicados"
$btnApplyNicMap.Location = New-Object System.Drawing.Point(12, 12)
$btnApplyNicMap.Size = New-Object System.Drawing.Size(320, 36)
$btnApplyNicMap.BackColor = [System.Drawing.Color]::FromArgb(220, 235, 252)

$btnAddTargetNic = New-Object System.Windows.Forms.Button
$btnAddTargetNic.Text = "+ Añadir Tarjeta Libre al Desplegable"
$btnAddTargetNic.Location = New-Object System.Drawing.Point(12, 54)
$btnAddTargetNic.Size = New-Object System.Drawing.Size(320, 30)
$btnAddTargetNic.Add_Click({
    Add-Type -AssemblyName Microsoft.VisualBasic
    $newNic = [Microsoft.VisualBasic.Interaction]::InputBox("Escribe el nombre de la interfaz fisica libre en el hardware nuevo (ej. ix2, igb0, re0):", "Añadir Interfaz Destino", "")
    $newNic = $newNic.Trim()
    if ($newNic -and ($script:AvailableTargets -notcontains $newNic)) {
        $script:AvailableTargets = @($script:AvailableTargets + $newNic | Sort-Object)
        $col = $dgvNicMap.Columns[3]
        if ($col -is [System.Windows.Forms.DataGridViewComboBoxColumn] -and -not $col.Items.Contains($newNic)) {
            [void]$col.Items.Add($newNic)
        }
        [System.Windows.Forms.MessageBox]::Show("Interfaz '$newNic' añadida a los desplegables.", "Añadida", "OK", "Information")
    }
})

$lblNetValidation = New-Object System.Windows.Forms.Label
$lblNetValidation.Text = "Carga ambos XML para iniciar el Asistente o editar manualmente."
$lblNetValidation.Location = New-Object System.Drawing.Point(12, 92)
$lblNetValidation.Size = New-Object System.Drawing.Size(320, 100)
$lblNetValidation.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)

$nicRightPanel.Controls.AddRange(@($btnApplyNicMap, $btnAddTargetNic, $lblNetValidation))

$nicLayout.Controls.Add($dgvNicMap, 0, 0)
$nicLayout.Controls.Add($nicRightPanel, 1, 0)
$grpNicMap.Controls.Add($nicLayout)
$netSplit.Panel1.Controls.Add($grpNicMap)

$subTabsNet = New-Object System.Windows.Forms.TabControl
$subTabsNet.Dock = "Fill"

$tpIfEdit = New-Object System.Windows.Forms.TabPage
$tpIfEdit.Text = "Interfaces Asignadas (WAN, LAN, OPTx)"
$dgvIfCompare = New-Object System.Windows.Forms.DataGridView
$dgvIfCompare.Dock = "Fill"; $dgvIfCompare.AllowUserToAddRows = $false; $dgvIfCompare.RowHeadersVisible = $false; $dgvIfCompare.AutoSizeColumnsMode = "Fill"
$tpIfEdit.Controls.Add($dgvIfCompare)

$tpVlanEdit = New-Object System.Windows.Forms.TabPage
$tpVlanEdit.Text = "VLANs Configuradas"
$dgvVlanCompare = New-Object System.Windows.Forms.DataGridView
$dgvVlanCompare.Dock = "Fill"; $dgvVlanCompare.AllowUserToAddRows = $false; $dgvVlanCompare.RowHeadersVisible = $false; $dgvVlanCompare.AutoSizeColumnsMode = "Fill"
$tpVlanEdit.Controls.Add($dgvVlanCompare)

$subTabsNet.TabPages.AddRange(@($tpIfEdit, $tpVlanEdit))
$netSplit.Panel2.Controls.Add($subTabsNet)


# ==============================================================================
# PESTANA 2: REVISION POR COMPONENTES Y DIFF XML
# ==============================================================================
$tabSec = New-Object System.Windows.Forms.TabPage
$tabSec.Text = "Revision 2: Secciones y Comparador XML"

$catBar = New-Object System.Windows.Forms.Panel
$catBar.Dock = "Top"; $catBar.Height = 44; $catBar.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)

$lblCat = New-Object System.Windows.Forms.Label
$lblCat.Text = "Filtrar componente:"; $lblCat.Location = New-Object System.Drawing.Point(10, 13); $lblCat.AutoSize = $true
$lblCat.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$catBar.Controls.Add($lblCat)

$catNames = @("Todas", "Sistema", "Red y Firewall", "Servicios", "Paquetes")
$catButtons = @()
$xPos = 140
foreach ($cName in $catNames) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $cName; $b.Tag = $cName; $b.Location = New-Object System.Drawing.Point($xPos, 7); $b.Size = New-Object System.Drawing.Size(115, 29)
    $b.BackColor = if ($cName -eq "Todas") { [System.Drawing.Color]::FromArgb(200, 225, 255) } else { [System.Drawing.Color]::White }
    $b.Add_Click({
        $script:ActiveCategory = $this.Tag
        foreach ($btn in $catButtons) { $btn.BackColor = if ($btn.Tag -eq $script:ActiveCategory) { [System.Drawing.Color]::FromArgb(200, 225, 255) } else { [System.Drawing.Color]::White } }
        Refresh-SectionsGrid
    })
    $catBar.Controls.Add($b); $catButtons += $b; $xPos += 122
}

$chkOnlyDiff = New-Object System.Windows.Forms.CheckBox
$chkOnlyDiff.Text = "Solo con diferencias"; $chkOnlyDiff.Location = New-Object System.Drawing.Point(770, 12); $chkOnlyDiff.AutoSize = $true
$catBar.Controls.Add($chkOnlyDiff)

$secSplit = New-Object System.Windows.Forms.SplitContainer
$secSplit.Dock = "Fill"; $secSplit.SplitterDistance = 480
$tabSec.Controls.Add($secSplit); $tabSec.Controls.Add($catBar)

$dgvSections = New-Object System.Windows.Forms.DataGridView
$dgvSections.Dock = "Fill"; $dgvSections.AllowUserToAddRows = $false; $dgvSections.RowHeadersVisible = $false
$dgvSections.SelectionMode = "FullRowSelect"; $dgvSections.MultiSelect = $false; $dgvSections.AutoSizeColumnsMode = "Fill"
$secSplit.Panel1.Controls.Add($dgvSections)

$diffRight = New-Object System.Windows.Forms.Panel; $diffRight.Dock = "Fill"
$diffToolBar = New-Object System.Windows.Forms.Panel; $diffToolBar.Dock = "Top"; $diffToolBar.Height = 42

$lblSelectedSec = New-Object System.Windows.Forms.Label
$lblSelectedSec.Text = "Selecciona una seccion"; $lblSelectedSec.Location = New-Object System.Drawing.Point(8, 12); $lblSelectedSec.AutoSize = $true
$lblSelectedSec.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)

$btnBarFlow = New-Object System.Windows.Forms.FlowLayoutPanel
$btnBarFlow.Dock = "Right"
$btnBarFlow.AutoSize = $true
$btnBarFlow.FlowDirection = "LeftToRight"
$btnBarFlow.WrapContents = $false
$btnBarFlow.Padding = New-Object System.Windows.Forms.Padding(0, 5, 6, 0)

$btnUseOld = New-Object System.Windows.Forms.Button
$btnUseOld.Text = "<- Migrar Antiguo"; $btnUseOld.Size = New-Object System.Drawing.Size(130, 28); $btnUseOld.BackColor = [System.Drawing.Color]::FromArgb(255, 243, 205)

$btnUseNew = New-Object System.Windows.Forms.Button
$btnUseNew.Text = "Conservar Nuevo"; $btnUseNew.Size = New-Object System.Drawing.Size(130, 28); $btnUseNew.BackColor = [System.Drawing.Color]::FromArgb(212, 237, 218)

$btnExcludeSec = New-Object System.Windows.Forms.Button
$btnExcludeSec.Text = "No Migrar (Excluir)"; $btnExcludeSec.Size = New-Object System.Drawing.Size(135, 28); $btnExcludeSec.BackColor = [System.Drawing.Color]::FromArgb(248, 215, 218)

$btnBarFlow.Controls.AddRange(@($btnUseOld, $btnUseNew, $btnExcludeSec))
$diffToolBar.Controls.Add($lblSelectedSec)
$diffToolBar.Controls.Add($btnBarFlow)

$diffTextSplit = New-Object System.Windows.Forms.SplitContainer
$diffTextSplit.Dock = "Fill"; $diffTextSplit.SplitterDistance = 420

$grpOld = New-Object System.Windows.Forms.GroupBox
$grpOld.Text = "XML Antiguo (Referencia)"; $grpOld.Dock = "Fill"
$txtOldXml = New-Object System.Windows.Forms.TextBox
$txtOldXml.Dock = "Fill"; $txtOldXml.Multiline = $true; $txtOldXml.ScrollBars = "Both"; $txtOldXml.WordWrap = $false; $txtOldXml.ReadOnly = $true
$txtOldXml.Font = New-Object System.Drawing.Font("Consolas", 9)
$grpOld.Controls.Add($txtOldXml)
$diffTextSplit.Panel1.Controls.Add($grpOld)

$grpNew = New-Object System.Windows.Forms.GroupBox
$grpNew.Text = "XML Migrado Resultante (EDITABLE)"; $grpNew.Dock = "Fill"
$txtResultXml = New-Object System.Windows.Forms.TextBox
$txtResultXml.Dock = "Fill"; $txtResultXml.Multiline = $true; $txtResultXml.ScrollBars = "Both"; $txtResultXml.WordWrap = $false
$txtResultXml.Font = New-Object System.Drawing.Font("Consolas", 9)
$grpNew.Controls.Add($txtResultXml)
$diffTextSplit.Panel2.Controls.Add($grpNew)

$diffRight.Controls.Add($diffTextSplit)
$diffRight.Controls.Add($diffToolBar)


$secSplit.Panel2.Controls.Add($diffRight)
$tabs.TabPages.AddRange(@($tabNet, $tabSec))

function Validate-NetworkDuplicates {
    $hasErrors = $false
    $messages = New-Object System.Collections.Generic.List[string]

    $seenIfs = @{}
    foreach ($row in $dgvIfCompare.Rows) {
        $row.Cells[3].Style.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)
        $ifVal = "$($row.Cells[3].Value)".Trim()
        if (-not $ifVal -or $ifVal -eq "(NO MIGRAR)") { continue }
        if ($seenIfs.ContainsKey($ifVal)) {
            $row.Cells[3].Style.BackColor = [System.Drawing.Color]::LightCoral
            $seenIfs[$ifVal].Cells[3].Style.BackColor = [System.Drawing.Color]::LightCoral
            $hasErrors = $true
            if (-not $messages.Contains("Interfaz duplicada: '$ifVal'")) { $messages.Add("Interfaz duplicada: '$ifVal'") }
        } else { $seenIfs[$ifVal] = $row }
    }

    $seenVlans = @{}
    foreach ($row in $dgvVlanCompare.Rows) {
        $row.Cells[2].Style.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)
        $tag = "$($row.Cells[0].Value)".Trim()
        $parent = "$($row.Cells[2].Value)".Trim()
        if (-not $parent -or $parent -eq "(NO MIGRAR)") { $row.Cells[3].Value = "(NO MIGRAR)"; continue }
        $vlanFull = "$parent.$tag"
        $row.Cells[3].Value = $vlanFull

        if ($seenVlans.ContainsKey($vlanFull)) {
            $row.Cells[2].Style.BackColor = [System.Drawing.Color]::LightCoral
            $seenVlans[$vlanFull].Cells[2].Style.BackColor = [System.Drawing.Color]::LightCoral
            $hasErrors = $true
            if (-not $messages.Contains("VLAN duplicada: '$vlanFull'")) { $messages.Add("VLAN duplicada: '$vlanFull'") }
        } else { $seenVlans[$vlanFull] = $row }
    }

	Sync-GeneratedNetworkSections -SectionPlan $script:SectionPlan -IfTable $dgvIfCompare.DataSource -VlanTable $dgvVlanCompare.DataSource -OldXml $script:OldXml -NewXml $script:NewXml
	Refresh-SectionsGrid


    $integrity = Test-NetworkConfigurationIntegrity -IfTable $dgvIfCompare.DataSource -VlanTable $dgvVlanCompare.DataSource -SectionPlan $script:SectionPlan
    foreach ($err in $integrity.Errors) { $messages.Add($err); $hasErrors = $true }

    if ($hasErrors) {
        $lblNetValidation.ForeColor = [System.Drawing.Color]::DarkRed
        $lblNetValidation.Text = "ERRORES DE RED:`n- " + ($messages -join "`n- ")
    } elseif ($integrity.Warnings.Count -gt 0) {
        $lblNetValidation.ForeColor = [System.Drawing.Color]::DarkGoldenrod
        $lblNetValidation.Text = "AVISOS:`n- " + ($integrity.Warnings -join "`n- ")
    } else {
        $lblNetValidation.ForeColor = [System.Drawing.Color]::DarkGreen
        $lblNetValidation.Text = "OK: Red coherente (WAN/LAN, VLANs y dependencias validadas)."
    }
    return (-not $hasErrors)

}

function Refresh-NetworkGrids {
    $oldAll = New-Object System.Collections.Generic.List[string]
    $availList = New-Object System.Collections.Generic.List[string]
    $virtualPattern = "^(pppoe|tun_|ovpn|gif|gre|lagg|bridge)"

    if ($null -ne $script:OldXml) {
        foreach ($if in $script:OldXml.SelectNodes("/pfsense/interfaces/*")) {
            $raw = (Get-NodeText $if "if").Split(".")[0]
            if ($raw -and -not $oldAll.Contains($raw)) { $oldAll.Add($raw) }
            if ($raw -and ($raw -match $virtualPattern) -and -not $availList.Contains($raw)) { $availList.Add($raw) }
        }
        foreach ($v in $script:OldXml.SelectNodes("/pfsense/vlans/vlan")) {
            $raw = Get-NodeText $v "if"
            if ($raw -and -not $oldAll.Contains($raw)) { $oldAll.Add($raw) }
        }
    }
    if ($null -ne $script:NewXml) {
        foreach ($if in $script:NewXml.SelectNodes("/pfsense/interfaces/*")) {
            $raw = (Get-NodeText $if "if").Split(".")[0]
            if ($raw -and -not $availList.Contains($raw)) { $availList.Add($raw) }
        }
        foreach ($v in $script:NewXml.SelectNodes("/pfsense/vlans/vlan")) {
            $raw = Get-NodeText $v "if"
            if ($raw -and -not $availList.Contains($raw)) { $availList.Add($raw) }
        }
    }
    $script:AvailableTargets = @($availList | Sort-Object)

    # 1. Tabla superior A: 4 columnas proporcionadas
    $dgvNicMap.SuspendLayout()
    $dgvNicMap.DataSource = $null
    $dgvNicMap.Rows.Clear()
    $dgvNicMap.Columns.Clear()
    $dgvNicMap.AutoGenerateColumns = $true

    $col0 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col0.Name = "cOld"; $col0.HeaderText = "Interfaz / Tunel Antiguo"; $col0.ReadOnly = $true; $col0.FillWeight = 15

    $col1 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col1.Name = "cUse"; $col1.HeaderText = "Uso en Antiguo (WAN/LAN)"; $col1.ReadOnly = $true; $col1.FillWeight = 20

    $col2 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col2.Name = "cAvl"; $col2.HeaderText = "Disponibles en Migrado"; $col2.ReadOnly = $true; $col2.FillWeight = 20

    $col3 = New-Object System.Windows.Forms.DataGridViewComboBoxColumn
    $col3.Name = "cDst"; $col3.HeaderText = "Destino (Desplegable)"; $col3.DisplayStyle = "DropDownButton"; $col3.FlatStyle = "Flat"; $col3.FillWeight = 20
    [void]$col3.Items.Add("(NO MIGRAR)")
    foreach ($t in $script:AvailableTargets) { [void]$col3.Items.Add($t) }
    $col3.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)

    [void]$dgvNicMap.Columns.Add($col0)
    [void]$dgvNicMap.Columns.Add($col1)
    [void]$dgvNicMap.Columns.Add($col2)
    [void]$dgvNicMap.Columns.Add($col3)

    $availStr = if ($script:AvailableTargets.Count -gt 0) { $script:AvailableTargets -join ", " } else { "(Carga XML)" }
    foreach ($o in ($oldAll | Sort-Object)) {
        $infoRole = Get-InterfaceRoleAndSuggestion -OldXml $script:OldXml -NewXml $script:NewXml -OldPhysName $o -AvailableTargets $script:AvailableTargets
        $sug = if ($col3.Items.Contains($infoRole.Suggested)) { $infoRole.Suggested } else { "(NO MIGRAR)" }
        [void]$dgvNicMap.Rows.Add($o, $infoRole.Roles, $availStr, $sug)
    }
    $dgvNicMap.ResumeLayout()
    $dgvNicMap.Refresh()

    # 2. Interfaces Logicas
    $dtIf = New-Object System.Data.DataTable
    [void]$dtIf.Columns.Add("ID Logico"); [void]$dtIf.Columns.Add("Interfaz Antiguo"); [void]$dtIf.Columns.Add("Interfaz Nuevo")
    [void]$dtIf.Columns.Add("Interfaz Migrada"); [void]$dtIf.Columns.Add("Descr. Antiguo"); [void]$dtIf.Columns.Add("Descr. Nuevo"); [void]$dtIf.Columns.Add("Descripcion")

    $allIds = New-Object System.Collections.Generic.List[string]
    if ($null -ne $script:OldXml) { foreach ($n in $script:OldXml.SelectNodes("/pfsense/interfaces/*")) { if (-not $allIds.Contains($n.Name)) { $allIds.Add($n.Name) } } }
    if ($null -ne $script:NewXml) { foreach ($n in $script:NewXml.SelectNodes("/pfsense/interfaces/*")) { if (-not $allIds.Contains($n.Name)) { $allIds.Add($n.Name) } } }

    foreach ($id in $allIds) {
        $oNode = if ($null -ne $script:OldXml) { $script:OldXml.SelectSingleNode("/pfsense/interfaces/*[local-name()='$id']") } else { $null }
        $nNode = if ($null -ne $script:NewXml) { $script:NewXml.SelectSingleNode("/pfsense/interfaces/*[local-name()='$id']") } else { $null }
        $oIf = Get-NodeText $oNode "if"; $nIf = Get-NodeText $nNode "if"
        $target = if ($oIf) { $oIf } else { $nIf }
        $oDesc = Get-NodeText $oNode "descr"; $nDesc = Get-NodeText $nNode "descr"
        $tDesc = if ($oDesc) { $oDesc } else { $nDesc }
        [void]$dtIf.Rows.Add($id, $oIf, $nIf, $target, $oDesc, $nDesc, $tDesc)
    }
    $dgvIfCompare.DataSource = $dtIf
    $dgvIfCompare.Columns[0].ReadOnly = $true; $dgvIfCompare.Columns[1].ReadOnly = $true; $dgvIfCompare.Columns[2].ReadOnly = $true; $dgvIfCompare.Columns[4].ReadOnly = $true; $dgvIfCompare.Columns[5].ReadOnly = $true
    $dgvIfCompare.Columns[3].DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)
    $dgvIfCompare.Columns[6].DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)

    # 3. VLANs
    $dtVlan = New-Object System.Data.DataTable
    [void]$dtVlan.Columns.Add("VLAN Tag"); [void]$dtVlan.Columns.Add("Padre Antiguo"); [void]$dtVlan.Columns.Add("Padre Migrado")
    [void]$dtVlan.Columns.Add("Interfaz VLAN Resultante"); [void]$dtVlan.Columns.Add("Descripcion")

    $srcVlan = if ($null -ne $script:OldXml) { $script:OldXml } else { $script:NewXml }
    if ($null -ne $srcVlan) {
        foreach ($v in $srcVlan.SelectNodes("/pfsense/vlans/vlan")) {
            $tag = Get-NodeText $v "tag"; $par = Get-NodeText $v "if"; $desc = Get-NodeText $v "descr"
            [void]$dtVlan.Rows.Add($tag, $par, $par, "$par.$tag", $desc)
        }
    }
    $dgvVlanCompare.DataSource = $dtVlan
    $dgvVlanCompare.Columns[0].ReadOnly = $true; $dgvVlanCompare.Columns[1].ReadOnly = $true; $dgvVlanCompare.Columns[3].ReadOnly = $true
    $dgvVlanCompare.Columns[2].DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)
    $dgvVlanCompare.Columns[4].DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)
    [void](Validate-NetworkDuplicates)
}

	# Coloreado dinamico permanente (no se pierde al ordenar columnas ni al refrescar)
	$dgvSections.Add_CellFormatting({
		param($sender, $e)
		if ($e.RowIndex -lt 0 -or $sender.Columns.Count -lt 5) { return }
		$row = $sender.Rows[$e.RowIndex]
		$accion = "$($row.Cells[3].Value)"
		$diag = "$($row.Cells[4].Value)"
	
		if ($diag -like "RESIDUAL*") {
			$e.CellStyle.ForeColor = [System.Drawing.Color]::DimGray
		}
		if ($e.ColumnIndex -eq 3) {
			if ($accion -eq "No Migrar (Excluir)") {
				$e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(248, 215, 218)
				$e.CellStyle.ForeColor = [System.Drawing.Color]::DarkRed
			} elseif ($accion -eq "Migrar Antiguo") {
				$e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 243, 205)
				$e.CellStyle.ForeColor = [System.Drawing.Color]::Black
			} elseif ($accion -eq "Conservar Nuevo") {
				$e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(212, 237, 218)
				$e.CellStyle.ForeColor = [System.Drawing.Color]::DarkGreen
			}
		}
	})

function Rebuild-SectionPlan {
    $script:SectionPlan.Clear()
    $allKeys = New-Object System.Collections.Generic.List[string]
    foreach ($k in (Get-AllSectionKeys $script:NewXml)) { if (-not $allKeys.Contains($k)) { $allKeys.Add($k) } }
    foreach ($k in (Get-AllSectionKeys $script:OldXml)) { if (-not $allKeys.Contains($k)) { $allKeys.Add($k) } }

    $initMap = @{}
    if ($null -ne $script:OldXml) {
        foreach ($ifNode in $script:OldXml.SelectNodes("/pfsense/interfaces/*")) {
            $initMap[$ifNode.Name] = Get-NodeText $ifNode "if"
        }
    }

    foreach ($key in $allKeys) {
        $oldStr = Format-XmlNodes (Get-SectionNodes $script:OldXml $key)
        $newStr = Format-XmlNodes (Get-SectionNodes $script:NewXml $key)
        $cat = Get-SectionCategory $key

        $eval = Get-UnifiedSectionEvaluation -SectionKey $key -OldXml $script:OldXml -NewXml $script:NewXml -ActiveInterfacesMap $initMap
        $dec = $eval.Advice
        $xmlOut = switch ($dec) { "OLD" { $oldStr }; "NEW" { $newStr }; default { "" } }

        $script:SectionPlan[$key] = @{
            Category    = $cat
            Status      = $eval.Status
            Decision    = $dec
            CustomXml   = $xmlOut
            IsOrphan    = $eval.IsOrphan
            IsMandatory = ($key -in @("system", "users"))
            Note        = $eval.Reason
        }
    }
    Refresh-SectionsGrid
}

function Refresh-SectionsGrid {
    # Guardar estado actual de seleccion y ordenacion
    $selectedKey = if ($dgvSections.SelectedRows.Count -gt 0) { "$($dgvSections.SelectedRows[0].Cells[0].Value)" } else { $null }
    $sortColName = if ($null -ne $dgvSections.SortedColumn) { $dgvSections.SortedColumn.Name } else { $null }
    $sortDir = if ($dgvSections.SortOrder -eq "Descending") { [System.ComponentModel.ListSortDirection]::Descending } else { [System.ComponentModel.ListSortDirection]::Ascending }

    $dt = New-Object System.Data.DataTable
    [void]$dt.Columns.Add("Seccion")
    [void]$dt.Columns.Add("Componente")
    [void]$dt.Columns.Add("Estado")
    [void]$dt.Columns.Add("Accion")
    [void]$dt.Columns.Add("Diagnostico")

    foreach ($key in $script:SectionPlan.Keys) {
        $info = $script:SectionPlan[$key]
        if ($script:ActiveCategory -ne "Todas" -and $info.Category -ne $script:ActiveCategory) { continue }
        if ($chkOnlyDiff.Checked -and $info.Status -eq "Igual") { continue }

        $act = switch ($info.Decision) {
            "OLD"     { "Migrar Antiguo" }
            "NEW"     { "Conservar Nuevo" }
            "EXCLUDE" { "No Migrar (Excluir)" }
        }
        $diag = if ($info.IsOrphan) { "RESIDUAL / HUERFANO (Paquete desinstalado)" } else { $info.Note }
        [void]$dt.Rows.Add($key, $info.Category, $info.Status, $act, $diag)
    }

    $dgvSections.DataSource = $dt
    if ($dgvSections.Columns.Count -ge 5) {
        $dgvSections.Columns[0].FillWeight = 24
        $dgvSections.Columns[1].FillWeight = 13
        $dgvSections.Columns[2].FillWeight = 14
        $dgvSections.Columns[3].FillWeight = 18
        $dgvSections.Columns[4].FillWeight = 31
    }

	$scrollIdx = $dgvSections.FirstDisplayedScrollingRowIndex

    # Restaurar ordenacion previa
    if ($sortColName -and $dgvSections.Columns.Contains($sortColName)) {
        $dgvSections.Sort($dgvSections.Columns[$sortColName], $sortDir)
    }

    # Restaurar fila seleccionada
    if ($selectedKey) {
        foreach ($r in $dgvSections.Rows) {
            if ("$($r.Cells[0].Value)" -eq $selectedKey) {
                $r.Selected = $true
                break
            }
        }
    }
	
	if ($scrollIdx -ge 0 -and $scrollIdx -lt $dgvSections.Rows.Count) {
		$dgvSections.FirstDisplayedScrollingRowIndex = $scrollIdx
	}
	
}

$btnLoadOld.Add_Click({
    $ofd = New-Object System.Windows.Forms.OpenFileDialog; $ofd.Filter = "XML (*.xml)|*.xml"
    if ($ofd.ShowDialog() -eq "OK") {
        [xml]$script:OldXml = Get-Content -Path $ofd.FileName -Raw -Encoding UTF8
        $lblOldFile.Text = [System.IO.Path]::GetFileName($ofd.FileName); $lblOldFile.ForeColor = [System.Drawing.Color]::DarkGreen
        Rebuild-SectionPlan; Refresh-NetworkGrids
    }
})

$btnLoadNew.Add_Click({
    $ofd = New-Object System.Windows.Forms.OpenFileDialog; $ofd.Filter = "XML (*.xml)|*.xml"
    if ($ofd.ShowDialog() -eq "OK") {
        [xml]$script:NewXml = Get-Content -Path $ofd.FileName -Raw -Encoding UTF8
        $lblNewFile.Text = [System.IO.Path]::GetFileName($ofd.FileName); $lblNewFile.ForeColor = [System.Drawing.Color]::DarkGreen
        Rebuild-SectionPlan; Refresh-NetworkGrids
    }
})

$btnWizard.Add_Click({
    $dgvNicMap.EndEdit()
    $nicDt = New-Object System.Data.DataTable
    [void]$nicDt.Columns.Add("Interfaz / Tunel Antiguo")
    [void]$nicDt.Columns.Add("Uso en Antiguo")
    [void]$nicDt.Columns.Add("Interfaz / Tunel Destino")

    foreach ($r in $dgvNicMap.Rows) {
        [void]$nicDt.Rows.Add("$($r.Cells[0].Value)", "$($r.Cells[1].Value)", "$($r.Cells[3].Value)")
    }

    $done = Start-MigrationWizard -OldXml $script:OldXml -NewXml $script:NewXml -SectionPlan $script:SectionPlan `
        -NicTable $nicDt -IfTable $dgvIfCompare.DataSource -VlanTable $dgvVlanCompare.DataSource `
        -AvailableTargets $script:AvailableTargets

    if ($done) {
        for ($i = 0; $i -lt $nicDt.Rows.Count; $i++) {
            if ($i -lt $dgvNicMap.Rows.Count) {
                $dgvNicMap.Rows[$i].Cells[3].Value = "$($nicDt.Rows[$i]['Interfaz / Tunel Destino'])"
            }
        }
        $dgvNicMap.Refresh()
        $dgvIfCompare.Refresh()
        $dgvVlanCompare.Refresh()
        [void](Validate-NetworkDuplicates)
        Refresh-SectionsGrid
        [System.Windows.Forms.MessageBox]::Show("Asistente completado. Todos tus cambios ya estan aplicados en las pestanas de revision.", "Listo para revisar", "OK", "Information")
    }
})

$btnApplyNicMap.Add_Click({
    $dgvNicMap.EndEdit()
    $map = @{}
    foreach ($row in $dgvNicMap.Rows) {
        $o = "$($row.Cells[0].Value)".Trim()
        $n = "$($row.Cells[3].Value)".Trim()
        if ($o -and $n) { $map[$o] = $n }
    }
    foreach ($row in $dgvIfCompare.DataSource.Rows) {
        $orig = "$($row['Interfaz Antiguo'])".Trim()
        if (-not $orig) { $orig = "$($row['Interfaz Migrada'])".Trim() }
        if ($orig -match "^([^\.]+)(\.\d+)?$" -and $map.ContainsKey($Matches[1])) {
            $row['Interfaz Migrada'] = if ($map[$Matches[1]] -eq "(NO MIGRAR)") { "(NO MIGRAR)" } else { "$($map[$Matches[1]])$($Matches[2])" }
        }
    }
    foreach ($row in $dgvVlanCompare.DataSource.Rows) {
        $par = "$($row['Padre Antiguo'])".Trim()
        if ($map.ContainsKey($par)) { $row['Padre Migrado'] = $map[$par] }
    }
    if ($script:SectionPlan.ContainsKey("ppps") -and $script:SectionPlan["ppps"].CustomXml) {
        $pppXmlText = $script:SectionPlan["ppps"].CustomXml
        foreach ($oldKey in $map.Keys) {
            if ($map[$oldKey] -ne "(NO MIGRAR)") {
                $pppXmlText = $pppXmlText -replace "(<ports>)$([regex]::Escape($oldKey))(\.\d+)?(</ports>)", "`$1$($map[$oldKey])`$2`$3"
            }
        }
        $script:SectionPlan["ppps"].CustomXml = $pppXmlText
    }
    $seen = @{}
    foreach ($row in $dgvIfCompare.DataSource.Rows) {
        $id = "$($row['ID Logico'])".Trim()
        $phys = "$($row['Interfaz Migrada'])".Trim()
        $desc = "$($row['Descripcion'])".Trim()
        if (-not $phys -or $phys -eq "(NO MIGRAR)") { continue }
        if ($seen.ContainsKey($phys)) {
            $first = $seen[$phys]
            $ans = [System.Windows.Forms.MessageBox]::Show("Tanto '$($first.Id)' ($($first.Desc)) como '$id' ($desc) apuntan a '$phys'.`n`n¿Deseas FUSIONAR '$id' dentro de '$($first.Id)' (reasignando reglas de firewall y NAT)?", "Fusionar Interfaces", "YesNo", "Question")
            if ($ans -eq "Yes") {
                $row['Interfaz Migrada'] = "(NO MIGRAR)"
                Merge-LogicalInterfaceReferences -SectionPlan $script:SectionPlan -SourceLogicalId $id -TargetLogicalId $first.Id
            }
        } else {
            $seen[$phys] = @{ Id = $id; Desc = $desc }
        }
    }
    $dgvIfCompare.Refresh()
    $dgvVlanCompare.Refresh()
    [void](Validate-NetworkDuplicates)
})

$dgvIfCompare.Add_CellEndEdit({ [void](Validate-NetworkDuplicates) })
$dgvVlanCompare.Add_CellEndEdit({ [void](Validate-NetworkDuplicates) })
$chkOnlyDiff.Add_CheckedChanged({ Refresh-SectionsGrid })

$script:IsPreviewTruncated = $false

$dgvSections.Add_SelectionChanged({
    if ($dgvSections.SelectedRows.Count -gt 0) {
        $k = $dgvSections.SelectedRows[0].Cells[0].Value.ToString()
        $lblSelectedSec.Text = "Seccion: $k [$($script:SectionPlan[$k].Status)]"

        $oldStr = Format-XmlNodes (Get-SectionNodes $script:OldXml $k)
        if ($oldStr.Length -gt 60000) {
            $txtOldXml.Text = $oldStr.Substring(0, 60000) + "`r`n`r`n<!-- ... VISTA PREVIA TRUNCADA ($($oldStr.Length) caracteres) ... -->"
        } else {
            $txtOldXml.Text = if ($oldStr) { $oldStr } else { "<!-- No existe en XML Antiguo -->" }
        }

        $resStr = $script:SectionPlan[$k].CustomXml
        if ($resStr.Length -gt 60000) {
            $script:IsPreviewTruncated = $true
            $txtResultXml.ReadOnly = $true
            $txtResultXml.Text = $resStr.Substring(0, 60000) + "`r`n`r`n<!-- ... VISTA PREVIA TRUNCADA PARA EVITAR BLOQUEO (SE EXPORTARA COMPLETO) ... -->"
        } else {
            $script:IsPreviewTruncated = $false
            $txtResultXml.ReadOnly = $false
            $txtResultXml.Text = $resStr
        }
    }
})

$txtResultXml.Add_Leave({
    if (-not $script:IsPreviewTruncated -and $dgvSections.SelectedRows.Count -gt 0) {
        $k = $dgvSections.SelectedRows[0].Cells[0].Value.ToString()
        $edited = $txtResultXml.Text
        if (-not [string]::IsNullOrWhiteSpace($edited)) {
            try {
                [xml]$test = "<root>$edited</root>"
            } catch {
                [System.Windows.Forms.MessageBox]::Show("Aviso: El XML editado manualmente en '$k' tiene un error de sintaxis:`n$($_.Exception.Message)", "Error de Sintaxis XML", "OK", "Warning")
            }
        }
        $script:SectionPlan[$k].CustomXml = $edited
    }
})

$btnUseOld.Add_Click({
    if ($dgvSections.SelectedRows.Count -eq 0) { return }
    $k = $dgvSections.SelectedRows[0].Cells[0].Value.ToString()
    if (-not (Test-SectionExistsInXml $script:OldXml $k)) {
        [System.Windows.Forms.MessageBox]::Show("La seccion '$k' no existe en el XML Antiguo.", "No disponible en Antiguo", "OK", "Information")
        return
    }
    $s = Format-XmlNodes (Get-SectionNodes $script:OldXml $k)
    $script:SectionPlan[$k].Decision = "OLD"
    $script:SectionPlan[$k].CustomXml = $s
    $script:SectionPlan[$k].IsOrphan = $false
    $script:SectionPlan[$k].Note = "Migrado manualmente desde XML Antiguo."
    $txtResultXml.Text = $s
    Refresh-SectionsGrid
})

$btnUseNew.Add_Click({
    if ($dgvSections.SelectedRows.Count -eq 0) { return }
    $k = $dgvSections.SelectedRows[0].Cells[0].Value.ToString()
    if (-not (Test-SectionExistsInXml $script:NewXml $k)) {
        [System.Windows.Forms.MessageBox]::Show("La seccion '$k' no existe en el XML Nuevo (usa 'No Migrar (Excluir)' si no la deseas).", "No disponible en Nuevo", "OK", "Information")
        return
    }
    $s = Format-XmlNodes (Get-SectionNodes $script:NewXml $k)
    $script:SectionPlan[$k].Decision = "NEW"
    $script:SectionPlan[$k].CustomXml = $s
    $txtResultXml.Text = $s
    Refresh-SectionsGrid
})



$btnExcludeSec.Add_Click({
    if ($dgvSections.SelectedRows.Count -eq 0) { return }
    $k = $dgvSections.SelectedRows[0].Cells[0].Value.ToString()
    if ($script:SectionPlan[$k].IsMandatory -or $script:SectionPlan[$k].Note -like "*OBLIGATORIO*") {
        [System.Windows.Forms.MessageBox]::Show("La seccion '$k' es OBLIGATORIA segun tu configuracion de red en Revision 1 y no puede excluirse.", "Seccion Obligatoria", "OK", "Warning")
        return
    }
    $script:SectionPlan[$k].Decision = "EXCLUDE"; $script:SectionPlan[$k].CustomXml = ""; $txtResultXml.Text = ""
    Refresh-SectionsGrid
})


$btnExport.Add_Click({
    if (-not $script:IsPreviewTruncated -and $dgvSections.SelectedRows.Count -gt 0) {
        $currK = $dgvSections.SelectedRows[0].Cells[0].Value.ToString()
        $script:SectionPlan[$currK].CustomXml = $txtResultXml.Text
    }
    if (-not (Validate-NetworkDuplicates)) {
        $res = [System.Windows.Forms.MessageBox]::Show("Hay errores de configuracion de red (marcados en rojo). ¿Exportar de todos modos?", "Aviso de Validacion", "YesNo", "Warning")
        if ($res -ne "Yes") { return }
    }
    $sfd = New-Object System.Windows.Forms.SaveFileDialog; $sfd.Filter = "XML (*.xml)|*.xml"; $sfd.FileName = "config-pfsense-migrado.xml"
    if ($sfd.ShowDialog() -eq "OK") {
        try {
            Export-MigratedXml -FilePath $sfd.FileName -SectionPlan $script:SectionPlan -IfTable $dgvIfCompare.DataSource -VlanTable $dgvVlanCompare.DataSource -OldXml $script:OldXml
            [System.Windows.Forms.MessageBox]::Show("Archivo migrado guardado en:`n$($sfd.FileName)", "Exito", "OK", "Information")
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Error exportando:`n$($_.Exception.Message)", "Error", "OK", "Error")
        }
    }
})


[void]$form.ShowDialog()
