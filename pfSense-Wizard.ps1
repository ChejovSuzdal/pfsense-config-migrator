# ==============================================================================
# pfSense-Wizard.ps1 - Asistente Guiado de Migracion (Modulo de Apoyo)
# Proyecto:    pfSense Hardware Migration Studio (pfsense-config-migrator)
# Descripcion: Implementa el asistente paso a paso (5 etapas) para mapear
#              tarjetas fisicas y tuneles, detectar colisiones al consolidar
#              troncales, fusionar interfaces logicas y filtrar secciones XML.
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


function Start-MigrationWizard {
    param(
        [xml]$OldXml,
        [xml]$NewXml,
        [hashtable]$SectionPlan,
        [System.Data.DataTable]$NicTable,
        [System.Data.DataTable]$IfTable,
        [System.Data.DataTable]$VlanTable,
        [string[]]$AvailableTargets
    )

    if ($null -eq $OldXml -or $null -eq $NewXml) {
        [System.Windows.Forms.MessageBox]::Show("Carga primero el XML Antiguo y el XML Nuevo.", "Faltan archivos", "OK", "Warning")
        return $false
    }

    $wiz = New-Object System.Windows.Forms.Form
    $wiz.Text = "Asistente Guiado de Migracion pfSense (Opcional)"
    $wiz.Size = New-Object System.Drawing.Size(1080, 710)
    $wiz.StartPosition = "CenterParent"
    $wiz.FormBorderStyle = "FixedDialog"
    $wiz.MaximizeBox = $false
    $wiz.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)

    $hdr = New-Object System.Windows.Forms.Panel
    $hdr.Dock = "Top"; $hdr.Height = 72; $hdr.BackColor = [System.Drawing.Color]::FromArgb(30, 65, 110)

    $lblStepTitle = New-Object System.Windows.Forms.Label
    $lblStepTitle.Location = New-Object System.Drawing.Point(20, 10); $lblStepTitle.AutoSize = $true
    $lblStepTitle.ForeColor = [System.Drawing.Color]::White
    $lblStepTitle.Font = New-Object System.Drawing.Font("Segoe UI", 13, [System.Drawing.FontStyle]::Bold)

    $lblStepDesc = New-Object System.Windows.Forms.Label
    $lblStepDesc.Location = New-Object System.Drawing.Point(22, 40); $lblStepDesc.AutoSize = $true
    $lblStepDesc.ForeColor = [System.Drawing.Color]::FromArgb(210, 228, 250)

    $hdr.Controls.AddRange(@($lblStepTitle, $lblStepDesc))
    $wiz.Controls.Add($hdr)

    $ftr = New-Object System.Windows.Forms.Panel
    $ftr.Dock = "Bottom"; $ftr.Height = 52; $ftr.BackColor = [System.Drawing.Color]::FromArgb(240, 240, 240)

    $btnPrev = New-Object System.Windows.Forms.Button
    $btnPrev.Text = "< Anterior"; $btnPrev.Location = New-Object System.Drawing.Point(720, 10); $btnPrev.Size = New-Object System.Drawing.Size(140, 32)

    $btnNext = New-Object System.Windows.Forms.Button
    $btnNext.Text = "Siguiente >"; $btnNext.Location = New-Object System.Drawing.Point(875, 10); $btnNext.Size = New-Object System.Drawing.Size(175, 32)
    $btnNext.BackColor = [System.Drawing.Color]::FromArgb(40, 120, 75); $btnNext.ForeColor = [System.Drawing.Color]::White
    $btnNext.Font = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold)

    $ftr.Controls.AddRange(@($btnPrev, $btnNext))
    $wiz.Controls.Add($ftr)

    $body = New-Object System.Windows.Forms.Panel
    $body.Dock = "Fill"; $body.Padding = New-Object System.Windows.Forms.Padding(15)
    $wiz.Controls.Add($body)
    $body.BringToFront()

    $script:WizStep = 1
    $script:WizFinished = $false
	
	$script:PendingMerges = @()

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Dock = "Fill"; $grid.AllowUserToAddRows = $false; $grid.RowHeadersVisible = $false
    $grid.AutoSizeColumnsMode = "Fill"; $grid.RowTemplate.Height = 29; $grid.EditMode = "EditOnEnter"
    $grid.Add_DataError({ param($s, $e) $e.ThrowException = $false })
    $body.Controls.Add($grid)

    $renderStep = {
        $grid.DataSource = $null
        $grid.Columns.Clear()
        $grid.Rows.Clear()
        $btnPrev.Enabled = ($script:WizStep -gt 1)
        $btnNext.Text = if ($script:WizStep -eq 5) { "Finalizar y Volver a Revision" } else { "Siguiente >" }

        if ($script:WizStep -eq 1) {
            $lblStepTitle.Text = "Paso 1 de 5: Mapeo de Tarjetas Fisicas y Tuneles (Soporta fusionar troncales)"
            $lblStepDesc.Text = "Usa los desplegables para asignar cada tarjeta o tunel antiguo a su destino en el firewall nuevo."

            $c0 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c0.HeaderText = "Interfaz / Tunel Antiguo"; $c0.ReadOnly = $true; $c0.FillWeight = 20
            $c1 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c1.HeaderText = "Uso detectado en Antiguo"; $c1.ReadOnly = $true; $c1.FillWeight = 45
            $c2 = New-Object System.Windows.Forms.DataGridViewComboBoxColumn; $c2.HeaderText = "Destino en Nuevo (Desplegable)"; $c2.FillWeight = 35
            $c2.DisplayStyle = "DropDownButton"; $c2.FlatStyle = "Flat"
            [void]$c2.Items.Add("(NO MIGRAR)")
            foreach ($t in $AvailableTargets) { [void]$c2.Items.Add($t) }
            $c2.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)

            [void]$grid.Columns.Add($c0); [void]$grid.Columns.Add($c1); [void]$grid.Columns.Add($c2)

            foreach ($r in $NicTable.Rows) {
                $val = "$($r['Interfaz / Tunel Destino'])"
                if (-not $c2.Items.Contains($val)) { $val = "(NO MIGRAR)" }
                [void]$grid.Rows.Add($r['Interfaz / Tunel Antiguo'], $r['Uso en Antiguo'], $val)
            }
        }
        elseif ($script:WizStep -eq 2) {
            $lblStepTitle.Text = "Paso 2 de 5: Revision de Interfaces Logicas y VLANs Resultantes"
            $lblStepDesc.Text = "Elige que interfaces conservar o descartar. Si dos interfaces chocan, se ofrecera fusionarlas."

            $c0 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c0.HeaderText = "ID Logico"; $c0.ReadOnly = $true; $c0.FillWeight = 16
            $c1 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c1.HeaderText = "Descripcion"; $c1.ReadOnly = $true; $c1.FillWeight = 34
            $c2 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c2.HeaderText = "Interfaz Resultante"; $c2.ReadOnly = $true; $c2.FillWeight = 25
            $c3 = New-Object System.Windows.Forms.DataGridViewComboBoxColumn; $c3.HeaderText = "Decision"; $c3.FillWeight = 25
            $c3.DisplayStyle = "DropDownButton"; $c3.FlatStyle = "Flat"
            [void]$c3.Items.Add("Conservar / Migrar")
            [void]$c3.Items.Add("(NO MIGRAR)")
            $c3.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)

            [void]$grid.Columns.Add($c0); [void]$grid.Columns.Add($c1); [void]$grid.Columns.Add($c2); [void]$grid.Columns.Add($c3)

            foreach ($r in $IfTable.Rows) {
                $curr = "$($r['Interfaz Migrada'])"
                $dec = if ($curr -eq "(NO MIGRAR)" -or [string]::IsNullOrWhiteSpace($curr)) { "(NO MIGRAR)" } else { "Conservar / Migrar" }
                [void]$grid.Rows.Add($r['ID Logico'], $r['Descripcion'], $curr, $dec)
            }
        }
        elseif ($script:WizStep -in @(3, 4, 5)) {
            $catFilter = switch ($script:WizStep) { 3 { "Sistema" }; 4 { "Red y Firewall" }; 5 { "Paquetes" } }
            $lblStepTitle.Text = "Paso $($script:WizStep) de 5: Secciones de $catFilter"
            $lblStepDesc.Text = "Recomendacion automatica basada en las interfaces activas del Paso 2."

            $activeMap = @{}
            foreach ($r in $IfTable.Rows) {
                $val = "$($r['Interfaz Migrada'])"
                if ($val -and $val -ne "(NO MIGRAR)") { $activeMap["$($r['ID Logico'])"] = $val }
            }

            $c0 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c0.HeaderText = "Seccion XML"; $c0.ReadOnly = $true; $c0.FillWeight = 30
            $c1 = New-Object System.Windows.Forms.DataGridViewComboBoxColumn; $c1.HeaderText = "Accion"; $c1.FillWeight = 25
            $c1.DisplayStyle = "DropDownButton"; $c1.FlatStyle = "Flat"
            [void]$c1.Items.Add("Migrar Antiguo")
            [void]$c1.Items.Add("Conservar Nuevo")
            [void]$c1.Items.Add("No Migrar (Excluir)")
            $c1.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 253, 225)
            $c2 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c2.HeaderText = "Motivo de la Recomendacion"; $c2.ReadOnly = $true; $c2.FillWeight = 45

            [void]$grid.Columns.Add($c0); [void]$grid.Columns.Add($c1); [void]$grid.Columns.Add($c2)

            foreach ($k in $SectionPlan.Keys) {
                $cat = $SectionPlan[$k].Category
                if ($script:WizStep -eq 4 -and $cat -notin @("Red y Firewall", "Servicios")) { continue }
                if ($script:WizStep -ne 4 -and $cat -ne $catFilter) { continue }
				if ($k -in @("interfaces", "vlans", "ppps")) {
					$labelChoice = switch ($SectionPlan[$k].Decision) {
						"OLD"     { "Migrar Antiguo" }
						"NEW"     { "Conservar Nuevo" }
						"EXCLUDE" { "No Migrar (Excluir)" }
					}
					[void]$grid.Rows.Add($k, $labelChoice, $SectionPlan[$k].Note)
					continue
				}


                $eval = Get-UnifiedSectionEvaluation -SectionKey $k -OldXml $OldXml -NewXml $NewXml -ActiveInterfacesMap $activeMap
                $labelChoice = switch ($eval.Advice) {
                    "OLD"     { "Migrar Antiguo" }
                    "NEW"     { "Conservar Nuevo" }
                    "EXCLUDE" { "No Migrar (Excluir)" }
                }
                [void]$grid.Rows.Add($k, $labelChoice, $eval.Reason)

            }

        }
    }


    # Validar duplicados y ofrecer fusion automatica de reglas/interfaces
    $checkAndOfferMerge = {
        $seen = @{}
        for ($i = 0; $i -lt $IfTable.Rows.Count; $i++) {
            $id = "$($IfTable.Rows[$i]['ID Logico'])".Trim()
            $phys = "$($IfTable.Rows[$i]['Interfaz Migrada'])".Trim()
            $desc = "$($IfTable.Rows[$i]['Descripcion'])".Trim()
            if (-not $phys -or $phys -eq "(NO MIGRAR)") { continue }

            if ($seen.ContainsKey($phys)) {
                $first = $seen[$phys]
                $msg = "Conflicto detectado al fusionar tarjetas:`n`n" +
                       "Tanto '$($first.Id)' ($($first.Desc)) como '$id' ($desc) apuntan ahora a la misma interfaz '$phys'.`n`n" +
                       "¿Deseas FUSIONAR '$id' dentro de '$($first.Id)'?`n" +
                       "(Se conservara '$($first.Id)' en '$phys' y todas las reglas de firewall, NAT y servicios de '$id' se reasignaran automaticamente a '$($first.Id)')."
                $ans = [System.Windows.Forms.MessageBox]::Show($msg, "Fusionar Interfaces Duplicadas", "YesNoCancel", "Question")
                if ($ans -eq "Yes") {
					$script:PendingMerges += @{ Src = $id; Dst = $first.Id }
                    $IfTable.Rows[$i]['Interfaz Migrada'] = "(NO MIGRAR)"
                    Merge-LogicalInterfaceReferences -SectionPlan $SectionPlan -SourceLogicalId $id -TargetLogicalId $first.Id
                } elseif ($ans -eq "Cancel") {
                    return $false
                }
            } else {
                $seen[$phys] = @{ Id = $id; Desc = $desc; RowIdx = $i }
            }
        }
        return $true
    }

    $saveCurrentStep = {
        $grid.EndEdit()
        if ($script:WizStep -eq 1) {
            $map = @{}
            for ($i = 0; $i -lt $grid.Rows.Count; $i++) {
                $oldN = "$($grid.Rows[$i].Cells[0].Value)"
                $newN = "$($grid.Rows[$i].Cells[2].Value)"
                $NicTable.Rows[$i]['Interfaz / Tunel Destino'] = $newN
                if ($oldN -and $newN) { $map[$oldN] = $newN }
            }
            foreach ($r in $IfTable.Rows) {
                $orig = "$($r['Interfaz Antiguo'])".Trim()
                if (-not $orig) { $orig = "$($r['Interfaz Migrada'])".Trim() }
                if ($orig -match "^([^\.]+)(\.\d+)?$" -and $map.ContainsKey($Matches[1])) {
                    $r['Interfaz Migrada'] = if ($map[$Matches[1]] -eq "(NO MIGRAR)") { "(NO MIGRAR)" } else { "$($map[$Matches[1]])$($Matches[2])" }
                }
            }
            foreach ($r in $VlanTable.Rows) {
                $par = "$($r['Padre Antiguo'])".Trim()
                if ($map.ContainsKey($par)) { $r['Padre Migrado'] = $map[$par] }
            }
            return (& $checkAndOfferMerge)
        }
        elseif ($script:WizStep -eq 2) {
            for ($i = 0; $i -lt $grid.Rows.Count; $i++) {
                $dec = "$($grid.Rows[$i].Cells[3].Value)"
                if ($dec -eq "(NO MIGRAR)") { $IfTable.Rows[$i]['Interfaz Migrada'] = "(NO MIGRAR)" }
            }
            $okMerge = (& $checkAndOfferMerge)
            if ($okMerge) {
                Sync-GeneratedNetworkSections -SectionPlan $SectionPlan -IfTable $IfTable -VlanTable $VlanTable -OldXml $OldXml -NewXml $NewXml
            }
            return $okMerge
        }
        elseif ($script:WizStep -in @(3, 4, 5)) {
			foreach ($row in $grid.Rows) {
				$k = "$($row.Cells[0].Value)"
				if ($k -in @("interfaces", "vlans", "ppps")) { continue }
				$choice = "$($row.Cells[1].Value)"
                if ($choice -eq "Migrar Antiguo") {
                    $SectionPlan[$k].Decision = "OLD"; $SectionPlan[$k].CustomXml = Format-XmlNodes (Get-SectionNodes $OldXml $k); $SectionPlan[$k].IsOrphan = $false
                } elseif ($choice -eq "Conservar Nuevo") {
                    $SectionPlan[$k].Decision = "NEW"; $SectionPlan[$k].CustomXml = Format-XmlNodes (Get-SectionNodes $NewXml $k)
                } else {
                    $SectionPlan[$k].Decision = "EXCLUDE"; $SectionPlan[$k].CustomXml = ""
                }
            }
			foreach ($m in $script:PendingMerges) {
				Merge-LogicalInterfaceReferences -SectionPlan $SectionPlan -SourceLogicalId $m.Src -TargetLogicalId $m.Dst
			}
            return $true
        }
        return $true
    }

    $btnNext.Add_Click({
        $ok = & $saveCurrentStep
        if (-not $ok) { return }
        if ($script:WizStep -lt 5) { $script:WizStep++; & $renderStep }
        else { $script:WizFinished = $true; $wiz.Close() }
    })
    $btnPrev.Add_Click({ if ($script:WizStep -gt 1) { $script:WizStep--; & $renderStep } })

    & $renderStep
    [void]$wiz.ShowDialog()
    return $script:WizFinished
}
