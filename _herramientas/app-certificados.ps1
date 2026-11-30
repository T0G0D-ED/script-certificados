Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

try {
    Add-Type -Name Win32 -Namespace Console -MemberDefinition '
        [DllImport("Kernel32.dll")] public static extern IntPtr GetConsoleWindow();
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, Int32 nCmdShow);
    ' -ErrorAction SilentlyContinue
} catch {}

$ErrorActionPreference = 'Stop'
$tools = $PSScriptRoot
$proj = Split-Path $tools -Parent
$configFile = Join-Path $tools 'ruta-certificados.txt'
$actualizadorScript = Join-Path $tools 'actualizador.ps1'

$meses = @('ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE')
$script:raiz = ''
$script:suppressEvents = $true
$script:pendingUpdate = $null

function Select-CertificatesFolder([string]$initialDir = '') {
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = 'Seleccione la carpeta principal donde estan las empresas y sus certificados (por ejemplo: CERTIFICADOS DICIEMBRE 2026)'
    $fbd.ShowNewFolderButton = $false
    if ($initialDir -and (Test-Path -LiteralPath $initialDir)) {
        $fbd.SelectedPath = $initialDir
    }
    if ($fbd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        $sel = $fbd.SelectedPath.TrimEnd('\')
        [IO.File]::WriteAllText($configFile, $sel, (New-Object Text.UTF8Encoding($false)))
        return $sel
    }
    return ''
}

if (Test-Path -LiteralPath $configFile) {
    $saved = (Get-Content -LiteralPath $configFile -TotalCount 1 -ErrorAction SilentlyContinue)
    if ($saved) { $saved = $saved.Trim() }
    if ($saved -and (Test-Path -LiteralPath $saved)) {
        $script:raiz = $saved.TrimEnd('\')
    }
}
if (-not $script:raiz) {
    $cand = Get-ChildItem -LiteralPath $proj -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^CERTIFICADOS' } | Select-Object -First 1
    if ($cand) {
        $script:raiz = $cand.FullName.TrimEnd('\')
    }
}

function Format-Folio([int]$n) {
    $s = $n.ToString()
    if ($s.Length -le 3) { return $s }
    return $s.Insert($s.Length - 3, '.')
}

function Format-Duration([TimeSpan]$ts) {
    $totalSec = [int][Math]::Round($ts.TotalSeconds)
    if ($totalSec -lt 60) {
        return "$totalSec seg"
    }
    $mins = [int][Math]::Floor($totalSec / 60)
    $secs = $totalSec % 60
    return "$mins min $secs seg"
}

function Get-NextMonth([string]$mes, [int]$anio) {
    $idx = [array]::IndexOf($meses, $mes.ToUpperInvariant())
    if ($idx -lt 0) { $idx = 0 }
    if ($idx -eq 11) {
        return @{ Mes = 'ENERO'; Anio = ($anio + 1) }
    } else {
        return @{ Mes = $meses[$idx + 1]; Anio = $anio }
    }
}

function Get-MonthFromName([string]$name) {
    $u = $name.ToUpperInvariant()
    foreach ($m in @('DICIEMBRE','NOVIEMBRE','SEPTIEMBRE','OCTUBRE','FEBRERO','ENERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO')) {
        if ($u -match $m) { return $m }
    }
    return 'UNKNOWN'
}

function Get-NewFileName([string]$fileName, [string]$origMes, [string]$destMes, [int]$origAnio, [int]$destAnio) {
    $n = [regex]::Replace($fileName, $origMes, $destMes, 'IgnoreCase')
    if ($origAnio -ne $destAnio) {
        if ($n -match "$origAnio") {
            $n = $n.Replace("$origAnio", "$destAnio")
        } elseif ($n -match "$($origAnio - 1)") {
            $n = $n.Replace("$($origAnio - 1)", "$destAnio")
        }
    }
    return $n
}

function Get-MonthFilesOnDisk([string]$mes, [int]$anio) {
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) { return @() }
    $mUp = $mes.ToUpperInvariant()
    return @(Get-ChildItem -LiteralPath $script:raiz -Recurse -File -ErrorAction SilentlyContinue | Where-Object {
        $_.Directory.Name -eq "$anio" -and
        $_.Extension -match '^\.docx?$' -and
        $_.Name -notmatch '^~' -and
        (Get-MonthFromName $_.Name) -eq $mUp
    })
}

# Detecta automaticamente el ultimo (Anio, Mes) REAL en la carpeta seleccionada (sin depender de CSVs viejos/vacios)
function Find-LatestBaseMonth() {
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) {
        return @{ Mes = 'NOVIEMBRE'; Anio = 2026; Count = 0 }
    }
    $yearDirs = @(Get-ChildItem -LiteralPath $script:raiz -Recurse -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^\d{4}$' })
    $years = @($yearDirs | ForEach-Object { [int]$_.Name } | Sort-Object -Unique -Descending)

    $fallback = $null
    foreach ($y in $years) {
        $files = @(Get-ChildItem -LiteralPath $script:raiz -Recurse -File -ErrorAction SilentlyContinue | Where-Object {
            $_.Directory.Name -eq "$y" -and $_.Extension -match '^\.docx?$' -and $_.Name -notmatch '^~'
        })
        for ($mIdx = 11; $mIdx -ge 0; $mIdx--) {
            $mName = $meses[$mIdx]
            $cnt = @($files | Where-Object { (Get-MonthFromName $_.Name) -eq $mName }).Count
            if ($cnt -ge 50) {
                return @{ Mes = $mName; Anio = $y; Count = $cnt }
            }
            if ($cnt -gt 0 -and -not $fallback) {
                $fallback = @{ Mes = $mName; Anio = $y; Count = $cnt }
            }
        }
    }
    if ($fallback) { return $fallback }
    return @{ Mes = 'NOVIEMBRE'; Anio = 2026; Count = 0 }
}

# Comprueba si el inventario CSV existe, tiene filas y corresponde a los archivos reales actuales de $script:raiz
function Test-InventoryValid([string]$invPath, [string]$mes, [int]$anio) {
    if (-not (Test-Path -LiteralPath $invPath)) { return $false }
    $csvRows = @(Import-Csv -LiteralPath $invPath)
    if ($csvRows.Count -eq 0) { return $false }
    $diskFiles = @(Get-MonthFilesOnDisk $mes $anio)
    if ($diskFiles.Count -ne $csvRows.Count) { return $false }
    foreach ($r in $csvRows) {
        if (-not $r.Rel) { return $false }
        $full = Join-Path $script:raiz $r.Rel.TrimStart('\')
        if (-not (Test-Path -LiteralPath $full)) { return $false }
    }
    return $true
}

# Ventana para pedir folio manual si algun documento no lo tiene
function Request-ManualFolio([string]$relPath, [string]$fileName) {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Ingresar Folio Manualmente'
    $dlg.Size = New-Object System.Drawing.Size(640, 295)
    $dlg.StartPosition = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 12)

    $lbl1 = New-Object System.Windows.Forms.Label
    $lbl1.Text = "No se pudo detectar automaticamente el folio en este documento:`r`n$relPath"
    $lbl1.Location = New-Object System.Drawing.Point(20, 20)
    $lbl1.Size = New-Object System.Drawing.Size(590, 70)
    $dlg.Controls.Add($lbl1)

    $lbl2 = New-Object System.Windows.Forms.Label
    $lbl2.Text = 'Escriba el numero de folio (por ejemplo 37.850):'
    $lbl2.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $lbl2.Location = New-Object System.Drawing.Point(20, 100)
    $lbl2.Size = New-Object System.Drawing.Size(580, 30)
    $dlg.Controls.Add($lbl2)

    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Font = New-Object System.Drawing.Font('Segoe UI', 16, [System.Drawing.FontStyle]::Bold)
    $txt.Location = New-Object System.Drawing.Point(20, 135)
    $txt.Size = New-Object System.Drawing.Size(260, 40)
    $dlg.Controls.Add($txt)

    $btnOpen = New-Object System.Windows.Forms.Button
    $btnOpen.Text = 'Abrir documento en Word'
    $btnOpen.Location = New-Object System.Drawing.Point(300, 135)
    $btnOpen.Size = New-Object System.Drawing.Size(290, 40)
    $btnOpen.Add_Click({
        $full = Join-Path $script:raiz $relPath.TrimStart('\')
        if (Test-Path -LiteralPath $full) { Start-Process -FilePath $full }
    })
    $dlg.Controls.Add($btnOpen)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = 'Guardar Folio'
    $btnOk.BackColor = [System.Drawing.Color]::FromArgb(34, 139, 34)
    $btnOk.ForeColor = [System.Drawing.Color]::White
    $btnOk.FlatStyle = 'Flat'
    $btnOk.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $btnOk.Location = New-Object System.Drawing.Point(20, 195)
    $btnOk.Size = New-Object System.Drawing.Size(260, 44)
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.Controls.Add($btnOk)
    $dlg.AcceptButton = $btnOk

    if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        return $txt.Text.Trim()
    }
    return ''
}

# Ventana de DOBLE VERIFICACION para Deshacer
function Confirm-DoubleVerification([string]$mesDest, [int]$anioDest, [int]$cantidad) {
    $msg1 = "ATENCION - PASO 1 DE 2:`r`n`r`n" +
            "Esta a punto de BORRAR los $cantidad certificados generados del mes de $mesDest $anioDest.`r`n" +
            "(Los certificados de meses anteriores NO se tocaran).`r`n`r`n" +
            "¿Esta seguro de que desea continuar al paso de confirmacion final?"
    $r1 = [System.Windows.Forms.MessageBox]::Show($form, $msg1, "Verificacion 1 de 2 - Deshacer $mesDest $anioDest", 'YesNo', 'Warning', 'Button2')
    if ($r1 -ne [System.Windows.Forms.DialogResult]::Yes) { return $false }

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Verificacion Final (2 de 2) - Confirmar Borrado de $mesDest $anioDest"
    $dlg.Size = New-Object System.Drawing.Size(580, 310)
    $dlg.StartPosition = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.BackColor = [System.Drawing.Color]::FromArgb(255, 245, 245)
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 12)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "PASO 2 DE 2 (SEGURIDAD):`r`nPara confirmar que desea eliminar los $cantidad certificados de $mesDest $anioDest, escriba la palabra BORRAR en el recuadro:"
    $lbl.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $lbl.ForeColor = [System.Drawing.Color]::FromArgb(160, 20, 20)
    $lbl.Location = New-Object System.Drawing.Point(20, 20)
    $lbl.Size = New-Object System.Drawing.Size(530, 85)
    $dlg.Controls.Add($lbl)

    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Font = New-Object System.Drawing.Font('Segoe UI', 18, [System.Drawing.FontStyle]::Bold)
    $txt.Location = New-Object System.Drawing.Point(20, 115)
    $txt.Size = New-Object System.Drawing.Size(260, 45)
    $dlg.Controls.Add($txt)

    $btnConfirm = New-Object System.Windows.Forms.Button
    $btnConfirm.Text = 'CONFIRMAR BORRADO'
    $btnConfirm.BackColor = [System.Drawing.Color]::FromArgb(190, 30, 30)
    $btnConfirm.ForeColor = [System.Drawing.Color]::White
    $btnConfirm.FlatStyle = 'Flat'
    $btnConfirm.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $btnConfirm.Location = New-Object System.Drawing.Point(20, 190)
    $btnConfirm.Size = New-Object System.Drawing.Size(260, 50)
    $btnConfirm.Enabled = $false
    $dlg.Controls.Add($btnConfirm)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'Cancelar (No borrar nada)'
    $btnCancel.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $btnCancel.Location = New-Object System.Drawing.Point(300, 190)
    $btnCancel.Size = New-Object System.Drawing.Size(245, 50)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.Controls.Add($btnCancel)

    $txt.Add_TextChanged({
        $btnConfirm.Enabled = ($txt.Text.Trim().ToUpperInvariant() -eq 'BORRAR')
    })
    $btnConfirm.Add_Click({
        if ($txt.Text.Trim().ToUpperInvariant() -eq 'BORRAR') {
            $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $dlg.Close()
        }
    })

    return ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK)
}

function Get-NextCompanyNumber() {
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) { return 1 }
    $dirs = @(Get-ChildItem -LiteralPath $script:raiz -Directory -ErrorAction SilentlyContinue)
    $nums = @($dirs | ForEach-Object { if ($_.Name -match '^(\d+)') { [int]$Matches[1] } })
    if ($nums.Count -eq 0) { return 1 }
    return (($nums | Measure-Object -Maximum).Maximum + 1)
}

function Show-NewCompanyOrBranchDialog([string]$mesOrig, [int]$anioOrig) {
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) {
        [System.Windows.Forms.MessageBox]::Show($form, 'Primero seleccione la carpeta de certificados.', 'Sin carpeta', 'OK', 'Warning') | Out-Null
        return $null
    }
    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mesOrig.ToLowerInvariant(), $anioOrig)
    $maxFolio = 37800
    if (Test-Path -LiteralPath $invPath) {
        $rws = @(Import-Csv -LiteralPath $invPath)
        $ns = @($rws | Where-Object { $_.FolioNum -match '^\d+$' } | ForEach-Object { [int]$_.FolioNum })
        if ($ns.Count -gt 0) { $maxFolio = ($ns | Measure-Object -Maximum).Maximum }
    }
    $suggestedFolio = Format-Folio ($maxFolio + 1)
    $nextNum = Get-NextCompanyNumber

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Agregar Nueva Empresa o Sucursal'
    $dlg.Size = New-Object System.Drawing.Size(750, 640)
    $dlg.MinimumSize = New-Object System.Drawing.Size(700, 480)
    $dlg.StartPosition = 'CenterParent'
    $dlg.FormBorderStyle = 'Sizable'
    $dlg.MaximizeBox = $true
    $dlg.MinimizeBox = $false
    $dlg.AutoScroll = $true
    $dlg.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 12)

    $lblHeader = New-Object System.Windows.Forms.Label
    $lblHeader.Text = "Crear carpeta y primer certificado base en $mesOrig $anioOrig"
    $lblHeader.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
    $lblHeader.ForeColor = [System.Drawing.Color]::FromArgb(20, 60, 140)
    $lblHeader.Location = New-Object System.Drawing.Point(22, 16)
    $lblHeader.Size = New-Object System.Drawing.Size(660, 32)
    $dlg.Controls.Add($lblHeader)

    $rbEmpresa = New-Object System.Windows.Forms.RadioButton
    $rbEmpresa.Text = 'Crear una EMPRESA NUEVA'
    $rbEmpresa.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $rbEmpresa.Location = New-Object System.Drawing.Point(25, 58)
    $rbEmpresa.Size = New-Object System.Drawing.Size(300, 30)
    $rbEmpresa.Checked = $true
    $dlg.Controls.Add($rbEmpresa)

    $rbSucursal = New-Object System.Windows.Forms.RadioButton
    $rbSucursal.Text = 'Agregar SUCURSAL a empresa existente'
    $rbSucursal.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $rbSucursal.Location = New-Object System.Drawing.Point(335, 58)
    $rbSucursal.Size = New-Object System.Drawing.Size(355, 30)
    $dlg.Controls.Add($rbSucursal)

    $lblEmp = New-Object System.Windows.Forms.Label
    $lblEmp.Text = "Nombre de carpeta de la nueva empresa (ej: $nextNum MI EMPRESA):"
    $lblEmp.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $lblEmp.Location = New-Object System.Drawing.Point(22, 102)
    $lblEmp.Size = New-Object System.Drawing.Size(650, 26)
    $dlg.Controls.Add($lblEmp)

    $txtNuevaEmp = New-Object System.Windows.Forms.TextBox
    $txtNuevaEmp.Text = "$nextNum "
    $txtNuevaEmp.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
    $txtNuevaEmp.Location = New-Object System.Drawing.Point(22, 130)
    $txtNuevaEmp.Size = New-Object System.Drawing.Size(650, 34)
    $dlg.Controls.Add($txtNuevaEmp)

    $cmbEmpExistente = New-Object System.Windows.Forms.ComboBox
    $cmbEmpExistente.DropDownStyle = 'DropDownList'
    $cmbEmpExistente.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
    $cmbEmpExistente.Location = New-Object System.Drawing.Point(22, 130)
    $cmbEmpExistente.Size = New-Object System.Drawing.Size(650, 34)
    $cmbEmpExistente.Visible = $false
    Get-ChildItem -LiteralPath $script:raiz -Directory -ErrorAction SilentlyContinue | Sort-Object Name | ForEach-Object { [void]$cmbEmpExistente.Items.Add($_.Name) }
    if ($cmbEmpExistente.Items.Count -gt 0) { $cmbEmpExistente.SelectedIndex = 0 }
    $dlg.Controls.Add($cmbEmpExistente)

    $lblSuc = New-Object System.Windows.Forms.Label
    $lblSuc.Text = 'Nombre de Sucursal (opcional si la empresa no tiene sucursales):'
    $lblSuc.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $lblSuc.Location = New-Object System.Drawing.Point(22, 178)
    $lblSuc.Size = New-Object System.Drawing.Size(650, 26)
    $dlg.Controls.Add($lblSuc)

    $txtSucursal = New-Object System.Windows.Forms.TextBox
    $txtSucursal.Font = New-Object System.Drawing.Font('Segoe UI', 13)
    $txtSucursal.Location = New-Object System.Drawing.Point(22, 206)
    $txtSucursal.Size = New-Object System.Drawing.Size(650, 34)
    $dlg.Controls.Add($txtSucursal)

    $lblInm = New-Object System.Windows.Forms.Label
    $lblInm.Text = 'Inmueble Tratado (aparece dentro del certificado):'
    $lblInm.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $lblInm.Location = New-Object System.Drawing.Point(22, 254)
    $lblInm.Size = New-Object System.Drawing.Size(650, 26)
    $dlg.Controls.Add($lblInm)

    $txtInmueble = New-Object System.Windows.Forms.TextBox
    $txtInmueble.Font = New-Object System.Drawing.Font('Segoe UI', 13)
    $txtInmueble.Location = New-Object System.Drawing.Point(22, 282)
    $txtInmueble.Size = New-Object System.Drawing.Size(650, 34)
    $dlg.Controls.Add($txtInmueble)

    $lblDir = New-Object System.Windows.Forms.Label
    $lblDir.Text = 'Direccion:'
    $lblDir.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $lblDir.Location = New-Object System.Drawing.Point(22, 330)
    $lblDir.Size = New-Object System.Drawing.Size(410, 26)
    $dlg.Controls.Add($lblDir)

    $txtDireccion = New-Object System.Windows.Forms.TextBox
    $txtDireccion.Font = New-Object System.Drawing.Font('Segoe UI', 13)
    $txtDireccion.Location = New-Object System.Drawing.Point(22, 358)
    $txtDireccion.Size = New-Object System.Drawing.Size(410, 34)
    $dlg.Controls.Add($txtDireccion)

    $lblCom = New-Object System.Windows.Forms.Label
    $lblCom.Text = 'Comuna:'
    $lblCom.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $lblCom.Location = New-Object System.Drawing.Point(450, 330)
    $lblCom.Size = New-Object System.Drawing.Size(222, 26)
    $dlg.Controls.Add($lblCom)

    $txtComuna = New-Object System.Windows.Forms.TextBox
    $txtComuna.Font = New-Object System.Drawing.Font('Segoe UI', 13)
    $txtComuna.Location = New-Object System.Drawing.Point(450, 358)
    $txtComuna.Size = New-Object System.Drawing.Size(222, 34)
    $dlg.Controls.Add($txtComuna)

    $lblFolio = New-Object System.Windows.Forms.Label
    $lblFolio.Text = "Folio para su certificado de $mesOrig $anioOrig (correlativo sugerido):"
    $lblFolio.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $lblFolio.Location = New-Object System.Drawing.Point(22, 406)
    $lblFolio.Size = New-Object System.Drawing.Size(650, 28)
    $dlg.Controls.Add($lblFolio)

    $txtFolio = New-Object System.Windows.Forms.TextBox
    $txtFolio.Text = $suggestedFolio
    $txtFolio.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
    $txtFolio.Location = New-Object System.Drawing.Point(22, 436)
    $txtFolio.Size = New-Object System.Drawing.Size(240, 36)
    $dlg.Controls.Add($txtFolio)

    $chkAbrir = New-Object System.Windows.Forms.CheckBox
    $chkAbrir.Text = 'Abrir el certificado creado en Word al terminar para revisarlo'
    $chkAbrir.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $chkAbrir.Checked = $true
    $chkAbrir.Location = New-Object System.Drawing.Point(22, 486)
    $chkAbrir.Size = New-Object System.Drawing.Size(650, 30)
    $dlg.Controls.Add($chkAbrir)

    $rbEmpresa.Add_CheckedChanged({
        if ($rbEmpresa.Checked) {
            $lblEmp.Text = "Nombre de carpeta de la nueva empresa (ej: $nextNum MI EMPRESA):"
            $txtNuevaEmp.Visible = $true
            $cmbEmpExistente.Visible = $false
            $lblSuc.Text = 'Nombre de Sucursal (opcional si la empresa no tiene sucursales):'
        } else {
            $lblEmp.Text = 'Seleccione la Empresa existente:'
            $txtNuevaEmp.Visible = $false
            $cmbEmpExistente.Visible = $true
            $lblSuc.Text = 'Nombre de la nueva Sucursal (obligatorio):'
        }
    })

    $btnCrear = New-Object System.Windows.Forms.Button
    $btnCrear.Text = 'CREAR CARPETA Y CERTIFICADO'
    $btnCrear.BackColor = [System.Drawing.Color]::FromArgb(25, 135, 60)
    $btnCrear.ForeColor = [System.Drawing.Color]::White
    $btnCrear.FlatStyle = 'Flat'
    $btnCrear.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $btnCrear.Location = New-Object System.Drawing.Point(22, 532)
    $btnCrear.Size = New-Object System.Drawing.Size(360, 52)
    $dlg.Controls.Add($btnCrear)

    $btnCerrar = New-Object System.Windows.Forms.Button
    $btnCerrar.Text = 'Cancelar'
    $btnCerrar.Font = New-Object System.Drawing.Font('Segoe UI', 12)
    $btnCerrar.Location = New-Object System.Drawing.Point(405, 532)
    $btnCerrar.Size = New-Object System.Drawing.Size(267, 52)
    $btnCerrar.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.Controls.Add($btnCerrar)

    $script:createdResult = $null
    $btnCrear.Add_Click({
        $modo = if ($rbEmpresa.Checked) { 'Empresa' } else { 'Sucursal' }
        $empName = if ($rbEmpresa.Checked) { $txtNuevaEmp.Text.Trim().ToUpperInvariant() } else { [string]$cmbEmpExistente.SelectedItem }
        $sucName = $txtSucursal.Text.Trim().ToUpperInvariant()
        if ($modo -eq 'Empresa' -and ($empName -match '^\d+$' -or $empName.Length -lt 3)) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Escriba el nombre de la nueva empresa (por ejemplo: 42 PANADERIA CENTRAL).', 'Falta nombre', 'OK', 'Warning') | Out-Null
            return
        }
        if ($modo -eq 'Sucursal' -and -not $sucName) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Escriba el nombre de la nueva sucursal.', 'Falta sucursal', 'OK', 'Warning') | Out-Null
            return
        }
        if ($txtFolio.Text.Trim() -notmatch '^[0-9\.]+$') {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'El folio debe ser un numero valido (por ejemplo 37.874).', 'Folio invalido', 'OK', 'Warning') | Out-Null
            return
        }
        $inmText = if ($txtInmueble.Text.Trim()) { $txtInmueble.Text.Trim() } elseif ($sucName) { $sucName } else { ($empName -replace '^\d+[\-\s]*', '').Trim() }

        $dlg.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $btnCrear.Enabled = $false
        try {
            $script:createdResult = & (Join-Path $tools 'nueva-empresa-sucursal.ps1') `
                -Modo $modo `
                -CarpetaEmpresa $empName `
                -NombreSucursal $sucName `
                -Inmueble $inmText `
                -Direccion $txtDireccion.Text.Trim() `
                -Comuna $txtComuna.Text.Trim() `
                -MesBase $mesOrig `
                -AnioBase $anioOrig `
                -FolioInicial $txtFolio.Text.Trim() `
                -Raiz $script:raiz `
                -AbrirEnWord:($chkAbrir.Checked)
            $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $dlg.Close()
        } catch {
            [System.Windows.Forms.MessageBox]::Show($dlg, "No se pudo crear: $($_.Exception.Message)", 'Error', 'OK', 'Error') | Out-Null
        } finally {
            $dlg.Cursor = [System.Windows.Forms.Cursors]::Default
            $btnCrear.Enabled = $true
        }
    })

    if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        return $script:createdResult
    }
    return $null
}

# ==================== VENTANA PRINCIPAL ====================
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Generador Mensual de Certificados - Parra & Mauro Ltda.'
# Tamano compatible con pantallas 1366x768 y 1280x720 (notebooks antiguos)
$form.Size = New-Object System.Drawing.Size(1080, 680)
$form.MinimumSize = New-Object System.Drawing.Size(960, 560)
$icoFile = Join-Path $tools 'icono-certificados.ico'
if (Test-Path -LiteralPath $icoFile) {
    try { $form.Icon = New-Object System.Drawing.Icon($icoFile) } catch {}
}
$form.StartPosition = 'CenterScreen'
$form.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
$form.Font = New-Object System.Drawing.Font('Segoe UI', 11)

# Banner discreto de actualizaciones (Modo A)
$pnlUpdateBanner = New-Object System.Windows.Forms.Panel
$pnlUpdateBanner.Dock = 'Top'
$pnlUpdateBanner.Height = 42
$pnlUpdateBanner.BackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
$pnlUpdateBanner.Padding = New-Object System.Windows.Forms.Padding(14, 6, 10, 6)
$pnlUpdateBanner.Visible = $false
$form.Controls.Add($pnlUpdateBanner)

$btnDismissUpdate = New-Object System.Windows.Forms.Button
$btnDismissUpdate.Text = 'X'
$btnDismissUpdate.Dock = 'Right'; $btnDismissUpdate.Width = 30
$btnDismissUpdate.FlatStyle = 'Flat'; $btnDismissUpdate.FlatAppearance.BorderSize = 0
$btnDismissUpdate.BackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
$btnDismissUpdate.ForeColor = [System.Drawing.Color]::FromArgb(30, 58, 138)
$btnDismissUpdate.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$btnDismissUpdate.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlUpdateBanner.Controls.Add($btnDismissUpdate)

$btnViewUpdate = New-Object System.Windows.Forms.Button
$btnViewUpdate.Text = 'Ver novedades'
$btnViewUpdate.Dock = 'Right'; $btnViewUpdate.Width = 114
$btnViewUpdate.FlatStyle = 'Flat'
$btnViewUpdate.BackColor = [System.Drawing.Color]::White
$btnViewUpdate.ForeColor = [System.Drawing.Color]::FromArgb(30, 58, 138)
$btnViewUpdate.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$btnViewUpdate.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlUpdateBanner.Controls.Add($btnViewUpdate)

$btnDoUpdate = New-Object System.Windows.Forms.Button
$btnDoUpdate.Text = 'Actualizar ahora'
$btnDoUpdate.Dock = 'Right'; $btnDoUpdate.Width = 138
$btnDoUpdate.BackColor = [System.Drawing.Color]::FromArgb(25, 135, 60)
$btnDoUpdate.ForeColor = [System.Drawing.Color]::White
$btnDoUpdate.FlatStyle = 'Flat'; $btnDoUpdate.FlatAppearance.BorderSize = 0
$btnDoUpdate.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$btnDoUpdate.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlUpdateBanner.Controls.Add($btnDoUpdate)

$lblUpdateBanner = New-Object System.Windows.Forms.Label
$lblUpdateBanner.Text = 'Nueva version disponible'
$lblUpdateBanner.Dock = 'Fill'; $lblUpdateBanner.TextAlign = 'MiddleLeft'
$lblUpdateBanner.ForeColor = [System.Drawing.Color]::FromArgb(30, 58, 138)
$lblUpdateBanner.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$pnlUpdateBanner.Controls.Add($lblUpdateBanner)

# Contenedor del cuerpo principal para que el banner superior nunca tape nada
$bodyHost = New-Object System.Windows.Forms.Panel
$bodyHost.Dock = 'Fill'
$bodyHost.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
$form.Controls.Add($bodyHost)
$bodyHost.BringToFront()

# Panel Superior: Seleccion y Resumen Claro
$pnlTop = New-Object System.Windows.Forms.Panel
$pnlTop.Location = New-Object System.Drawing.Point(14, 12)
$pnlTop.Size = New-Object System.Drawing.Size(1036, 140)
$pnlTop.Anchor = 'Top, Left, Right'
$pnlTop.BackColor = [System.Drawing.Color]::White
$pnlTop.BorderStyle = 'FixedSingle'
$bodyHost.Controls.Add($pnlTop)

$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = '1. Mes anterior (origen):'
$lblTitle.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
$lblTitle.Location = New-Object System.Drawing.Point(14, 16)
$lblTitle.Size = New-Object System.Drawing.Size(215, 28)
$pnlTop.Controls.Add($lblTitle)

$cmbMes = New-Object System.Windows.Forms.ComboBox
$cmbMes.DropDownStyle = 'DropDownList'
$cmbMes.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
$cmbMes.Location = New-Object System.Drawing.Point(232, 12)
$cmbMes.Size = New-Object System.Drawing.Size(175, 34)
$meses | ForEach-Object { [void]$cmbMes.Items.Add($_) }
$pnlTop.Controls.Add($cmbMes)

$numAnio = New-Object System.Windows.Forms.NumericUpDown
$numAnio.Minimum = 2024
$numAnio.Maximum = 2040
$numAnio.Value = 2026
$numAnio.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
$numAnio.Location = New-Object System.Drawing.Point(416, 12)
$numAnio.Size = New-Object System.Drawing.Size(92, 34)
$pnlTop.Controls.Add($numAnio)

$lblFolioIni = New-Object System.Windows.Forms.Label
$lblFolioIni.Text = 'Primer folio nuevo:'
$lblFolioIni.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblFolioIni.Location = New-Object System.Drawing.Point(518, 17)
$lblFolioIni.Size = New-Object System.Drawing.Size(132, 24)
$pnlTop.Controls.Add($lblFolioIni)

$txtFolioIni = New-Object System.Windows.Forms.TextBox
$txtFolioIni.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
$txtFolioIni.Location = New-Object System.Drawing.Point(650, 13)
$txtFolioIni.Size = New-Object System.Drawing.Size(92, 32)
$pnlTop.Controls.Add($txtFolioIni)

$btnAuto = New-Object System.Windows.Forms.Button
$btnAuto.Text = 'Detectar mes'
$btnAuto.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$btnAuto.Location = New-Object System.Drawing.Point(752, 11)
$btnAuto.Size = New-Object System.Drawing.Size(115, 34)
$btnAuto.Anchor = 'Top, Right'
$pnlTop.Controls.Add($btnAuto)

$btnCambiarCarpeta = New-Object System.Windows.Forms.Button
$btnCambiarCarpeta.Text = 'Cambiar carpeta...'
$btnCambiarCarpeta.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnCambiarCarpeta.Location = New-Object System.Drawing.Point(875, 11)
$btnCambiarCarpeta.Size = New-Object System.Drawing.Size(148, 34)
$btnCambiarCarpeta.Anchor = 'Top, Right'
$pnlTop.Controls.Add($btnCambiarCarpeta)

$lblTargetInfo = New-Object System.Windows.Forms.Label
$lblTargetInfo.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
$lblTargetInfo.ForeColor = [System.Drawing.Color]::FromArgb(15, 82, 186)
$lblTargetInfo.Location = New-Object System.Drawing.Point(14, 56)
$lblTargetInfo.Size = New-Object System.Drawing.Size(850, 34)
$lblTargetInfo.Anchor = 'Top, Left, Right'
$pnlTop.Controls.Add($lblTargetInfo)

$btnCheckUpdate = New-Object System.Windows.Forms.Button
$btnCheckUpdate.Text = 'Buscar actualizaciones'
$btnCheckUpdate.Font = New-Object System.Drawing.Font('Segoe UI', 8.5)
$btnCheckUpdate.FlatStyle = 'Flat'
$btnCheckUpdate.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
$btnCheckUpdate.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
$btnCheckUpdate.Location = New-Object System.Drawing.Point(875, 55)
$btnCheckUpdate.Size = New-Object System.Drawing.Size(148, 28)
$btnCheckUpdate.Anchor = 'Top, Right'
$pnlTop.Controls.Add($btnCheckUpdate)

$lblSummaryInfo = New-Object System.Windows.Forms.Label
$lblSummaryInfo.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Regular)
$lblSummaryInfo.ForeColor = [System.Drawing.Color]::FromArgb(40, 40, 40)
$lblSummaryInfo.Location = New-Object System.Drawing.Point(14, 94)
$lblSummaryInfo.Size = New-Object System.Drawing.Size(1008, 38)
$lblSummaryInfo.Anchor = 'Top, Left, Right'
$pnlTop.Controls.Add($lblSummaryInfo)

# Panel de Botones Grandes
$btnSimular = New-Object System.Windows.Forms.Button
$btnSimular.Text = 'PASO 1: Revisar y Simular'
$btnSimular.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$btnSimular.BackColor = [System.Drawing.Color]::FromArgb(30, 100, 200)
$btnSimular.ForeColor = [System.Drawing.Color]::White
$btnSimular.FlatStyle = 'Flat'
$btnSimular.Location = New-Object System.Drawing.Point(14, 162)
$btnSimular.Size = New-Object System.Drawing.Size(222, 52)
$bodyHost.Controls.Add($btnSimular)

$btnGenerar = New-Object System.Windows.Forms.Button
$btnGenerar.Text = 'PASO 2: Crear Certificados'
$btnGenerar.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$btnGenerar.BackColor = [System.Drawing.Color]::FromArgb(25, 135, 60)
$btnGenerar.ForeColor = [System.Drawing.Color]::White
$btnGenerar.FlatStyle = 'Flat'
$btnGenerar.Location = New-Object System.Drawing.Point(246, 162)
$btnGenerar.Size = New-Object System.Drawing.Size(232, 52)
$bodyHost.Controls.Add($btnGenerar)

$btnNuevaEmp = New-Object System.Windows.Forms.Button
$btnNuevaEmp.Text = '+ Nueva Empresa / Sucursal'
$btnNuevaEmp.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnNuevaEmp.BackColor = [System.Drawing.Color]::FromArgb(105, 65, 198)
$btnNuevaEmp.ForeColor = [System.Drawing.Color]::White
$btnNuevaEmp.FlatStyle = 'Flat'
$btnNuevaEmp.Location = New-Object System.Drawing.Point(488, 162)
$btnNuevaEmp.Size = New-Object System.Drawing.Size(218, 52)
$bodyHost.Controls.Add($btnNuevaEmp)

$btnCarpeta = New-Object System.Windows.Forms.Button
$btnCarpeta.Text = 'Abrir Carpeta'
$btnCarpeta.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnCarpeta.BackColor = [System.Drawing.Color]::FromArgb(230, 235, 242)
$btnCarpeta.Location = New-Object System.Drawing.Point(716, 162)
$btnCarpeta.Size = New-Object System.Drawing.Size(150, 52)
$bodyHost.Controls.Add($btnCarpeta)

$btnDeshacer = New-Object System.Windows.Forms.Button
$btnDeshacer.Text = 'Deshacer Mes Creado'
$btnDeshacer.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnDeshacer.BackColor = [System.Drawing.Color]::FromArgb(250, 225, 225)
$btnDeshacer.ForeColor = [System.Drawing.Color]::FromArgb(160, 20, 20)
$btnDeshacer.FlatStyle = 'Flat'
$btnDeshacer.Location = New-Object System.Drawing.Point(876, 162)
$btnDeshacer.Size = New-Object System.Drawing.Size(174, 52)
$bodyHost.Controls.Add($btnDeshacer)

# Barra de progreso y estado
$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = 'Listo. Pulse "PASO 1: Revisar y Simular" para verificar los documentos antes de crear.'
$lblStatus.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$lblStatus.Location = New-Object System.Drawing.Point(14, 224)
$lblStatus.Size = New-Object System.Drawing.Size(1036, 26)
$lblStatus.Anchor = 'Top, Left, Right'
$bodyHost.Controls.Add($lblStatus)

$prog = New-Object System.Windows.Forms.ProgressBar
$prog.Location = New-Object System.Drawing.Point(14, 254)
$prog.Size = New-Object System.Drawing.Size(1036, 20)
$prog.Anchor = 'Top, Left, Right'
$prog.Style = 'Continuous'
$bodyHost.Controls.Add($prog)

# Tabla de vista previa y resultados
$grid = New-Object System.Windows.Forms.DataGridView
$grid.Location = New-Object System.Drawing.Point(14, 282)
$grid.Size = New-Object System.Drawing.Size(1036, 344)
$grid.Anchor = 'Top, Bottom, Left, Right'
$grid.ReadOnly = $true
$grid.AllowUserToAddRows = $false
$grid.AllowUserToDeleteRows = $false
$grid.RowHeadersVisible = $false
$grid.SelectionMode = 'FullRowSelect'
$grid.AutoSizeColumnsMode = 'Fill'
$grid.BackgroundColor = [System.Drawing.Color]::White
$grid.Font = New-Object System.Drawing.Font('Segoe UI', 10.5)
$grid.ColumnHeadersHeight = 34
$grid.RowTemplate.Height = 28

$colAbrir = New-Object System.Windows.Forms.DataGridViewButtonColumn
$colAbrir.Name = 'Abrir'
$colAbrir.HeaderText = 'Word'
$colAbrir.Text = 'Abrir'
$colAbrir.UseColumnTextForButtonValue = $true
$colAbrir.FlatStyle = 'Flat'
$colAbrir.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(34, 150, 70)
$colAbrir.DefaultCellStyle.ForeColor = [System.Drawing.Color]::White
$colAbrir.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(25, 120, 55)
$colAbrir.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::White
$colAbrir.DefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
[void]$grid.Columns.Add($colAbrir)

[void]$grid.Columns.Add('Num', '#')
[void]$grid.Columns.Add('Empresa', 'Empresa / Sucursal')
[void]$grid.Columns.Add('ArchivoNuevo', 'Certificado a Crear')
[void]$grid.Columns.Add('FolioAnt', 'Folio Anterior')
[void]$grid.Columns.Add('FolioNuevo', 'Folio Nuevo')
[void]$grid.Columns.Add('Estado', 'Estado')
$grid.Columns['Abrir'].FillWeight = 8
$grid.Columns['Num'].FillWeight = 6
$grid.Columns['Empresa'].FillWeight = 31
$grid.Columns['ArchivoNuevo'].FillWeight = 26
$grid.Columns['FolioAnt'].FillWeight = 11
$grid.Columns['FolioNuevo'].FillWeight = 11
$grid.Columns['Estado'].FillWeight = 19
foreach ($col in $grid.Columns) { $col.SortMode = 'NotSortable' }
$bodyHost.Controls.Add($grid)

function Set-BusyBanner([string]$msg, [int]$val = 0, [int]$max = 100) {
    $lblStatus.BackColor = [System.Drawing.Color]::FromArgb(255, 243, 190)
    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(140, 70, 0)
    $lblStatus.Text = "  [TRABAJANDO - NO CIERRE LA VENTANA]  $msg"
    if ($max -gt 0) {
        $prog.Maximum = $max
        $prog.Value = [Math]::Min([Math]::Max($val, 0), $max)
    }
    [System.Windows.Forms.Application]::DoEvents()
}

function Set-IdleBanner([string]$msg) {
    $lblStatus.BackColor = [System.Drawing.Color]::Transparent
    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(20, 20, 20)
    $lblStatus.Text = $msg
    [System.Windows.Forms.Application]::DoEvents()
}

function Set-AllButtonsEnabled([bool]$enabled) {
    $btnGenerar.Enabled = $enabled
    $btnSimular.Enabled = $enabled
    $btnDeshacer.Enabled = $enabled
    $btnCambiarCarpeta.Enabled = $enabled
    $btnAuto.Enabled = $enabled
    $btnNuevaEmp.Enabled = $enabled
    $cmbMes.Enabled = $enabled
    $numAnio.Enabled = $enabled
    $txtFolioIni.Enabled = $enabled
}

function Get-DesiredStartFolio([int]$defaultStart) {
    $raw = ($txtFolioIni.Text -replace '[^\d]', '')
    if ($raw -match '^\d+$' -and [int]$raw -gt 0) { return [int]$raw }
    return $defaultStart
}

function Update-HeaderLabels([bool]$resetFolioBox = $false) {
    $mOrig = [string]$cmbMes.SelectedItem
    $aOrig = [int]$numAnio.Value
    if (-not $mOrig) { return }
    $next1 = Get-NextMonth $mOrig $aOrig
    $mDest = $next1.Mes; $aDest = $next1.Anio
    $next2 = Get-NextMonth $mDest $aDest
    $mHasta = $next2.Mes; $aHasta = $next2.Anio

    $lblTargetInfo.Text = "MES A CREAR:  $mDest $aDest   (Validez: Desde el 01 de $mDest $aDest  al  15 de $mHasta $aHasta)"

    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    if (Test-InventoryValid $invPath $mOrig $aOrig) {
        $rows = @(Import-Csv -LiteralPath $invPath)
        $nums = @($rows | Where-Object { $_.FolioNum -match '^\d+$' } | ForEach-Object { [int]$_.FolioNum })
        if ($nums.Count -gt 0) {
            $minF = ($nums | Measure-Object -Minimum).Minimum
            $maxF = ($nums | Measure-Object -Maximum).Maximum
            $autoStart = $maxF + 1
            if ($resetFolioBox -or -not ($txtFolioIni.Text.Trim())) {
                $script:suppressEvents = $true
                $txtFolioIni.Text = Format-Folio $autoStart
                $script:suppressEvents = $false
            }
            $newStart = Get-DesiredStartFolio $autoStart
            $newEnd = $newStart + $rows.Count - 1
            $dups = @($nums | Group-Object | Where-Object { $_.Count -gt 1 })
            $dupNote = if ($dups.Count -gt 0) { "  |  Aviso: $($dups.Count) folios repetidos en $mOrig (se corregiran en $mDest)" } else { '' }
            $lblSummaryInfo.Text = "$mOrig ${aOrig}: $($rows.Count) certificados (Max folio: $(Format-Folio $maxF)) -> Nuevos folios: $(Format-Folio $newStart) al $(Format-Folio $newEnd)$dupNote"
            return
        }
    }
    $diskCnt = @(Get-MonthFilesOnDisk $mOrig $aOrig).Count
    if ($resetFolioBox) {
        $script:suppressEvents = $true
        $txtFolioIni.Text = ''
        $script:suppressEvents = $false
    }
    if ($diskCnt -gt 0) {
        $lblSummaryInfo.Text = "Se detectaron $diskCnt archivos de $mOrig $aOrig en la carpeta. Pulse 'PASO 1: Revisar y Simular' para leer sus folios."
    } else {
        $lblSummaryInfo.Text = "No se encontraron archivos de $mOrig en las carpetas del anio $aOrig."
    }
}

function Load-SimulationGrid([bool]$forceExtract = $false, [bool]$resetFolioBox = $false) {
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) { return }
    $mOrig = [string]$cmbMes.SelectedItem
    $aOrig = [int]$numAnio.Value
    if (-not $mOrig) { return }
    $next1 = Get-NextMonth $mOrig $aOrig
    $mDest = $next1.Mes; $aDest = $next1.Anio

    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    $validInv = Test-InventoryValid $invPath $mOrig $aOrig

    if ($forceExtract -or -not $validInv) {
        $diskFiles = @(Get-MonthFilesOnDisk $mOrig $aOrig)
        if ($diskFiles.Count -eq 0) {
            $grid.Rows.Clear()
            Update-HeaderLabels $true
            Set-IdleBanner "No se encontraron certificados de $mOrig en las carpetas del anio $aOrig."
            if ($forceExtract) {
                [System.Windows.Forms.MessageBox]::Show($form, "No se encontraron archivos de $mOrig en las carpetas del anio $aOrig.", 'Sin archivos', 'OK', 'Warning') | Out-Null
            }
            return
        }

        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        Set-AllButtonsEnabled $false
        $swRead = [System.Diagnostics.Stopwatch]::StartNew()
        Set-BusyBanner "Iniciando Microsoft Word para leer $($diskFiles.Count) documentos de $mOrig $aOrig..." 0 $diskFiles.Count
        try {
            $cb = {
                param($idx, $tot, $rel)
                $pct = [int](($idx / [double]$tot) * 100)
                $shortName = Split-Path $rel -Leaf
                $elap = $swRead.Elapsed.ToString('mm\:ss')
                Set-BusyBanner "Leyendo documento $idx de $tot ($pct%) [$elap]: $shortName" $idx $tot
            }
            & (Join-Path $tools 'extraer-mes.ps1') -Mes $mOrig -Anio $aOrig -Raiz $script:raiz -OnProgress $cb | Out-Null
            $swRead.Stop()
            $readTimeNote = "  |  Lectura: $(Format-Duration $swRead.Elapsed)"
        } finally {
            $form.Cursor = [System.Windows.Forms.Cursors]::Default
            Set-AllButtonsEnabled $true
        }
    } else {
        $readTimeNote = ''
    }

    if (-not (Test-Path -LiteralPath $invPath)) {
        $grid.Rows.Clear()
        Update-HeaderLabels $true
        Set-IdleBanner "No se pudo leer el inventario de $mOrig $aOrig."
        return
    }

    $rows = @(Import-Csv -LiteralPath $invPath)
    foreach ($r in $rows) {
        if ($r.Rel) { $r.Path = Join-Path $script:raiz $r.Rel.TrimStart('\') }
    }
    if ($rows.Count -eq 0) {
        $grid.Rows.Clear()
        Update-HeaderLabels $true
        return
    }

    # Si falta algun folio, ofrecer ingresarlo manualmente
    $faltantes = @($rows | Where-Object { $_.FolioNum -notmatch '^\d+$' })
    if ($faltantes.Count -gt 0) {
        $manualPath = Join-Path $tools 'folios-manuales.csv'
        $manualList = if (Test-Path -LiteralPath $manualPath) { @(Import-Csv -LiteralPath $manualPath) } else { @() }
        foreach ($f in $faltantes) {
            $val = Request-ManualFolio $f.Rel $f.FileName
            if ($val -match '^[0-9\.]+$') {
                $f.FolioRaw = $val
                $f.FolioNum = ($val -replace '\.', '')
                $manualList = @($manualList | Where-Object { $_.Rel -ne $f.Rel }) + @([pscustomobject]@{ Rel = $f.Rel; Folio = $val })
            }
        }
        if ($manualList.Count -gt 0) {
            $manualList | Export-Csv -LiteralPath $manualPath -NoTypeInformation -Encoding UTF8
        }
        $rows | Export-Csv -LiteralPath $invPath -NoTypeInformation -Encoding UTF8
    }

    $nums = @($rows | Where-Object { $_.FolioNum -match '^\d+$' } | ForEach-Object { [int]$_.FolioNum })
    $maxFolio = if ($nums.Count -gt 0) { ($nums | Measure-Object -Maximum).Maximum } else { 0 }
    $autoStart = $maxFolio + 1
    if ($resetFolioBox -or -not ($txtFolioIni.Text.Trim())) {
        $script:suppressEvents = $true
        $txtFolioIni.Text = Format-Folio $autoStart
        $script:suppressEvents = $false
    }
    $nextFolio = Get-DesiredStartFolio $autoStart

    # Cargar posibles errores del ultimo log del mes destino para mostrarlos en rojo
    $errByRel = @{}
    $destLogPath = Join-Path $tools ("log-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)
    if (Test-Path -LiteralPath $destLogPath) {
        foreach ($lr in @(Import-Csv -LiteralPath $destLogPath)) {
            if ($lr.Status -eq 'ERROR' -and $lr.Rel) { $errByRel[$lr.Rel] = $lr.Notes }
        }
    }

    $grid.Rows.Clear()
    $i = 0; $listos = 0; $existentes = 0; $erroresPrev = 0
    foreach ($r in $rows) {
        $i++
        $newName = Get-NewFileName $r.FileName $mOrig $mDest $aOrig $aDest
        $srcDir = Split-Path $r.Path -Parent
        $dstDir = if ((Split-Path $srcDir -Leaf) -match '^\d{4}$' -and (Split-Path $srcDir -Leaf) -ne "$aDest") {
            Join-Path (Split-Path $srcDir -Parent) "$aDest"
        } else { $srcDir }
        $dstPath = Join-Path $dstDir $newName

        $newFolioStr = Format-Folio $nextFolio
        $nextFolio++

        $yaExiste = Test-Path -LiteralPath $dstPath
        $estado = if ($yaExiste) {
            $existentes++; 'YA EXISTE'
        } elseif ($errByRel.ContainsKey($r.Rel)) {
            $erroresPrev++; "ERROR: $($errByRel[$r.Rel])"
        } else {
            $listos++; 'LISTO PARA CREAR'
        }
        $parts = $r.Rel.TrimStart('\') -split '\\'
        $emp = if ($parts.Count -ge 2) { "$($parts[0]) \ $($parts[1])" } else { $parts[0] }

        $rowIdx = $grid.Rows.Add('Abrir', $i, $emp, $newName, $r.FolioRaw, $newFolioStr, $estado)
        $grid.Rows[$rowIdx].Tag = @{ SrcPath = $r.Path; DstPath = $dstPath; Rel = $r.Rel }
        if ($yaExiste) {
            $grid.Rows[$rowIdx].DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(230, 245, 230)
        } elseif ($estado -like 'ERROR*') {
            $grid.Rows[$rowIdx].DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 228, 228)
            $grid.Rows[$rowIdx].DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(160, 20, 20)
        }
        $grid.Rows[$rowIdx].Cells['Abrir'].Style.BackColor = [System.Drawing.Color]::FromArgb(34, 150, 70)
        $grid.Rows[$rowIdx].Cells['Abrir'].Style.ForeColor = [System.Drawing.Color]::White
    }

    Update-HeaderLabels $false
    $prog.Maximum = [Math]::Max(1, $rows.Count); $prog.Value = $rows.Count
    $errText = if ($erroresPrev -gt 0) { ", $erroresPrev con error" } else { '' }
    Set-IdleBanner "Carpeta: $(Split-Path $script:raiz -Leaf)  |  $($rows.Count) certificados ($listos por crear, $existentes ya creados$errText)$readTimeNote"
}

function Open-RowDocument([int]$rowIndex) {
    if ($rowIndex -lt 0 -or $rowIndex -ge $grid.Rows.Count) { return }
    $tag = $grid.Rows[$rowIndex].Tag
    if (-not $tag) { return }
    if ($tag.DstPath -and (Test-Path -LiteralPath $tag.DstPath)) {
        Start-Process -FilePath $tag.DstPath
    } elseif ($tag.SrcPath -and (Test-Path -LiteralPath $tag.SrcPath)) {
        Start-Process -FilePath $tag.SrcPath
    }
}

$grid.Add_CellContentClick({
    param($sender, $e)
    if ($e.RowIndex -ge 0 -and $grid.Columns[$e.ColumnIndex].Name -eq 'Abrir') {
        Open-RowDocument $e.RowIndex
    }
})

$grid.Add_CellDoubleClick({
    param($sender, $e)
    Open-RowDocument $e.RowIndex
})

function On-MonthOrYearChanged() {
    if ($script:suppressEvents) { return }
    $mOrig = [string]$cmbMes.SelectedItem
    $aOrig = [int]$numAnio.Value
    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    if (Test-InventoryValid $invPath $mOrig $aOrig) {
        Load-SimulationGrid $false $true
    } else {
        $grid.Rows.Clear()
        Update-HeaderLabels $true
        $cnt = @(Get-MonthFilesOnDisk $mOrig $aOrig).Count
        if ($cnt -gt 0) {
            Set-IdleBanner "Mes cambiado a $mOrig $aOrig ($cnt archivos encontrados). Pulse 'PASO 1: Revisar y Simular' para cargarlos."
        } else {
            Set-IdleBanner "No se encontraron archivos de $mOrig en las carpetas del anio $aOrig."
        }
    }
}

$cmbMes.Add_SelectedIndexChanged({ On-MonthOrYearChanged })
$numAnio.Add_ValueChanged({ On-MonthOrYearChanged })
$txtFolioIni.Add_Leave({
    if ($script:suppressEvents) { return }
    $mOrig = [string]$cmbMes.SelectedItem
    $aOrig = [int]$numAnio.Value
    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    if (Test-InventoryValid $invPath $mOrig $aOrig) {
        Load-SimulationGrid $false $false
    }
})

function Select-DetectedMonthAndLoad([bool]$autoLoadIfValid = $true) {
    $det = Find-LatestBaseMonth
    $script:suppressEvents = $true
    $cmbMes.SelectedItem = $det.Mes
    $numAnio.Value = $det.Anio
    $script:suppressEvents = $false
    Update-HeaderLabels $true
    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $det.Mes.ToLowerInvariant(), $det.Anio)
    if ($autoLoadIfValid -and (Test-InventoryValid $invPath $det.Mes $det.Anio)) {
        Load-SimulationGrid $false $true
    } else {
        $grid.Rows.Clear()
        if ($det.Count -gt 0) {
            Set-IdleBanner "Carpeta cargada: $(Split-Path $script:raiz -Leaf)  |  Ultimo mes detectado: $($det.Mes) $($det.Anio) ($($det.Count) archivos). Pulse 'PASO 1: Revisar y Simular'."
        } else {
            Set-IdleBanner "Carpeta cargada: $(Split-Path $script:raiz -Leaf). No se detectaron carpetas de anio (ej. 2026) con certificados."
        }
    }
}

$btnCambiarCarpeta.Add_Click({
    $nueva = Select-CertificatesFolder $script:raiz
    if ($nueva) {
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        Set-BusyBanner "Analizando carpeta seleccionada ($(Split-Path $nueva -Leaf))... Por favor espere..." 20 100
        try {
            $script:raiz = $nueva
            Select-DetectedMonthAndLoad $true
        } finally {
            $form.Cursor = [System.Windows.Forms.Cursors]::Default
        }
    }
})

$btnAuto.Add_Click({
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) {
        [System.Windows.Forms.MessageBox]::Show($form, 'Primero seleccione una carpeta de certificados.', 'Sin carpeta', 'OK', 'Warning') | Out-Null
        return
    }
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    Set-BusyBanner "Buscando el ultimo mes en las carpetas... Por favor espere..." 20 100
    try {
        Select-DetectedMonthAndLoad $true
    } finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
})

$btnSimular.Add_Click({
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) {
        [System.Windows.Forms.MessageBox]::Show($form, 'Primero seleccione la carpeta de certificados.', 'Sin carpeta', 'OK', 'Warning') | Out-Null
        return
    }
    $mOrig = [string]$cmbMes.SelectedItem
    $aOrig = [int]$numAnio.Value
    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    if (Test-InventoryValid $invPath $mOrig $aOrig) {
        $r = [System.Windows.Forms.MessageBox]::Show(
            $form,
            "El inventario de $mOrig $aOrig ya esta listo.`r`n`r`n" +
            "- Pulse 'SI' si modifico algun certificado manualmente en Word y desea volver a leer todos los documentos desde cero (toma ~1 a 2 minutos).`r`n" +
            "- Pulse 'NO' para actualizar la vista previa instantaneamente.",
            'Revisar y Simular', 'YesNoCancel', 'Question', 'Button2'
        )
        if ($r -eq [System.Windows.Forms.DialogResult]::Yes) {
            Load-SimulationGrid $true $true
        } elseif ($r -eq [System.Windows.Forms.DialogResult]::No) {
            Load-SimulationGrid $false $false
        }
    } else {
        Load-SimulationGrid $true $true
    }
})

$btnGenerar.Add_Click({
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) {
        [System.Windows.Forms.MessageBox]::Show($form, 'Primero seleccione la carpeta de certificados.', 'Sin carpeta', 'OK', 'Warning') | Out-Null
        return
    }
    $mOrig = [string]$cmbMes.SelectedItem
    $aOrig = [int]$numAnio.Value
    $next1 = Get-NextMonth $mOrig $aOrig
    $mDest = $next1.Mes; $aDest = $next1.Anio
    $next2 = Get-NextMonth $mDest $aDest
    $mHasta = $next2.Mes; $aHasta = $next2.Anio

    Load-SimulationGrid $false $false
    if ($grid.Rows.Count -eq 0) { return }

    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    $invRows = @(Import-Csv -LiteralPath $invPath)
    $sinFolio = @($invRows | Where-Object { $_.FolioNum -notmatch '^\d+$' })
    if ($sinFolio.Count -gt 0) {
        [System.Windows.Forms.MessageBox]::Show($form, "Aun hay $($sinFolio.Count) documentos sin folio en $mOrig $aOrig. Pulse 'PASO 1: Revisar y Simular' para completarlos.", 'Faltan folios', 'OK', 'Warning') | Out-Null
        return
    }
    $nums = @($invRows | ForEach-Object { [int]$_.FolioNum })
    $maxFolio = ($nums | Measure-Object -Maximum).Maximum
    $startFolio = Get-DesiredStartFolio ($maxFolio + 1)
    $endFolio = $startFolio + $invRows.Count - 1
    $dups = @($nums | Group-Object | Where-Object { $_.Count -gt 1 })

    $porCrear = 0; $yaExisten = 0
    foreach ($gr in $grid.Rows) {
        if ($gr.Cells['Estado'].Value -eq 'YA EXISTE') { $yaExisten++ } else { $porCrear++ }
    }
    if ($porCrear -eq 0) {
        [System.Windows.Forms.MessageBox]::Show($form, "Todos los certificados de $mDest $aDest ($yaExisten) ya existen en sus carpetas.", 'Nada pendiente', 'OK', 'Information') | Out-Null
        return
    }

    $dupWarn = if ($dups.Count -gt 0) {
        "`r`nAVISO: El mes anterior ($mOrig $aOrig) tenia $($dups.Count) folios repetidos. Los nuevos certificados de $mDest $aDest se crearan con folios UNICOS y correlativos."
    } else { '' }

    $msg = "¿Confirma que desea CREAR los certificados de $mDest $aDest?`r`n`r`n" +
           "- Mes origen: $mOrig $aOrig`r`n" +
           "- Mes nuevo: $mDest $aDest (Carpeta $aDest)`r`n" +
           "- Validez: Desde el 01 de $mDest $aDest hasta el 15 de $mHasta $aHasta`r`n" +
           "- Folios nuevos: $(Format-Folio $startFolio) al $(Format-Folio $endFolio)`r`n" +
           "- Por crear: $porCrear  (Ya existen intactos: $yaExisten)$dupWarn"
    $ans = [System.Windows.Forms.MessageBox]::Show($form, $msg, "Confirmar Creacion de $mDest $aDest", 'YesNo', 'Question')
    if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    Set-AllButtonsEnabled $false
    $totalDocs = $grid.Rows.Count
    $prog.Minimum = 0; $prog.Maximum = $totalDocs; $prog.Value = 0
    $swGen = [System.Diagnostics.Stopwatch]::StartNew()

    try {
        Set-BusyBanner "Iniciando Microsoft Word para crear $mDest $aDest (0 de $totalDocs)... Por favor espere..." 0 $totalDocs

        $cbGen = {
            param($idx, $tot, $rel)
            $pct = [int](($idx / [double]$tot) * 100)
            $shortName = Split-Path $rel -Leaf
            $elap = $swGen.Elapsed.ToString('mm\:ss')
            Set-BusyBanner "Creando y verificando $idx de $tot ($pct%) [$elap]: $shortName" $idx $tot
            if ($idx -ge 1 -and $idx -le $grid.Rows.Count) {
                $grid.Rows[$idx - 1].Cells['Estado'].Value = 'PROCESANDO...'
                $grid.FirstDisplayedScrollingRowIndex = [Math]::Max(0, $idx - 5)
            }
        }
        & (Join-Path $tools 'generar-mes.ps1') `
            -Origen $mOrig -OrigenAnio $aOrig `
            -Destino $mDest -DestinoAnio $aDest `
            -HastaMes $mHasta -HastaAnio $aHasta `
            -FolioInicial $startFolio `
            -Raiz $script:raiz `
            -PermitirDuplicadosOrigen `
            -OnProgress $cbGen | Out-Null

        $swGen.Stop()
        $duracionStr = Format-Duration $swGen.Elapsed

        $logPath = Join-Path $tools ("log-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)
        $creadosNuevos = 0; $saltados = 0; $erroresList = @()
        if (Test-Path -LiteralPath $logPath) {
            $lrows = @(Import-Csv -LiteralPath $logPath | Where-Object { $_.DestPath -and $_.DestPath.StartsWith($script:raiz, [System.StringComparison]::OrdinalIgnoreCase) })
            $creadosNuevos = @($lrows | Where-Object { $_.Status -eq 'CREATED-OK' }).Count
            $saltados = @($lrows | Where-Object { $_.Status -eq 'SKIP-ya-existe' }).Count
            $erroresList = @($lrows | Where-Object { $_.Status -eq 'ERROR' })

            # Solo guardamos inventario rapido si TODOS se crearon nuevos sin errores ni archivos previos desconocidos
            $newInvPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)
            if ($erroresList.Count -eq 0 -and $saltados -eq 0 -and $creadosNuevos -eq $totalDocs) {
                $newInvRows = @()
                foreach ($lr in $lrows) {
                    $newRel = $lr.DestPath.Substring($script:raiz.Length)
                    $newInvRows += [pscustomobject]@{
                        Path = $lr.DestPath
                        Rel = $newRel
                        FileName = $lr.Dest
                        FolioRaw = $lr.NewFolio
                        FolioNum = ($lr.NewFolio -replace '\.', '')
                        Desde = "Desde el 01 de $mDest $aDest"
                        Hasta = "Hasta el 15 de $mHasta $aHasta"
                        MesLabel = "$mDest / $aDest"
                        Error = ''
                    }
                }
                $newInvRows | Export-Csv -LiteralPath $newInvPath -NoTypeInformation -Encoding UTF8
            } elseif (Test-Path -LiteralPath $newInvPath) {
                Remove-Item -LiteralPath $newInvPath -Force -ErrorAction SilentlyContinue
            }
        }

        $prog.Value = $totalDocs
        Load-SimulationGrid $false $false

        if ($erroresList.Count -gt 0) {
            $detalle = ($erroresList | Select-Object -First 6 | ForEach-Object { "- $(Split-Path $_.Rel -Leaf): $($_.Notes)" }) -join "`r`n"
            Set-IdleBanner "Terminado con $($erroresList.Count) errores en $duracionStr. Creados: $creadosNuevos | Ya existian: $saltados."
            [System.Windows.Forms.MessageBox]::Show(
                $form,
                "Proceso finalizado con observaciones:`r`n`r`n- Creados correctamente: $creadosNuevos`r`n- Ya existian (intactos): $saltados`r`n- Errores: $($erroresList.Count)`r`n- Tiempo total (generacion y verificacion): $duracionStr`r`n`r`nDetalle de errores (marcados en rojo en la tabla):`r`n$detalle",
                'Finalizado con errores', 'OK', 'Warning'
            ) | Out-Null
        } else {
            Set-IdleBanner "¡Proceso terminado en $duracionStr! Creados: $creadosNuevos | Ya existian: $saltados | Errores: 0."
            [System.Windows.Forms.MessageBox]::Show(
                $form,
                "¡Listo!`r`n`r`nCertificados de $mDest $aDest completados y verificados.`r`n- Creados nuevos: $creadosNuevos`r`n- Ya existian (intactos): $saltados`r`n- Errores: 0`r`n- Tiempo total (generacion y verificacion): $duracionStr",
                'Proceso Completado', 'OK', 'Information'
            ) | Out-Null
        }
    } catch {
        Set-IdleBanner "Error durante el proceso: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show($form, "Ocurrio un error:`r`n`r`n$($_.Exception.Message)", 'Error', 'OK', 'Error') | Out-Null
    } finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        Set-AllButtonsEnabled $true
    }
})

$btnCarpeta.Add_Click({
    if ($script:raiz -and (Test-Path -LiteralPath $script:raiz)) {
        Start-Process explorer.exe -ArgumentList "`"$script:raiz`""
    } else {
        [System.Windows.Forms.MessageBox]::Show($form, 'No hay ninguna carpeta seleccionada todavia.', 'Aviso', 'OK', 'Information') | Out-Null
    }
})

$btnNuevaEmp.Add_Click({
    $mOrig = [string]$cmbMes.SelectedItem
    $aOrig = [int]$numAnio.Value
    $res = Show-NewCompanyOrBranchDialog $mOrig $aOrig
    if ($res) {
        Load-SimulationGrid $false $true
        Set-IdleBanner "Agregado: $($res.Rel) con folio $($res.FolioAsignado). Total ahora: $($res.TotalEnInventario) certificados."
        [System.Windows.Forms.MessageBox]::Show(
            $form,
            "¡Empresa / Sucursal creada con exito!`r`n`r`n" +
            "- Carpeta: $($res.CarpetaCreada)`r`n" +
            "- Certificado inicial: $($res.ArchivoCreado)`r`n" +
            "- Folio asignado en $mOrig ${aOrig}: $($res.FolioAsignado)`r`n" +
            "- Total de certificados en la secuencia: $($res.TotalEnInventario)`r`n`r`n" +
            "Ya quedo incluida automaticamente para las proximas generaciones mensuales.",
            'Creado con exito', 'OK', 'Information'
        ) | Out-Null
    }
})

$btnDeshacer.Add_Click({
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) { return }
    $mOrig = [string]$cmbMes.SelectedItem
    $aOrig = [int]$numAnio.Value
    $next1 = Get-NextMonth $mOrig $aOrig
    $mDest = $next1.Mes; $aDest = $next1.Anio

    $logPath = Join-Path $tools ("log-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)
    if (-not (Test-Path -LiteralPath $logPath)) {
        [System.Windows.Forms.MessageBox]::Show($form, "No hay registro de certificados creados para $mDest $aDest.", 'Nada que deshacer', 'OK', 'Information') | Out-Null
        return
    }
    $logRows = @(Import-Csv -LiteralPath $logPath)
    $toDelete = @($logRows | Where-Object {
        $_.Status -match '^CREATED' -and
        $_.DestPath -and
        $_.DestPath.StartsWith($script:raiz, [System.StringComparison]::OrdinalIgnoreCase) -and
        (Test-Path -LiteralPath $_.DestPath)
    })
    if ($toDelete.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show($form, "No se encontraron archivos creados de $mDest $aDest en esta carpeta para borrar.", 'Nada que deshacer', 'OK', 'Information') | Out-Null
        return
    }

    if (Confirm-DoubleVerification $mDest $aDest $toDelete.Count) {
        $borrados = 0
        foreach ($item in $toDelete) {
            if (Test-Path -LiteralPath $item.DestPath) {
                Remove-Item -LiteralPath $item.DestPath -Force
                $borrados++
            }
        }
        Remove-Item -LiteralPath $logPath -Force -ErrorAction SilentlyContinue
        $invDest = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)
        Remove-Item -LiteralPath $invDest -Force -ErrorAction SilentlyContinue

        Load-SimulationGrid $false $false
        Set-IdleBanner "Se deshizo el mes $mDest $aDest ($borrados archivos eliminados)."
        [System.Windows.Forms.MessageBox]::Show($form, "Se eliminaron correctamente los $borrados certificados de $mDest $aDest.", 'Deshacer completado', 'OK', 'Information') | Out-Null
    }
})

# ==================== ACTUALIZACIONES (MODO A - GITHUB RELEASES) ====================
function Show-UpdateBanner($updInfo) {
    if (-not $updInfo -or -not $updInfo.Disponible) { return }
    $script:pendingUpdate = $updInfo
    $lblUpdateBanner.Text = "Nueva version disponible: $($updInfo.VersionRemota) (actual: $($updInfo.VersionLocal)) - Hay mejoras listas para instalar."
    $pnlUpdateBanner.Visible = $true
}

function Start-BackgroundUpdateCheck([bool]$manual = $false) {
    if (-not (Test-Path -LiteralPath $actualizadorScript)) { return }
    if ($manual) { $btnCheckUpdate.Text = 'Buscando...'; $btnCheckUpdate.Enabled = $false }

    $ps = [powershell]::Create()
    [void]$ps.AddScript({
        param($scriptPath)
        & $scriptPath -Accion Comprobar -Canal 'main' -TimeoutSec 6
    }).AddArgument($actualizadorScript)
    $handle = $ps.BeginInvoke()

    $tmr = New-Object System.Windows.Forms.Timer
    $tmr.Interval = 350
    $tmr.Tag = @{ PS = $ps; Handle = $handle; Manual = $manual }
    $tmr.Add_Tick({
        param($s, $e)
        $st = $s.Tag
        if (-not $st.Handle.IsCompleted) { return }
        $s.Stop(); $s.Dispose()
        $res = $null
        try {
            $out = $st.PS.EndInvoke($st.Handle)
            if ($out -and $out.Count -gt 0) { $res = $out[$out.Count - 1] }
        } catch {} finally { $st.PS.Dispose() }

        if ($st.Manual) {
            $btnCheckUpdate.Text = 'Buscar actualizaciones'
            $btnCheckUpdate.Enabled = $true
        }
        if ($res -and $res.Disponible) {
            Show-UpdateBanner $res
        } elseif ($st.Manual) {
            if ($res -and $res.Error) {
                [System.Windows.Forms.MessageBox]::Show($form, "No se pudo consultar actualizaciones en GitHub:`r`n$($res.Error)", 'Actualizaciones', 'OK', 'Warning') | Out-Null
            } else {
                $verLoc = if ($res) { $res.VersionLocal } else { 'actual' }
                [System.Windows.Forms.MessageBox]::Show($form, "Su aplicacion ya esta actualizada ($verLoc).", 'Sin actualizaciones', 'OK', 'Information') | Out-Null
            }
        }
    })
    $tmr.Start()
}

$btnCheckUpdate.Add_Click({ Start-BackgroundUpdateCheck $true })
$btnDismissUpdate.Add_Click({ $pnlUpdateBanner.Visible = $false })
$btnViewUpdate.Add_Click({
    $url = if ($script:pendingUpdate -and $script:pendingUpdate.HtmlUrl) { $script:pendingUpdate.HtmlUrl } else { 'https://github.com/T0G0D-ED/script-certificados/releases/latest' }
    Start-Process $url
})
$btnDoUpdate.Add_Click({
    if (-not $script:pendingUpdate) { return }
    $u = $script:pendingUpdate
    $ans = [System.Windows.Forms.MessageBox]::Show(
        $form,
        "¿Desea actualizar a la version $($u.VersionRemota)?`r`n`r`nSus certificados y carpetas NO se modificaran.`r`nLa aplicacion se reiniciara automaticamente al terminar.",
        'Actualizar Aplicacion',
        'YesNo',
        'Question'
    )
    if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    $btnDoUpdate.Enabled = $false; $btnDoUpdate.Text = 'Actualizando...'
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    [System.Windows.Forms.Application]::DoEvents()
    try {
        $r = & $actualizadorScript -Accion Aplicar -Canal 'main'
        if ($r.Actualizado) {
            [System.Windows.Forms.MessageBox]::Show($form, "$($r.Mensaje)`r`nLa aplicacion se reiniciara ahora.", 'Actualizacion Completada', 'OK', 'Information') | Out-Null
            $psExe = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
            Start-Process -FilePath $psExe -ArgumentList "-Sta -NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`"" -WorkingDirectory $proj
            $form.Close()
        } else {
            $pnlUpdateBanner.Visible = $false
            [System.Windows.Forms.MessageBox]::Show($form, $r.Mensaje, 'Actualizaciones', 'OK', 'Information') | Out-Null
        }
    } catch {
        [System.Windows.Forms.MessageBox]::Show($form, "No se pudo completar la actualizacion:`r`n`r`n$($_.Exception.Message)", 'Error al Actualizar', 'OK', 'Error') | Out-Null
    } finally {
        $btnDoUpdate.Enabled = $true; $btnDoUpdate.Text = 'Actualizar ahora'
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
})

# Inicializacion segura al mostrarse la ventana (sin disparos falsos de eventos)
$form.Add_Shown({
    try {
        $consolePtr = [Console.Win32]::GetConsoleWindow()
        if ($consolePtr -ne [IntPtr]::Zero) { [void][Console.Win32]::ShowWindow($consolePtr, 0) }
    } catch {}
    $form.WindowState = [System.Windows.Forms.FormWindowState]::Normal
    $form.TopMost = $true
    $form.Activate()
    $form.TopMost = $false
    [System.Windows.Forms.Application]::DoEvents()

    Start-BackgroundUpdateCheck $false

    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) {
        [System.Windows.Forms.MessageBox]::Show(
            $form,
            "Bienvenido al Generador de Certificados.`r`n`r`nPor favor seleccione en la siguiente ventana la carpeta donde tiene guardados sus certificados.",
            'Seleccionar Carpeta de Certificados', 'OK', 'Information'
        ) | Out-Null
        $sel = Select-CertificatesFolder $proj
        if ($sel) {
            $script:raiz = $sel
        } else {
            $script:suppressEvents = $false
            Set-IdleBanner "Sin carpeta seleccionada. Pulse 'Cambiar carpeta...' arriba a la derecha para elegir sus certificados."
            return
        }
    }

    Select-DetectedMonthAndLoad $true
    $script:suppressEvents = $false
})

[void]$form.ShowDialog()
