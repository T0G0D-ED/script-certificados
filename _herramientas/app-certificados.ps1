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
$myCfgPath = Join-Path $tools 'mi-config.json'
$respaldoScript = Join-Path $tools 'respaldo-drive-correo.ps1'
$actualizadorScript = Join-Path $tools 'actualizador.ps1'

$meses = @('ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE')
$script:raiz = ''
$script:suppressEvents = $true
$script:allGridItems = @()
$script:lastTimeText = 'Sin ejecutar'
$script:darkMode = $false
$script:currentView = 'Certificados'
$script:pendingUpdate = $null

function Get-UiConfig() {
    $def = [ordered]@{
        DriveFolderId = '1q9ntLBVal9W9IBVFAgoF66fr4AbVombK'
        DriveFolderUrl = 'https://drive.google.com/drive/folders/1q9ntLBVal9W9IBVFAgoF66fr4AbVombK'
        GmailFrom = 'parra2002@gmail.com'
        EmailPapa = 'fumiclean@gmail.com'
        EmailPrueba = 'parra2002@gmail.com'
        GmailAppPasswordDpapi = ''
        Theme = 'Light'
    }
    if (Test-Path -LiteralPath $myCfgPath) {
        try {
            $loaded = Get-Content -Raw -LiteralPath $myCfgPath | ConvertFrom-Json
            foreach ($k in @($def.Keys)) {
                if ($null -ne $loaded.$k -and "$($loaded.$k)" -ne '') { $def[$k] = $loaded.$k }
            }
        } catch {}
    }
    return [pscustomobject]$def
}

function Save-UiTheme([bool]$isDark) {
    $cfg = Get-UiConfig
    $cfg.Theme = if ($isDark) { 'Dark' } else { 'Light' }
    [System.IO.File]::WriteAllText($myCfgPath, ($cfg | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($false)))
}

$initCfg = Get-UiConfig
$script:darkMode = ($initCfg.Theme -eq 'Dark')

if (Test-Path -LiteralPath $configFile) {
    $saved = (Get-Content -LiteralPath $configFile -TotalCount 1 -ErrorAction SilentlyContinue)
    if ($saved) { $saved = $saved.Trim() }
    if ($saved -and (Test-Path -LiteralPath $saved)) { $script:raiz = $saved.TrimEnd('\') }
}
if (-not $script:raiz) {
    $cand = Get-ChildItem -LiteralPath $proj -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^CERTIFICADOS' } | Select-Object -First 1
    if ($cand) { $script:raiz = $cand.FullName.TrimEnd('\') }
}

function Format-Folio([int]$n) {
    $s = $n.ToString()
    if ($s.Length -le 3) { return $s }
    return $s.Insert($s.Length - 3, '.')
}

function Format-Duration([TimeSpan]$ts) {
    $totalSec = [int][Math]::Round($ts.TotalSeconds)
    if ($totalSec -lt 60) { return "$totalSec seg" }
    $mins = [int][Math]::Floor($totalSec / 60)
    $secs = $totalSec % 60
    return "$mins min $secs seg"
}

function Get-NextMonth([string]$mes, [int]$anio) {
    $idx = [array]::IndexOf($meses, $mes.ToUpperInvariant())
    if ($idx -lt 0) { $idx = 0 }
    if ($idx -eq 11) { return @{ Mes = 'ENERO'; Anio = ($anio + 1) } }
    return @{ Mes = $meses[$idx + 1]; Anio = $anio }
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
        if ($n -match "$origAnio") { $n = $n.Replace("$origAnio", "$destAnio") }
        elseif ($n -match "$($origAnio - 1)") { $n = $n.Replace("$($origAnio - 1)", "$destAnio") }
    }
    return $n
}

function Get-MonthFilesOnDisk([string]$mes, [int]$anio) {
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) { return @() }
    $mUp = $mes.ToUpperInvariant()
    return @(Get-ChildItem -LiteralPath $script:raiz -Recurse -File -ErrorAction SilentlyContinue | Where-Object {
        $_.Directory.Name -eq "$anio" -and $_.Extension -match '^\.docx?$' -and $_.Name -notmatch '^~' -and (Get-MonthFromName $_.Name) -eq $mUp
    })
}

function Find-LatestBaseMonth() {
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) { return @{ Mes = 'NOVIEMBRE'; Anio = 2026; Count = 0 } }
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
            if ($cnt -ge 50) { return @{ Mes = $mName; Anio = $y; Count = $cnt } }
            if ($cnt -gt 0 -and -not $fallback) { $fallback = @{ Mes = $mName; Anio = $y; Count = $cnt } }
        }
    }
    if ($fallback) { return $fallback }
    return @{ Mes = 'NOVIEMBRE'; Anio = 2026; Count = 0 }
}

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

function Resolve-RealCertificatesRoot([string]$candidatePath) {
    if (-not $candidatePath -or -not (Test-Path -LiteralPath $candidatePath)) { return $candidatePath }
    $cur = $candidatePath.TrimEnd('\')
    $directDirs = @(Get-ChildItem -LiteralPath $cur -Directory -ErrorAction SilentlyContinue)
    if ($directDirs.Count -eq 0 -or $directDirs.Count -gt 12) { return $cur }

    # Detectar si el usuario selecciono una carpeta padre (ej. CERTIFICADOS 2026) que contiene 1 o mas copias de carpetas de certificados
    $roots = @()
    foreach ($d in $directDirs) {
        $subDirs = @(Get-ChildItem -LiteralPath $d.FullName -Directory -ErrorAction SilentlyContinue)
        $hasDirectYear = @($subDirs | Where-Object { $_.Name -match '^\d{4}$' }).Count -gt 0
        if (-not $hasDirectYear -and ($d.Name -match '(?i)CERTIFICADOS' -or $subDirs.Count -ge 15)) {
            $yearCnt = @(Get-ChildItem -LiteralPath $d.FullName -Recurse -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^\d{4}$' }).Count
            if ($yearCnt -gt 0) {
                $roots += [pscustomobject]@{ Name = $d.Name; FullName = $d.FullName; Empresas = $subDirs.Count }
            }
        }
    }
    if ($roots.Count -eq 0) { return $cur }
    if ($roots.Count -eq 1) {
        return (Resolve-RealCertificatesRoot $roots[0].FullName)
    }

    # Multiples carpetas de certificados dentro de la misma carpeta padre -> pedir al usuario elegir cual usar para no duplicar (ej. 150 en vez de 75)
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Elegir Carpeta de Certificados (Evitar Duplicados)'
    $dlg.Size = New-Object System.Drawing.Size(600, 340); $dlg.StartPosition = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'; $dlg.MaximizeBox = $false; $dlg.MinimizeBox = $false
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 10.5)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "La carpeta seleccionada ('$(Split-Path $cur -Leaf)') contiene $($roots.Count) carpetas de certificados distintas.`r`nSi se abre la carpeta padre, los certificados se contarian duplicados.`r`n`r`nSeleccione cual de estas carpetas desea abrir:"
    $lbl.Location = New-Object System.Drawing.Point(18, 16); $lbl.Size = New-Object System.Drawing.Size(550, 82)
    $dlg.Controls.Add($lbl)

    $lst = New-Object System.Windows.Forms.ListBox
    $lst.Font = New-Object System.Drawing.Font('Segoe UI', 11.5, [System.Drawing.FontStyle]::Bold)
    $lst.Location = New-Object System.Drawing.Point(18, 106); $lst.Size = New-Object System.Drawing.Size(548, 125)
    foreach ($rt in $roots) { [void]$lst.Items.Add("$($rt.Name)  ($($rt.Empresas) carpetas de empresas)") }
    $lst.SelectedIndex = 0
    $dlg.Controls.Add($lst)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = 'Usar carpeta seleccionada'
    $btnOk.BackColor = [System.Drawing.Color]::FromArgb(22, 163, 74); $btnOk.ForeColor = [System.Drawing.Color]::White
    $btnOk.FlatStyle = 'Flat'; $btnOk.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $btnOk.Location = New-Object System.Drawing.Point(18, 244); $btnOk.Size = New-Object System.Drawing.Size(270, 42)
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.Controls.Add($btnOk); $dlg.AcceptButton = $btnOk

    $lst.Add_DoubleClick({ if ($lst.SelectedIndex -ge 0) { $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK; $dlg.Close() } })

    if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK -and $lst.SelectedIndex -ge 0) {
        return (Resolve-RealCertificatesRoot $roots[$lst.SelectedIndex].FullName)
    }
    return (Resolve-RealCertificatesRoot $roots[0].FullName)
}

function Select-CertificatesFolder([string]$initialDir = '') {
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = 'Seleccione la carpeta principal donde estan las empresas y sus certificados'
    $fbd.ShowNewFolderButton = $false
    if ($initialDir -and (Test-Path -LiteralPath $initialDir)) { $fbd.SelectedPath = $initialDir }
    if ($fbd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        $sel = Resolve-RealCertificatesRoot ($fbd.SelectedPath.TrimEnd('\'))
        [IO.File]::WriteAllText($configFile, $sel, (New-Object Text.UTF8Encoding($false)))
        return $sel
    }
    return ''
}

function Request-ManualFolio([string]$relPath, [string]$fileName) {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Ingresar Folio Manualmente'
    $dlg.Size = New-Object System.Drawing.Size(640, 295)
    $dlg.StartPosition = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox = $false; $dlg.MinimizeBox = $false
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 11)

    $lbl1 = New-Object System.Windows.Forms.Label
    $lbl1.Text = "No se pudo detectar automaticamente el folio en:`r`n$relPath"
    $lbl1.Location = New-Object System.Drawing.Point(20, 20); $lbl1.Size = New-Object System.Drawing.Size(590, 68)
    $dlg.Controls.Add($lbl1)

    $lbl2 = New-Object System.Windows.Forms.Label
    $lbl2.Text = 'Escriba el numero de folio (ej. 37.850):'
    $lbl2.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $lbl2.Location = New-Object System.Drawing.Point(20, 96); $lbl2.Size = New-Object System.Drawing.Size(580, 28)
    $dlg.Controls.Add($lbl2)

    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Font = New-Object System.Drawing.Font('Segoe UI', 15, [System.Drawing.FontStyle]::Bold)
    $txt.Location = New-Object System.Drawing.Point(20, 130); $txt.Size = New-Object System.Drawing.Size(250, 38)
    $dlg.Controls.Add($txt)

    $btnOpen = New-Object System.Windows.Forms.Button
    $btnOpen.Text = 'Abrir documento en Word'
    $btnOpen.Location = New-Object System.Drawing.Point(290, 130); $btnOpen.Size = New-Object System.Drawing.Size(300, 38)
    $btnOpen.Add_Click({
        $full = Join-Path $script:raiz $relPath.TrimStart('\')
        if (Test-Path -LiteralPath $full) { Start-Process -FilePath $full }
    })
    $dlg.Controls.Add($btnOpen)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = 'Guardar Folio'
    $btnOk.BackColor = [System.Drawing.Color]::FromArgb(22, 163, 74); $btnOk.ForeColor = [System.Drawing.Color]::White
    $btnOk.FlatStyle = 'Flat'; $btnOk.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $btnOk.Location = New-Object System.Drawing.Point(20, 192); $btnOk.Size = New-Object System.Drawing.Size(250, 44)
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.Controls.Add($btnOk); $dlg.AcceptButton = $btnOk

    if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) { return $txt.Text.Trim() }
    return ''
}

function Confirm-DoubleVerification([string]$mesDest, [int]$anioDest, [int]$cantidad) {
    $msg1 = "ATENCION - PASO 1 DE 2:`r`n`r`n" +
            "Esta a punto de BORRAR los $cantidad certificados generados de $mesDest $anioDest.`r`n" +
            "(Los meses anteriores NO se tocaran).`r`n`r`n¿Desea continuar?"
    $r1 = [System.Windows.Forms.MessageBox]::Show($form, $msg1, "Verificacion 1 de 2 - Deshacer $mesDest $anioDest", 'YesNo', 'Warning', 'Button2')
    if ($r1 -ne [System.Windows.Forms.DialogResult]::Yes) { return $false }

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Verificacion Final (2 de 2) - Borrar $mesDest $anioDest"
    $dlg.Size = New-Object System.Drawing.Size(560, 290); $dlg.StartPosition = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'; $dlg.MaximizeBox = $false; $dlg.MinimizeBox = $false
    $dlg.BackColor = [System.Drawing.Color]::FromArgb(255, 245, 245)
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 11)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "PASO 2 DE 2:`r`nEscriba BORRAR para confirmar la eliminacion de los $cantidad certificados de $mesDest ${anioDest}:"
    $lbl.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $lbl.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $lbl.Location = New-Object System.Drawing.Point(20, 20); $lbl.Size = New-Object System.Drawing.Size(510, 72)
    $dlg.Controls.Add($lbl)

    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Font = New-Object System.Drawing.Font('Segoe UI', 16, [System.Drawing.FontStyle]::Bold)
    $txt.Location = New-Object System.Drawing.Point(20, 102); $txt.Size = New-Object System.Drawing.Size(250, 42)
    $dlg.Controls.Add($txt)

    $btnConfirm = New-Object System.Windows.Forms.Button
    $btnConfirm.Text = 'CONFIRMAR BORRADO'; $btnConfirm.BackColor = [System.Drawing.Color]::FromArgb(220, 38, 38)
    $btnConfirm.ForeColor = [System.Drawing.Color]::White; $btnConfirm.FlatStyle = 'Flat'
    $btnConfirm.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $btnConfirm.Location = New-Object System.Drawing.Point(20, 175); $btnConfirm.Size = New-Object System.Drawing.Size(250, 46)
    $btnConfirm.Enabled = $false; $dlg.Controls.Add($btnConfirm)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'Cancelar'; $btnCancel.Location = New-Object System.Drawing.Point(290, 175)
    $btnCancel.Size = New-Object System.Drawing.Size(235, 46); $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.Controls.Add($btnCancel)

    $txt.Add_TextChanged({ $btnConfirm.Enabled = ($txt.Text.Trim().ToUpperInvariant() -eq 'BORRAR') })
    $btnConfirm.Add_Click({
        if ($txt.Text.Trim().ToUpperInvariant() -eq 'BORRAR') { $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK; $dlg.Close() }
    })
    return ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK)
}

function Show-GoogleCloudGuideDialog() {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Guia Rapida: Conexion Segura OAuth 2.0 (Google Cloud)'
    $dlg.Size = New-Object System.Drawing.Size(680, 470); $dlg.StartPosition = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'; $dlg.MaximizeBox = $false; $dlg.MinimizeBox = $false
    $dlg.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 10.5)

    $lblH = New-Object System.Windows.Forms.Label
    $lblH.Text = 'Configuracion unica (3 minutos, gratis, sin tarjeta y sin Contrasenas de Aplicacion)'
    $lblH.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $lblH.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
    $lblH.Location = New-Object System.Drawing.Point(20, 16); $lblH.Size = New-Object System.Drawing.Size(630, 28)
    $dlg.Controls.Add($lblH)

    $txtSteps = New-Object System.Windows.Forms.TextBox
    $txtSteps.Multiline = $true; $txtSteps.ReadOnly = $true; $txtSteps.ScrollBars = 'Vertical'
    $txtSteps.BackColor = [System.Drawing.Color]::White; $txtSteps.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $txtSteps.Location = New-Object System.Drawing.Point(20, 52); $txtSteps.Size = New-Object System.Drawing.Size(624, 308)
    $txtSteps.Text = @"
Por seguridad moderna (minimo privilegio), esta app usa OAuth 2.0 + PKCE con SOLO 2 permisos:
  * drive.file  -> Solo puede subir y compartir sus propios .ZIP (NO puede ver ni borrar otros archivos de tu Drive).
  * gmail.send  -> Solo puede enviar correos (NO puede leer tu bandeja de entrada ni borrar mensajes).

PASOS EN GOOGLE CLOUD CONSOLE (solo la primera vez):

1. Abre Google Cloud Console y crea un proyecto nuevo (ej. "Certificados-Maxi").
2. En "APIs y servicios -> Biblioteca", habilita estas 2 APIs:
   - Google Drive API
   - Gmail API
3. En "Google Auth Platform -> Publico" (o Pantalla de consentimiento OAuth):
   - Tipo: Externo (en modo Prueba, NO hace falta publicar ni verificar).
   - En "Usuarios de prueba", agrega tu correo: parra2002@gmail.com
4. En "Clientes" (o Credenciales -> Crear credenciales -> ID de cliente de OAuth):
   - Tipo de aplicacion: "App de escritorio" (Desktop app).
   - Nombre: "Generador Certificados Maxi".
   - Haz clic en DESCARGAR JSON (client_secret_....json).
5. Vuelve aqui y pulsa "Cargar client_secret.json" -> luego "Conectar Google (OAuth 2.0)".

Nota: El archivo JSON y tus tokens se guardan CIFRADOS con Windows DPAPI solo en este PC y nunca se suben a GitHub.
"@
    $dlg.Controls.Add($txtSteps)

    $btnOpenConsole = New-Object System.Windows.Forms.Button
    $btnOpenConsole.Text = 'Abrir Google Cloud Console ->'
    $btnOpenConsole.BackColor = [System.Drawing.Color]::FromArgb(37, 99, 235); $btnOpenConsole.ForeColor = [System.Drawing.Color]::White
    $btnOpenConsole.FlatStyle = 'Flat'; $btnOpenConsole.Font = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $btnOpenConsole.Location = New-Object System.Drawing.Point(20, 374); $btnOpenConsole.Size = New-Object System.Drawing.Size(270, 42)
    $btnOpenConsole.Add_Click({ Start-Process 'https://console.cloud.google.com/apis/credentials' })
    $dlg.Controls.Add($btnOpenConsole)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = 'Entendido'; $btnClose.Location = New-Object System.Drawing.Point(484, 374)
    $btnClose.Size = New-Object System.Drawing.Size(160, 42); $btnClose.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.Controls.Add($btnClose)

    [void]$dlg.ShowDialog($form)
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
    $dlg.Size = New-Object System.Drawing.Size(740, 630); $dlg.MinimumSize = New-Object System.Drawing.Size(680, 480)
    $dlg.StartPosition = 'CenterParent'; $dlg.AutoScroll = $true
    $dlg.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252); $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 11)

    $lblHeader = New-Object System.Windows.Forms.Label
    $lblHeader.Text = "Crear carpeta y certificado inicial en $mesOrig $anioOrig"
    $lblHeader.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
    $lblHeader.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
    $lblHeader.Location = New-Object System.Drawing.Point(22, 16); $lblHeader.Size = New-Object System.Drawing.Size(660, 30)
    $dlg.Controls.Add($lblHeader)

    $rbEmpresa = New-Object System.Windows.Forms.RadioButton
    $rbEmpresa.Text = 'Crear EMPRESA NUEVA'; $rbEmpresa.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $rbEmpresa.Location = New-Object System.Drawing.Point(24, 56); $rbEmpresa.Size = New-Object System.Drawing.Size(260, 28); $rbEmpresa.Checked = $true
    $dlg.Controls.Add($rbEmpresa)

    $rbSucursal = New-Object System.Windows.Forms.RadioButton
    $rbSucursal.Text = 'Agregar SUCURSAL a empresa existente'; $rbSucursal.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $rbSucursal.Location = New-Object System.Drawing.Point(300, 56); $rbSucursal.Size = New-Object System.Drawing.Size(370, 28)
    $dlg.Controls.Add($rbSucursal)

    $lblEmp = New-Object System.Windows.Forms.Label; $lblEmp.Text = "Carpeta nueva empresa (ej: $nextNum MI EMPRESA):"
    $lblEmp.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $lblEmp.Location = New-Object System.Drawing.Point(22, 98); $lblEmp.Size = New-Object System.Drawing.Size(650, 24); $dlg.Controls.Add($lblEmp)

    $txtNuevaEmp = New-Object System.Windows.Forms.TextBox; $txtNuevaEmp.Text = "$nextNum "
    $txtNuevaEmp.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $txtNuevaEmp.Location = New-Object System.Drawing.Point(22, 124); $txtNuevaEmp.Size = New-Object System.Drawing.Size(650, 32); $dlg.Controls.Add($txtNuevaEmp)

    $cmbEmpExistente = New-Object System.Windows.Forms.ComboBox; $cmbEmpExistente.DropDownStyle = 'DropDownList'
    $cmbEmpExistente.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $cmbEmpExistente.Location = New-Object System.Drawing.Point(22, 124); $cmbEmpExistente.Size = New-Object System.Drawing.Size(650, 32); $cmbEmpExistente.Visible = $false
    Get-ChildItem -LiteralPath $script:raiz -Directory -ErrorAction SilentlyContinue | Sort-Object Name | ForEach-Object { [void]$cmbEmpExistente.Items.Add($_.Name) }
    if ($cmbEmpExistente.Items.Count -gt 0) { $cmbEmpExistente.SelectedIndex = 0 }
    $dlg.Controls.Add($cmbEmpExistente)

    $lblSuc = New-Object System.Windows.Forms.Label; $lblSuc.Text = 'Nombre de Sucursal (opcional en empresa nueva):'
    $lblSuc.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $lblSuc.Location = New-Object System.Drawing.Point(22, 170); $lblSuc.Size = New-Object System.Drawing.Size(650, 24); $dlg.Controls.Add($lblSuc)
    $txtSucursal = New-Object System.Windows.Forms.TextBox; $txtSucursal.Font = New-Object System.Drawing.Font('Segoe UI', 12)
    $txtSucursal.Location = New-Object System.Drawing.Point(22, 196); $txtSucursal.Size = New-Object System.Drawing.Size(650, 32); $dlg.Controls.Add($txtSucursal)

    $lblInm = New-Object System.Windows.Forms.Label; $lblInm.Text = 'Inmueble Tratado (texto en el certificado):'
    $lblInm.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $lblInm.Location = New-Object System.Drawing.Point(22, 242); $lblInm.Size = New-Object System.Drawing.Size(650, 24); $dlg.Controls.Add($lblInm)
    $txtInmueble = New-Object System.Windows.Forms.TextBox; $txtInmueble.Font = New-Object System.Drawing.Font('Segoe UI', 12)
    $txtInmueble.Location = New-Object System.Drawing.Point(22, 268); $txtInmueble.Size = New-Object System.Drawing.Size(650, 32); $dlg.Controls.Add($txtInmueble)

    $lblDir = New-Object System.Windows.Forms.Label; $lblDir.Text = 'Direccion:'; $lblDir.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $lblDir.Location = New-Object System.Drawing.Point(22, 314); $lblDir.Size = New-Object System.Drawing.Size(410, 24); $dlg.Controls.Add($lblDir)
    $txtDireccion = New-Object System.Windows.Forms.TextBox; $txtDireccion.Font = New-Object System.Drawing.Font('Segoe UI', 12)
    $txtDireccion.Location = New-Object System.Drawing.Point(22, 340); $txtDireccion.Size = New-Object System.Drawing.Size(410, 32); $dlg.Controls.Add($txtDireccion)

    $lblCom = New-Object System.Windows.Forms.Label; $lblCom.Text = 'Comuna:'; $lblCom.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $lblCom.Location = New-Object System.Drawing.Point(448, 314); $lblCom.Size = New-Object System.Drawing.Size(224, 24); $dlg.Controls.Add($lblCom)
    $txtComuna = New-Object System.Windows.Forms.TextBox; $txtComuna.Font = New-Object System.Drawing.Font('Segoe UI', 12)
    $txtComuna.Location = New-Object System.Drawing.Point(448, 340); $txtComuna.Size = New-Object System.Drawing.Size(224, 32); $dlg.Controls.Add($txtComuna)

    $lblFolio = New-Object System.Windows.Forms.Label; $lblFolio.Text = "Folio para su certificado de $mesOrig $anioOrig (correlativo sugerido):"
    $lblFolio.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $lblFolio.Location = New-Object System.Drawing.Point(22, 386); $lblFolio.Size = New-Object System.Drawing.Size(650, 24); $dlg.Controls.Add($lblFolio)
    $txtFolio = New-Object System.Windows.Forms.TextBox; $txtFolio.Text = $suggestedFolio; $txtFolio.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
    $txtFolio.Location = New-Object System.Drawing.Point(22, 412); $txtFolio.Size = New-Object System.Drawing.Size(220, 34); $dlg.Controls.Add($txtFolio)

    $chkAbrir = New-Object System.Windows.Forms.CheckBox; $chkAbrir.Text = 'Abrir certificado en Word al terminar'; $chkAbrir.Checked = $true
    $chkAbrir.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $chkAbrir.Location = New-Object System.Drawing.Point(22, 460); $chkAbrir.Size = New-Object System.Drawing.Size(650, 28); $dlg.Controls.Add($chkAbrir)

    $rbEmpresa.Add_CheckedChanged({
        $txtNuevaEmp.Visible = $rbEmpresa.Checked; $cmbEmpExistente.Visible = (-not $rbEmpresa.Checked)
        $lblEmp.Text = if ($rbEmpresa.Checked) { "Carpeta nueva empresa (ej: $nextNum MI EMPRESA):" } else { 'Seleccione la Empresa existente:' }
        $lblSuc.Text = if ($rbEmpresa.Checked) { 'Nombre de Sucursal (opcional en empresa nueva):' } else { 'Nombre de la nueva Sucursal (obligatorio):' }
    })

    $btnCrear = New-Object System.Windows.Forms.Button; $btnCrear.Text = 'CREAR CARPETA Y CERTIFICADO'
    $btnCrear.BackColor = [System.Drawing.Color]::FromArgb(22, 163, 74); $btnCrear.ForeColor = [System.Drawing.Color]::White; $btnCrear.FlatStyle = 'Flat'
    $btnCrear.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $btnCrear.Location = New-Object System.Drawing.Point(22, 505); $btnCrear.Size = New-Object System.Drawing.Size(340, 48); $dlg.Controls.Add($btnCrear)

    $btnCerrar = New-Object System.Windows.Forms.Button; $btnCerrar.Text = 'Cancelar'
    $btnCerrar.Location = New-Object System.Drawing.Point(382, 505); $btnCerrar.Size = New-Object System.Drawing.Size(290, 48)
    $btnCerrar.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $dlg.Controls.Add($btnCerrar)

    $script:createdResult = $null
    $btnCrear.Add_Click({
        $modo = if ($rbEmpresa.Checked) { 'Empresa' } else { 'Sucursal' }
        $empName = if ($rbEmpresa.Checked) { $txtNuevaEmp.Text.Trim().ToUpperInvariant() } else { [string]$cmbEmpExistente.SelectedItem }
        $sucName = $txtSucursal.Text.Trim().ToUpperInvariant()
        if ($modo -eq 'Empresa' -and ($empName -match '^\d+$' -or $empName.Length -lt 3)) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Escriba el nombre de la nueva empresa.', 'Falta nombre', 'OK', 'Warning') | Out-Null; return
        }
        if ($modo -eq 'Sucursal' -and -not $sucName) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Escriba el nombre de la nueva sucursal.', 'Falta sucursal', 'OK', 'Warning') | Out-Null; return
        }
        if ($txtFolio.Text.Trim() -notmatch '^[0-9\.]+$') {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Folio invalido.', 'Error', 'OK', 'Warning') | Out-Null; return
        }
        $inmText = if ($txtInmueble.Text.Trim()) { $txtInmueble.Text.Trim() } elseif ($sucName) { $sucName } else { ($empName -replace '^\d+[\-\s]*', '').Trim() }
        $dlg.Cursor = [System.Windows.Forms.Cursors]::WaitCursor; $btnCrear.Enabled = $false
        try {
            $script:createdResult = & (Join-Path $tools 'nueva-empresa-sucursal.ps1') `
                -Modo $modo -CarpetaEmpresa $empName -NombreSucursal $sucName -Inmueble $inmText `
                -Direccion $txtDireccion.Text.Trim() -Comuna $txtComuna.Text.Trim() -MesBase $mesOrig -AnioBase $anioOrig `
                -FolioInicial $txtFolio.Text.Trim() -Raiz $script:raiz -AbrirEnWord:($chkAbrir.Checked)
            $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK; $dlg.Close()
        } catch {
            [System.Windows.Forms.MessageBox]::Show($dlg, "Error: $($_.Exception.Message)", 'Error', 'OK', 'Error') | Out-Null
        } finally {
            $dlg.Cursor = [System.Windows.Forms.Cursors]::Default; $btnCrear.Enabled = $true
        }
    })
    if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) { return $script:createdResult }
    return $null
}

# ==================== VENTANA PRINCIPAL MODERNA ====================
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Generador de Certificados — Edicion Personal (Maxi)'
$form.Size = New-Object System.Drawing.Size(1240, 740)
$form.MinimumSize = New-Object System.Drawing.Size(1020, 620)
$form.StartPosition = 'CenterScreen'
$form.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$icoFile = Join-Path $tools 'icono-maxi.ico'
if (-not (Test-Path -LiteralPath $icoFile)) { $icoFile = Join-Path $tools 'icono-certificados.ico' }
if (Test-Path -LiteralPath $icoFile) { try { $form.Icon = New-Object System.Drawing.Icon($icoFile) } catch {} }

# -------- BARRA LATERAL (SIDEBAR) --------
$sidebar = New-Object System.Windows.Forms.Panel
$sidebar.Dock = 'Left'
$sidebar.Width = 232
$sidebar.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
$form.Controls.Add($sidebar)

$lblBrand = New-Object System.Windows.Forms.Label
$lblBrand.Text = "PARRA & MAURO"
$lblBrand.UseMnemonic = $false
$lblBrand.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
$lblBrand.ForeColor = [System.Drawing.Color]::White
$lblBrand.Location = New-Object System.Drawing.Point(18, 20); $lblBrand.Size = New-Object System.Drawing.Size(196, 28)
$sidebar.Controls.Add($lblBrand)

$lblSubBrand = New-Object System.Windows.Forms.Label
$lblSubBrand.Text = "Edicion Personal · UI v2"
$lblSubBrand.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
$lblSubBrand.ForeColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
$lblSubBrand.Location = New-Object System.Drawing.Point(18, 48); $lblSubBrand.Size = New-Object System.Drawing.Size(196, 22)
$sidebar.Controls.Add($lblSubBrand)

$sepTop = New-Object System.Windows.Forms.Panel
$sepTop.BackColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
$sepTop.Location = New-Object System.Drawing.Point(16, 82); $sepTop.Size = New-Object System.Drawing.Size(200, 1)
$sidebar.Controls.Add($sepTop)

function New-NavButton([string]$text, [int]$y) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = "   $text"
    $b.TextAlign = 'MiddleLeft'
    $b.FlatStyle = 'Flat'
    $b.FlatAppearance.BorderSize = 0
    $b.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $b.ForeColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $b.BackColor = [System.Drawing.Color]::Transparent
    $b.Location = New-Object System.Drawing.Point(12, $y)
    $b.Size = New-Object System.Drawing.Size(208, 46)
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    return $b
}

$btnNavCerts = New-NavButton 'Certificados' 98
$btnNavCloud = New-NavButton 'Drive y Correo' 152
$btnNavEmps  = New-NavButton 'Empresas y Carpetas' 206
$sidebar.Controls.Add($btnNavCerts)
$sidebar.Controls.Add($btnNavCloud)
$sidebar.Controls.Add($btnNavEmps)

# Boton destacado en Sidebar para acceso inmediato al Respaldo
$btnQuickBackup = New-Object System.Windows.Forms.Button
$btnQuickBackup.Text = "Respaldo ZIP -> Drive`r`ny Enviar por Correo"
$btnQuickBackup.FlatStyle = 'Flat'; $btnQuickBackup.FlatAppearance.BorderSize = 0
$btnQuickBackup.BackColor = [System.Drawing.Color]::FromArgb(79, 70, 229)
$btnQuickBackup.ForeColor = [System.Drawing.Color]::White
$btnQuickBackup.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnQuickBackup.Location = New-Object System.Drawing.Point(14, 280)
$btnQuickBackup.Size = New-Object System.Drawing.Size(204, 58)
$btnQuickBackup.Cursor = [System.Windows.Forms.Cursors]::Hand
$sidebar.Controls.Add($btnQuickBackup)

# Controles inferiores del Sidebar
$pnlSideBottom = New-Object System.Windows.Forms.Panel
$pnlSideBottom.Dock = 'Bottom'; $pnlSideBottom.Height = 205
$pnlSideBottom.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
$sidebar.Controls.Add($pnlSideBottom)

$btnSideCarpeta = New-NavButton 'Abrir Carpeta Local' 8
$btnSideCarpeta.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$btnSideCarpeta.Height = 36
$pnlSideBottom.Controls.Add($btnSideCarpeta)

$btnSideCambiar = New-NavButton 'Cambiar Carpeta...' 48
$btnSideCambiar.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$btnSideCambiar.Height = 36
$pnlSideBottom.Controls.Add($btnSideCambiar)

$btnCheckUpdate = New-NavButton 'Buscar actualizaciones' 88
$btnCheckUpdate.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
$btnCheckUpdate.Height = 36
$pnlSideBottom.Controls.Add($btnCheckUpdate)

$btnTheme = New-NavButton 'Tema Oscuro' 128
$btnTheme.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnTheme.Height = 36
$pnlSideBottom.Controls.Add($btnTheme)

$lblSideFolder = New-Object System.Windows.Forms.Label
$lblSideFolder.Text = 'Sin carpeta'
$lblSideFolder.Font = New-Object System.Drawing.Font('Segoe UI', 8.5)
$lblSideFolder.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
$lblSideFolder.Location = New-Object System.Drawing.Point(16, 174); $lblSideFolder.Size = New-Object System.Drawing.Size(200, 20)
$pnlSideBottom.Controls.Add($lblSideFolder)

# -------- CONTENEDOR PRINCIPAL DERECHO --------
$mainContainer = New-Object System.Windows.Forms.Panel
$mainContainer.Dock = 'Fill'
$mainContainer.Padding = New-Object System.Windows.Forms.Padding(18, 12, 18, 14)
$form.Controls.Add($mainContainer)
$mainContainer.BringToFront()

# Banner discreto de actualizaciones (Modo A)
$pnlUpdateBanner = New-Object System.Windows.Forms.Panel
$pnlUpdateBanner.Dock = 'Top'; $pnlUpdateBanner.Height = 44
$pnlUpdateBanner.Padding = New-Object System.Windows.Forms.Padding(12, 6, 8, 6)
$pnlUpdateBanner.Visible = $false
$mainContainer.Controls.Add($pnlUpdateBanner)

$btnDismissUpdate = New-Object System.Windows.Forms.Button
$btnDismissUpdate.Text = 'X'; $btnDismissUpdate.Dock = 'Right'; $btnDismissUpdate.Width = 30
$btnDismissUpdate.FlatStyle = 'Flat'; $btnDismissUpdate.FlatAppearance.BorderSize = 0
$btnDismissUpdate.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$btnDismissUpdate.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlUpdateBanner.Controls.Add($btnDismissUpdate)

$btnViewUpdate = New-Object System.Windows.Forms.Button
$btnViewUpdate.Text = 'Ver cambios'; $btnViewUpdate.Dock = 'Right'; $btnViewUpdate.Width = 104
$btnViewUpdate.FlatStyle = 'Flat'; $btnViewUpdate.FlatAppearance.BorderSize = 1
$btnViewUpdate.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$btnViewUpdate.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlUpdateBanner.Controls.Add($btnViewUpdate)

$btnDoUpdate = New-Object System.Windows.Forms.Button
$btnDoUpdate.Text = 'Actualizar ahora'; $btnDoUpdate.Dock = 'Right'; $btnDoUpdate.Width = 136
$btnDoUpdate.BackColor = [System.Drawing.Color]::FromArgb(22, 163, 74)
$btnDoUpdate.ForeColor = [System.Drawing.Color]::White
$btnDoUpdate.FlatStyle = 'Flat'; $btnDoUpdate.FlatAppearance.BorderSize = 0
$btnDoUpdate.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$btnDoUpdate.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlUpdateBanner.Controls.Add($btnDoUpdate)

$lblUpdateBanner = New-Object System.Windows.Forms.Label
$lblUpdateBanner.Text = 'Nueva actualizacion disponible en GitHub (maxi-personal)'
$lblUpdateBanner.Dock = 'Fill'; $lblUpdateBanner.TextAlign = 'MiddleLeft'
$lblUpdateBanner.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$pnlUpdateBanner.Controls.Add($lblUpdateBanner)

# Host de vistas para que el banner superior nunca se superponga
$viewHost = New-Object System.Windows.Forms.Panel
$viewHost.Dock = 'Fill'
$mainContainer.Controls.Add($viewHost)
$viewHost.BringToFront()

# ==================== VISTA 1: CERTIFICADOS (DASHBOARD) ====================
$viewCerts = New-Object System.Windows.Forms.Panel
$viewCerts.Dock = 'Fill'
$viewHost.Controls.Add($viewCerts)

# Tarjetas KPI (4 tarjetas en una tabla responsiva)
$kpiLayout = New-Object System.Windows.Forms.TableLayoutPanel
$kpiLayout.Dock = 'Top'; $kpiLayout.Height = 96; $kpiLayout.ColumnCount = 4; $kpiLayout.RowCount = 1
for ($c = 0; $c -lt 4; $c++) { [void]$kpiLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 25))) }
$viewCerts.Controls.Add($kpiLayout)

function New-KpiCard([string]$title, [string]$val, [string]$sub, $accentColor) {
    $card = New-Object System.Windows.Forms.Panel
    $card.Dock = 'Fill'; $card.Margin = New-Object System.Windows.Forms.Padding(0, 0, 10, 8)
    $card.BorderStyle = 'FixedSingle'
    $bar = New-Object System.Windows.Forms.Panel
    $bar.Dock = 'Top'; $bar.Height = 4; $bar.BackColor = $accentColor
    $card.Controls.Add($bar)

    $lTitle = New-Object System.Windows.Forms.Label
    $lTitle.Text = $title; $lTitle.Font = New-Object System.Drawing.Font('Segoe UI', 8.5, [System.Drawing.FontStyle]::Bold)
    $lTitle.Location = New-Object System.Drawing.Point(12, 10); $lTitle.Size = New-Object System.Drawing.Size(210, 18)
    $card.Controls.Add($lTitle)

    $lVal = New-Object System.Windows.Forms.Label
    $lVal.Text = $val; $lVal.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
    $lVal.Location = New-Object System.Drawing.Point(12, 29); $lVal.Size = New-Object System.Drawing.Size(220, 28)
    $card.Controls.Add($lVal)

    $lSub = New-Object System.Windows.Forms.Label
    $lSub.Text = $sub; $lSub.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $lSub.Location = New-Object System.Drawing.Point(12, 59); $lSub.Size = New-Object System.Drawing.Size(220, 20)
    $card.Controls.Add($lSub)

    return @{ Card = $card; Title = $lTitle; Val = $lVal; Sub = $lSub }
}

$kpi1 = New-KpiCard 'MES BASE (ORIGEN)' '---' '0 certificados' ([System.Drawing.Color]::FromArgb(37, 99, 235))
$kpi2 = New-KpiCard 'MES A GENERAR' '---' 'Folios: ---' ([System.Drawing.Color]::FromArgb(22, 163, 74))
$kpi3 = New-KpiCard 'ESTADO ACTUAL' '0 / 0' 'Listo para revisar' ([System.Drawing.Color]::FromArgb(217, 119, 6))
$kpi4 = New-KpiCard 'ULTIMO TIEMPO / NUBE' 'Sin ejecutar' 'Drive: ---' ([System.Drawing.Color]::FromArgb(124, 58, 237))
$kpi4.Card.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)

$kpiLayout.Controls.Add($kpi1.Card, 0, 0)
$kpiLayout.Controls.Add($kpi2.Card, 1, 0)
$kpiLayout.Controls.Add($kpi3.Card, 2, 0)
$kpiLayout.Controls.Add($kpi4.Card, 3, 0)

# Barra de Control + Acciones (100% responsiva sin recortes)
$pnlControls = New-Object System.Windows.Forms.Panel
$pnlControls.Dock = 'Top'; $pnlControls.Height = 132; $pnlControls.BorderStyle = 'FixedSingle'
$pnlControls.Margin = New-Object System.Windows.Forms.Padding(0, 4, 0, 8)
$viewCerts.Controls.Add($pnlControls)
$pnlControls.BringToFront()

$lblMesOrig = New-Object System.Windows.Forms.Label
$lblMesOrig.Text = 'Mes origen:'; $lblMesOrig.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblMesOrig.Location = New-Object System.Drawing.Point(14, 14); $lblMesOrig.Size = New-Object System.Drawing.Size(86, 24)
$pnlControls.Controls.Add($lblMesOrig)

$cmbMes = New-Object System.Windows.Forms.ComboBox
$cmbMes.DropDownStyle = 'DropDownList'; $cmbMes.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$cmbMes.Location = New-Object System.Drawing.Point(102, 10); $cmbMes.Size = New-Object System.Drawing.Size(148, 30)
$meses | ForEach-Object { [void]$cmbMes.Items.Add($_) }
$pnlControls.Controls.Add($cmbMes)

$numAnio = New-Object System.Windows.Forms.NumericUpDown
$numAnio.Minimum = 2024; $numAnio.Maximum = 2040; $numAnio.Value = 2026
$numAnio.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$numAnio.Location = New-Object System.Drawing.Point(258, 10); $numAnio.Size = New-Object System.Drawing.Size(76, 30)
$pnlControls.Controls.Add($numAnio)

$lblFolioIni = New-Object System.Windows.Forms.Label
$lblFolioIni.Text = 'Primer folio nuevo:'; $lblFolioIni.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblFolioIni.Location = New-Object System.Drawing.Point(346, 14); $lblFolioIni.Size = New-Object System.Drawing.Size(130, 24)
$pnlControls.Controls.Add($lblFolioIni)

$txtFolioIni = New-Object System.Windows.Forms.TextBox
$txtFolioIni.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$txtFolioIni.Location = New-Object System.Drawing.Point(478, 10); $txtFolioIni.Size = New-Object System.Drawing.Size(92, 30)
$pnlControls.Controls.Add($txtFolioIni)

$btnAuto = New-Object System.Windows.Forms.Button
$btnAuto.Text = 'Autodetectar'; $btnAuto.FlatStyle = 'Flat'
$btnAuto.Location = New-Object System.Drawing.Point(582, 9); $btnAuto.Size = New-Object System.Drawing.Size(112, 32)
$pnlControls.Controls.Add($btnAuto)

$lblVigencia = New-Object System.Windows.Forms.Label
$lblVigencia.Text = 'Validez: ---'
$lblVigencia.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$lblVigencia.ForeColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
$lblVigencia.Location = New-Object System.Drawing.Point(14, 46); $lblVigencia.Size = New-Object System.Drawing.Size(720, 22)
$pnlControls.Controls.Add($lblVigencia)

# Botones de accion en TableLayoutPanel proporcional (nunca se recortan en ningun monitor/DPI)
$btnBarLayout = New-Object System.Windows.Forms.TableLayoutPanel
$btnBarLayout.Dock = 'Bottom'; $btnBarLayout.Height = 56
$btnBarLayout.ColumnCount = 5; $btnBarLayout.RowCount = 1
$btnBarLayout.Padding = New-Object System.Windows.Forms.Padding(10, 4, 10, 8)
foreach ($pctCol in @(19, 20, 27, 19, 15)) {
    [void]$btnBarLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, $pctCol)))
}
$pnlControls.Controls.Add($btnBarLayout)

$btnSimular = New-Object System.Windows.Forms.Button
$btnSimular.Text = '1. Revisar / Simular'; $btnSimular.FlatStyle = 'Flat'; $btnSimular.FlatAppearance.BorderSize = 0
$btnSimular.BackColor = [System.Drawing.Color]::FromArgb(37, 99, 235); $btnSimular.ForeColor = [System.Drawing.Color]::White
$btnSimular.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnSimular.Dock = 'Fill'; $btnSimular.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
$btnSimular.Cursor = [System.Windows.Forms.Cursors]::Hand
$btnBarLayout.Controls.Add($btnSimular, 0, 0)

$btnGenerar = New-Object System.Windows.Forms.Button
$btnGenerar.Text = '2. Crear Certificados'; $btnGenerar.FlatStyle = 'Flat'; $btnGenerar.FlatAppearance.BorderSize = 0
$btnGenerar.BackColor = [System.Drawing.Color]::FromArgb(22, 163, 74); $btnGenerar.ForeColor = [System.Drawing.Color]::White
$btnGenerar.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnGenerar.Dock = 'Fill'; $btnGenerar.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
$btnGenerar.Cursor = [System.Windows.Forms.Cursors]::Hand
$btnBarLayout.Controls.Add($btnGenerar, 1, 0)

$btnTopBackup = New-Object System.Windows.Forms.Button
$btnTopBackup.Text = '3. Copia ZIP -> Drive + Correo'; $btnTopBackup.FlatStyle = 'Flat'; $btnTopBackup.FlatAppearance.BorderSize = 0
$btnTopBackup.BackColor = [System.Drawing.Color]::FromArgb(79, 70, 229); $btnTopBackup.ForeColor = [System.Drawing.Color]::White
$btnTopBackup.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnTopBackup.Dock = 'Fill'; $btnTopBackup.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
$btnTopBackup.Cursor = [System.Windows.Forms.Cursors]::Hand
$btnBarLayout.Controls.Add($btnTopBackup, 2, 0)

$btnNuevaEmpQuick = New-Object System.Windows.Forms.Button
$btnNuevaEmpQuick.Text = '+ Empresa / Sucursal'; $btnNuevaEmpQuick.FlatStyle = 'Flat'
$btnNuevaEmpQuick.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$btnNuevaEmpQuick.Dock = 'Fill'; $btnNuevaEmpQuick.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
$btnNuevaEmpQuick.Cursor = [System.Windows.Forms.Cursors]::Hand
$btnBarLayout.Controls.Add($btnNuevaEmpQuick, 3, 0)

$btnDeshacer = New-Object System.Windows.Forms.Button
$btnDeshacer.Text = 'Deshacer Mes'; $btnDeshacer.FlatStyle = 'Flat'; $btnDeshacer.FlatAppearance.BorderSize = 1
$btnDeshacer.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226); $btnDeshacer.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
$btnDeshacer.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$btnDeshacer.Dock = 'Fill'; $btnDeshacer.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 0)
$btnDeshacer.Cursor = [System.Windows.Forms.Cursors]::Hand
$btnBarLayout.Controls.Add($btnDeshacer, 4, 0)

# Barra de Estado + Progreso + Buscador (Dock puro para evitar recortes)
$pnlStatusBar = New-Object System.Windows.Forms.Panel
$pnlStatusBar.Dock = 'Top'; $pnlStatusBar.Height = 90
$pnlStatusBar.Padding = New-Object System.Windows.Forms.Padding(0, 6, 0, 4)
$viewCerts.Controls.Add($pnlStatusBar)
$pnlStatusBar.BringToFront()

$pnlSearchRow = New-Object System.Windows.Forms.Panel
$pnlSearchRow.Dock = 'Bottom'; $pnlSearchRow.Height = 36
$pnlStatusBar.Controls.Add($pnlSearchRow)

$prog = New-Object System.Windows.Forms.ProgressBar
$prog.Dock = 'Top'; $prog.Height = 14; $prog.Style = 'Continuous'
$pnlStatusBar.Controls.Add($prog)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = 'Listo.'
$lblStatus.Font = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
$lblStatus.Dock = 'Top'; $lblStatus.Height = 28; $lblStatus.TextAlign = 'MiddleLeft'
$pnlStatusBar.Controls.Add($lblStatus)

$lblBuscar = New-Object System.Windows.Forms.Label
$lblBuscar.Text = 'Buscar:'; $lblBuscar.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblBuscar.Location = New-Object System.Drawing.Point(0, 7); $lblBuscar.Size = New-Object System.Drawing.Size(58, 24)
$pnlSearchRow.Controls.Add($lblBuscar)

$txtBuscar = New-Object System.Windows.Forms.TextBox
$txtBuscar.Font = New-Object System.Drawing.Font('Segoe UI', 10.5)
$txtBuscar.Location = New-Object System.Drawing.Point(62, 4); $txtBuscar.Size = New-Object System.Drawing.Size(320, 28)
$pnlSearchRow.Controls.Add($txtBuscar)

$lblFiltro = New-Object System.Windows.Forms.Label
$lblFiltro.Text = 'Filtrar:'; $lblFiltro.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblFiltro.Location = New-Object System.Drawing.Point(394, 7); $lblFiltro.Size = New-Object System.Drawing.Size(52, 24)
$pnlSearchRow.Controls.Add($lblFiltro)

$cmbFiltro = New-Object System.Windows.Forms.ComboBox
$cmbFiltro.DropDownStyle = 'DropDownList'; $cmbFiltro.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$cmbFiltro.Location = New-Object System.Drawing.Point(450, 5); $cmbFiltro.Size = New-Object System.Drawing.Size(175, 28)
@('Todos','Listos para crear','Ya existen','Con error') | ForEach-Object { [void]$cmbFiltro.Items.Add($_) }
$cmbFiltro.SelectedIndex = 0
$pnlSearchRow.Controls.Add($cmbFiltro)

$lblMatchCount = New-Object System.Windows.Forms.Label
$lblMatchCount.Text = 'Mostrando 0 de 0'
$lblMatchCount.TextAlign = 'MiddleRight'
$lblMatchCount.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
$lblMatchCount.Dock = 'Right'; $lblMatchCount.Width = 185
$pnlSearchRow.Controls.Add($lblMatchCount)

# Tabla Moderna
$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock = 'Fill'
$grid.ReadOnly = $true; $grid.AllowUserToAddRows = $false; $grid.AllowUserToDeleteRows = $false
$grid.RowHeadersVisible = $false; $grid.SelectionMode = 'FullRowSelect'; $grid.AutoSizeColumnsMode = 'Fill'
$grid.BorderStyle = 'FixedSingle'; $grid.CellBorderStyle = 'SingleHorizontal'
$grid.EnableHeadersVisualStyles = $false
$grid.ColumnHeadersBorderStyle = 'None'; $grid.ColumnHeadersHeight = 36
$grid.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$grid.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$grid.RowTemplate.Height = 32

$colAbrir = New-Object System.Windows.Forms.DataGridViewButtonColumn
$colAbrir.Name = 'Abrir'; $colAbrir.HeaderText = 'Word'; $colAbrir.Text = 'Abrir'
$colAbrir.UseColumnTextForButtonValue = $true; $colAbrir.FlatStyle = 'Flat'
$colAbrir.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(22, 163, 74)
$colAbrir.DefaultCellStyle.ForeColor = [System.Drawing.Color]::White
$colAbrir.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(21, 128, 61)
$colAbrir.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::White
$colAbrir.DefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
[void]$grid.Columns.Add($colAbrir)

[void]$grid.Columns.Add('Num', '#')
[void]$grid.Columns.Add('Empresa', 'Empresa / Sucursal')
[void]$grid.Columns.Add('ArchivoNuevo', 'Certificado a Crear')
[void]$grid.Columns.Add('FolioAnt', 'Folio Anterior')
[void]$grid.Columns.Add('FolioNuevo', 'Folio Nuevo')
[void]$grid.Columns.Add('Estado', 'Estado')
$grid.Columns['Abrir'].FillWeight = 9; $grid.Columns['Abrir'].MinimumWidth = 68
$grid.Columns['Num'].FillWeight = 7; $grid.Columns['Num'].MinimumWidth = 42
$grid.Columns['Empresa'].FillWeight = 30
$grid.Columns['ArchivoNuevo'].FillWeight = 26
$grid.Columns['FolioAnt'].FillWeight = 11
$grid.Columns['FolioNuevo'].FillWeight = 11
$grid.Columns['Estado'].FillWeight = 19
foreach ($col in $grid.Columns) { $col.SortMode = 'NotSortable' }
$viewCerts.Controls.Add($grid)
$grid.BringToFront()

# ==================== VISTA 2: DRIVE Y CORREO (EXCLUSIVO MAXI) ====================
$viewCloud = New-Object System.Windows.Forms.Panel
$viewCloud.Dock = 'Fill'; $viewCloud.Visible = $false; $viewCloud.AutoScroll = $true
$viewHost.Controls.Add($viewCloud)

$lblCloudTitle = New-Object System.Windows.Forms.Label
$lblCloudTitle.Text = 'Respaldo Seguro: ZIP -> Google Drive -> Correo (OAuth 2.0 + PKCE)'
$lblCloudTitle.Font = New-Object System.Drawing.Font('Segoe UI', 15.5, [System.Drawing.FontStyle]::Bold)
$lblCloudTitle.Location = New-Object System.Drawing.Point(0, 4); $lblCloudTitle.Size = New-Object System.Drawing.Size(920, 32)
$viewCloud.Controls.Add($lblCloudTitle)

$lblCloudDesc = New-Object System.Windows.Forms.Label
$lblCloudDesc.Text = 'Seguridad de minimo privilegio (sin Contrasenas de Aplicacion): solo sube sus propios .ZIP privados (drive.file) y envia correo (gmail.send).'
$lblCloudDesc.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
$lblCloudDesc.Location = New-Object System.Drawing.Point(0, 38); $lblCloudDesc.Size = New-Object System.Drawing.Size(940, 24)
$viewCloud.Controls.Add($lblCloudDesc)

# Paneles de conexion OAuth 2.0 segura (Paso 1: Credenciales JSON | Paso 2: Sesion OAuth)
$pnlConnDrive = New-Object System.Windows.Forms.Panel
$pnlConnDrive.BorderStyle = 'FixedSingle'
$pnlConnDrive.Location = New-Object System.Drawing.Point(0, 72); $pnlConnDrive.Size = New-Object System.Drawing.Size(440, 138)
$viewCloud.Controls.Add($pnlConnDrive)

$lblDrvT = New-Object System.Windows.Forms.Label; $lblDrvT.Text = '1. CREDENCIALES GOOGLE CLOUD (JSON)'; $lblDrvT.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblDrvT.Location = New-Object System.Drawing.Point(14, 12); $lblDrvT.Size = New-Object System.Drawing.Size(410, 22); $pnlConnDrive.Controls.Add($lblDrvT)

$lblDrvSt = New-Object System.Windows.Forms.Label; $lblDrvSt.Text = 'Estado: Verificando...'
$lblDrvSt.Location = New-Object System.Drawing.Point(14, 38); $lblDrvSt.Size = New-Object System.Drawing.Size(412, 42); $pnlConnDrive.Controls.Add($lblDrvSt)

$btnImportCreds = New-Object System.Windows.Forms.Button; $btnImportCreds.Text = 'Cargar client_secret.json'
$btnImportCreds.BackColor = [System.Drawing.Color]::FromArgb(79, 70, 229); $btnImportCreds.ForeColor = [System.Drawing.Color]::White
$btnImportCreds.FlatStyle = 'Flat'; $btnImportCreds.FlatAppearance.BorderSize = 0
$btnImportCreds.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$btnImportCreds.Location = New-Object System.Drawing.Point(14, 88); $btnImportCreds.Size = New-Object System.Drawing.Size(218, 36)
$btnImportCreds.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlConnDrive.Controls.Add($btnImportCreds)

$btnGuideOAuth = New-Object System.Windows.Forms.Button; $btnGuideOAuth.Text = 'Guia rapida (3 min)'
$btnGuideOAuth.FlatStyle = 'Flat'; $btnGuideOAuth.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$btnGuideOAuth.Location = New-Object System.Drawing.Point(242, 88); $btnGuideOAuth.Size = New-Object System.Drawing.Size(182, 36)
$btnGuideOAuth.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlConnDrive.Controls.Add($btnGuideOAuth)

$pnlConnMail = New-Object System.Windows.Forms.Panel
$pnlConnMail.BorderStyle = 'FixedSingle'
$pnlConnMail.Location = New-Object System.Drawing.Point(454, 72); $pnlConnMail.Size = New-Object System.Drawing.Size(491, 138)
$viewCloud.Controls.Add($pnlConnMail)

$lblMailT = New-Object System.Windows.Forms.Label; $lblMailT.Text = '2. SESION OAUTH 2.0 + PKCE (drive.file + gmail.send)'; $lblMailT.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblMailT.Location = New-Object System.Drawing.Point(14, 12); $lblMailT.Size = New-Object System.Drawing.Size(465, 22); $pnlConnMail.Controls.Add($lblMailT)

$lblMailSt = New-Object System.Windows.Forms.Label; $lblMailSt.Text = 'Estado: Verificando...'
$lblMailSt.Location = New-Object System.Drawing.Point(14, 38); $lblMailSt.Size = New-Object System.Drawing.Size(465, 42); $pnlConnMail.Controls.Add($lblMailSt)

$btnConnectGoogle = New-Object System.Windows.Forms.Button; $btnConnectGoogle.Text = 'Conectar Google'
$btnConnectGoogle.BackColor = [System.Drawing.Color]::FromArgb(37, 99, 235); $btnConnectGoogle.ForeColor = [System.Drawing.Color]::White
$btnConnectGoogle.FlatStyle = 'Flat'; $btnConnectGoogle.FlatAppearance.BorderSize = 0
$btnConnectGoogle.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$btnConnectGoogle.Location = New-Object System.Drawing.Point(14, 88); $btnConnectGoogle.Size = New-Object System.Drawing.Size(136, 36)
$btnConnectGoogle.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlConnMail.Controls.Add($btnConnectGoogle)

$btnTestMail = New-Object System.Windows.Forms.Button; $btnTestMail.Text = 'Prueba correo'
$btnTestMail.FlatStyle = 'Flat'; $btnTestMail.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$btnTestMail.Location = New-Object System.Drawing.Point(156, 88); $btnTestMail.Size = New-Object System.Drawing.Size(112, 36)
$pnlConnMail.Controls.Add($btnTestMail)

$btnOpenDriveWeb = New-Object System.Windows.Forms.Button; $btnOpenDriveWeb.Text = 'Abrir Drive'
$btnOpenDriveWeb.FlatStyle = 'Flat'; $btnOpenDriveWeb.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$btnOpenDriveWeb.Location = New-Object System.Drawing.Point(274, 88); $btnOpenDriveWeb.Size = New-Object System.Drawing.Size(96, 36)
$pnlConnMail.Controls.Add($btnOpenDriveWeb)

$btnRevokeGoogle = New-Object System.Windows.Forms.Button; $btnRevokeGoogle.Text = 'Revocar'
$btnRevokeGoogle.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226); $btnRevokeGoogle.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
$btnRevokeGoogle.FlatStyle = 'Flat'; $btnRevokeGoogle.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$btnRevokeGoogle.Location = New-Object System.Drawing.Point(376, 88); $btnRevokeGoogle.Size = New-Object System.Drawing.Size(100, 36)
$pnlConnMail.Controls.Add($btnRevokeGoogle)

# Panel de ejecucion del Respaldo
$pnlRunBackup = New-Object System.Windows.Forms.Panel
$pnlRunBackup.BorderStyle = 'FixedSingle'
$pnlRunBackup.Location = New-Object System.Drawing.Point(0, 222); $pnlRunBackup.Size = New-Object System.Drawing.Size(945, 250)
$viewCloud.Controls.Add($pnlRunBackup)

$lblZipName = New-Object System.Windows.Forms.Label; $lblZipName.Text = 'Nombre del archivo .ZIP a crear y subir:'
$lblZipName.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblZipName.Location = New-Object System.Drawing.Point(16, 16); $lblZipName.Size = New-Object System.Drawing.Size(430, 24); $pnlRunBackup.Controls.Add($lblZipName)

$txtZipName = New-Object System.Windows.Forms.TextBox; $txtZipName.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$txtZipName.Location = New-Object System.Drawing.Point(16, 42); $txtZipName.Size = New-Object System.Drawing.Size(435, 32); $pnlRunBackup.Controls.Add($txtZipName)

$lblEmailSubj = New-Object System.Windows.Forms.Label; $lblEmailSubj.Text = 'Asunto del correo:'
$lblEmailSubj.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblEmailSubj.Location = New-Object System.Drawing.Point(466, 16); $lblEmailSubj.Size = New-Object System.Drawing.Size(455, 24); $pnlRunBackup.Controls.Add($lblEmailSubj)

$txtEmailSubj = New-Object System.Windows.Forms.TextBox; $txtEmailSubj.Font = New-Object System.Drawing.Font('Segoe UI', 11)
$txtEmailSubj.Location = New-Object System.Drawing.Point(466, 42); $txtEmailSubj.Size = New-Object System.Drawing.Size(459, 32); $pnlRunBackup.Controls.Add($txtEmailSubj)

$lblDestSel = New-Object System.Windows.Forms.Label; $lblDestSel.Text = 'Destinatario del correo:'
$lblDestSel.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$lblDestSel.Location = New-Object System.Drawing.Point(16, 86); $lblDestSel.Size = New-Object System.Drawing.Size(300, 24); $pnlRunBackup.Controls.Add($lblDestSel)

$rbToTest = New-Object System.Windows.Forms.RadioButton
$rbToTest.Text = 'Modo Prueba -> parra2002@gmail.com (mi correo)'
$rbToTest.Font = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
$rbToTest.Location = New-Object System.Drawing.Point(18, 114); $rbToTest.Size = New-Object System.Drawing.Size(410, 28); $rbToTest.Checked = $true
$pnlRunBackup.Controls.Add($rbToTest)

$rbToPapa = New-Object System.Windows.Forms.RadioButton
$rbToPapa.Text = 'Enviar a Papa -> fumiclean@gmail.com'
$rbToPapa.Font = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
$rbToPapa.Location = New-Object System.Drawing.Point(445, 114); $rbToPapa.Size = New-Object System.Drawing.Size(420, 28)
$pnlRunBackup.Controls.Add($rbToPapa)

$chkKeepLocalZip = New-Object System.Windows.Forms.CheckBox
$chkKeepLocalZip.Text = 'Conservar una copia del .zip en _herramientas\respaldos'
$chkKeepLocalZip.Checked = $true; $chkKeepLocalZip.Location = New-Object System.Drawing.Point(18, 150); $chkKeepLocalZip.Size = New-Object System.Drawing.Size(430, 26)
$pnlRunBackup.Controls.Add($chkKeepLocalZip)

$chkSoloZip = New-Object System.Windows.Forms.CheckBox
$chkSoloZip.Text = 'Solo crear copia y .ZIP local (sin subir a Drive ni enviar correo)'
$chkSoloZip.Location = New-Object System.Drawing.Point(445, 150); $chkSoloZip.Size = New-Object System.Drawing.Size(470, 26)
$pnlRunBackup.Controls.Add($chkSoloZip)

$btnRunCloud = New-Object System.Windows.Forms.Button
$btnRunCloud.Text = 'EJECUTAR: COPIAR -> COMPRIMIR .ZIP -> SUBIR A DRIVE -> ENVIAR CORREO'
$btnRunCloud.BackColor = [System.Drawing.Color]::FromArgb(22, 163, 74); $btnRunCloud.ForeColor = [System.Drawing.Color]::White
$btnRunCloud.FlatStyle = 'Flat'; $btnRunCloud.FlatAppearance.BorderSize = 0
$btnRunCloud.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$btnRunCloud.Location = New-Object System.Drawing.Point(16, 186); $btnRunCloud.Size = New-Object System.Drawing.Size(660, 48)
$btnRunCloud.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlRunBackup.Controls.Add($btnRunCloud)

$btnOpenBackups = New-Object System.Windows.Forms.Button
$btnOpenBackups.Text = 'Abrir carpeta .ZIPs'; $btnOpenBackups.FlatStyle = 'Flat'
$btnOpenBackups.Location = New-Object System.Drawing.Point(690, 186); $btnOpenBackups.Size = New-Object System.Drawing.Size(235, 48)
$pnlRunBackup.Controls.Add($btnOpenBackups)

$progCloud = New-Object System.Windows.Forms.ProgressBar
$progCloud.Location = New-Object System.Drawing.Point(0, 484); $progCloud.Size = New-Object System.Drawing.Size(945, 18)
$viewCloud.Controls.Add($progCloud)

$txtCloudLog = New-Object System.Windows.Forms.TextBox
$txtCloudLog.Multiline = $true; $txtCloudLog.ReadOnly = $true; $txtCloudLog.ScrollBars = 'Vertical'
$txtCloudLog.Font = New-Object System.Drawing.Font('Consolas', 10)
$txtCloudLog.Location = New-Object System.Drawing.Point(0, 510); $txtCloudLog.Size = New-Object System.Drawing.Size(945, 155)
$viewCloud.Controls.Add($txtCloudLog)

# ==================== VISTA 3: EMPRESAS Y CARPETAS ====================
$viewEmps = New-Object System.Windows.Forms.Panel
$viewEmps.Dock = 'Fill'; $viewEmps.Visible = $false
$viewHost.Controls.Add($viewEmps)

$lblEmpsTitle = New-Object System.Windows.Forms.Label
$lblEmpsTitle.Text = 'Gestion de Empresas, Sucursales y Carpetas'
$lblEmpsTitle.Font = New-Object System.Drawing.Font('Segoe UI', 16, [System.Drawing.FontStyle]::Bold)
$lblEmpsTitle.Location = New-Object System.Drawing.Point(0, 4); $lblEmpsTitle.Size = New-Object System.Drawing.Size(800, 34)
$viewEmps.Controls.Add($lblEmpsTitle)

$btnEmpAddBig = New-Object System.Windows.Forms.Button
$btnEmpAddBig.Text = '+ Agregar Nueva Empresa o Sucursal'
$btnEmpAddBig.BackColor = [System.Drawing.Color]::FromArgb(79, 70, 229); $btnEmpAddBig.ForeColor = [System.Drawing.Color]::White
$btnEmpAddBig.FlatStyle = 'Flat'; $btnEmpAddBig.FlatAppearance.BorderSize = 0
$btnEmpAddBig.Font = New-Object System.Drawing.Font('Segoe UI', 11.5, [System.Drawing.FontStyle]::Bold)
$btnEmpAddBig.Location = New-Object System.Drawing.Point(0, 52); $btnEmpAddBig.Size = New-Object System.Drawing.Size(340, 52)
$viewEmps.Controls.Add($btnEmpAddBig)

$btnNormPlan = New-Object System.Windows.Forms.Button
$btnNormPlan.Text = 'Auditar Nombres de Carpetas (Simulacion)'
$btnNormPlan.FlatStyle = 'Flat'; $btnNormPlan.Font = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
$btnNormPlan.Location = New-Object System.Drawing.Point(356, 52); $btnNormPlan.Size = New-Object System.Drawing.Size(340, 52)
$viewEmps.Controls.Add($btnNormPlan)

$txtEmpOut = New-Object System.Windows.Forms.TextBox
$txtEmpOut.Multiline = $true; $txtEmpOut.ReadOnly = $true; $txtEmpOut.ScrollBars = 'Vertical'
$txtEmpOut.Font = New-Object System.Drawing.Font('Consolas', 10)
$txtEmpOut.Location = New-Object System.Drawing.Point(0, 120); $txtEmpOut.Size = New-Object System.Drawing.Size(945, 520)
$txtEmpOut.Anchor = 'Top, Bottom, Left, Right'
$viewEmps.Controls.Add($txtEmpOut)

# ==================== TEMA CLARO / OSCURO ====================
function Apply-Theme([bool]$dark) {
    $script:darkMode = $dark
    $bgMain = if ($dark) { [System.Drawing.Color]::FromArgb(17, 24, 39) } else { [System.Drawing.Color]::FromArgb(241, 245, 249) }
    $bgCard = if ($dark) { [System.Drawing.Color]::FromArgb(30, 41, 59) } else { [System.Drawing.Color]::White }
    $fgText = if ($dark) { [System.Drawing.Color]::FromArgb(241, 245, 249) } else { [System.Drawing.Color]::FromArgb(15, 23, 42) }
    $fgSub  = if ($dark) { [System.Drawing.Color]::FromArgb(148, 163, 184) } else { [System.Drawing.Color]::FromArgb(100, 116, 139) }
    $bgInp  = if ($dark) { [System.Drawing.Color]::FromArgb(15, 23, 42) } else { [System.Drawing.Color]::White }
    $bgGridAlt = if ($dark) { [System.Drawing.Color]::FromArgb(36, 48, 68) } else { [System.Drawing.Color]::FromArgb(248, 250, 252) }
    $bgHdr  = if ($dark) { [System.Drawing.Color]::FromArgb(15, 23, 42) } else { [System.Drawing.Color]::FromArgb(226, 232, 240) }

    $form.BackColor = $bgMain; $mainContainer.BackColor = $bgMain; $viewHost.BackColor = $bgMain
    $viewCerts.BackColor = $bgMain; $viewCloud.BackColor = $bgMain; $viewEmps.BackColor = $bgMain
    $pnlStatusBar.BackColor = $bgMain; $pnlSearchRow.BackColor = $bgMain; $btnBarLayout.BackColor = $bgCard

    $pnlUpdateBanner.BackColor = if ($dark) { [System.Drawing.Color]::FromArgb(30, 58, 138) } else { [System.Drawing.Color]::FromArgb(219, 234, 254) }
    $lblUpdateBanner.ForeColor = if ($dark) { [System.Drawing.Color]::FromArgb(239, 246, 255) } else { [System.Drawing.Color]::FromArgb(30, 58, 138) }
    $btnViewUpdate.BackColor = if ($dark) { [System.Drawing.Color]::FromArgb(30, 64, 175) } else { [System.Drawing.Color]::White }
    $btnViewUpdate.ForeColor = if ($dark) { [System.Drawing.Color]::White } else { [System.Drawing.Color]::FromArgb(30, 58, 138) }
    $btnDismissUpdate.BackColor = $pnlUpdateBanner.BackColor
    $btnDismissUpdate.ForeColor = $lblUpdateBanner.ForeColor

    foreach ($k in @($kpi1,$kpi2,$kpi3,$kpi4)) {
        $k.Card.BackColor = $bgCard
        $k.Title.ForeColor = $fgSub
        $k.Val.ForeColor = $fgText
        $k.Sub.ForeColor = $fgSub
    }
    foreach ($p in @($pnlControls, $pnlConnDrive, $pnlConnMail, $pnlRunBackup)) {
        $p.BackColor = $bgCard
        foreach ($ctrl in $p.Controls) {
            if ($ctrl -is [System.Windows.Forms.Label] -and $ctrl -ne $lblVigencia) { $ctrl.ForeColor = $fgText }
            elseif ($ctrl -is [System.Windows.Forms.CheckBox] -or $ctrl -is [System.Windows.Forms.RadioButton]) { $ctrl.ForeColor = $fgText }
            elseif ($ctrl -is [System.Windows.Forms.TextBox] -or $ctrl -is [System.Windows.Forms.ComboBox] -or $ctrl -is [System.Windows.Forms.NumericUpDown]) {
                $ctrl.BackColor = $bgInp; $ctrl.ForeColor = $fgText
            }
        }
    }
    foreach ($lbl in @($lblBuscar,$lblFiltro,$lblMatchCount,$lblCloudTitle,$lblCloudDesc,$lblEmpsTitle)) { $lbl.ForeColor = $fgText }
    foreach ($tb in @($txtBuscar,$cmbFiltro,$txtCloudLog,$txtEmpOut)) { $tb.BackColor = $bgInp; $tb.ForeColor = $fgText }
    foreach ($b in @($btnAuto,$btnNuevaEmpQuick,$btnGuideOAuth,$btnOpenDriveWeb,$btnTestMail,$btnOpenBackups,$btnNormPlan)) {
        $b.BackColor = if ($dark) { [System.Drawing.Color]::FromArgb(51, 65, 85) } else { [System.Drawing.Color]::FromArgb(226, 232, 240) }
        $b.ForeColor = $fgText
    }
    $lblStatus.ForeColor = $fgText

    $grid.BackgroundColor = $bgCard
    $grid.GridColor = if ($dark) { [System.Drawing.Color]::FromArgb(51, 65, 85) } else { [System.Drawing.Color]::FromArgb(226, 232, 240) }
    $grid.ColumnHeadersDefaultCellStyle.BackColor = $bgHdr
    $grid.ColumnHeadersDefaultCellStyle.ForeColor = $fgText
    $grid.DefaultCellStyle.BackColor = $bgCard
    $grid.DefaultCellStyle.ForeColor = $fgText
    $grid.DefaultCellStyle.SelectionBackColor = if ($dark) { [System.Drawing.Color]::FromArgb(37, 99, 235) } else { [System.Drawing.Color]::FromArgb(219, 234, 254) }
    $grid.DefaultCellStyle.SelectionForeColor = if ($dark) { [System.Drawing.Color]::White } else { [System.Drawing.Color]::FromArgb(15, 23, 42) }
    $grid.AlternatingRowsDefaultCellStyle.BackColor = $bgGridAlt
    $grid.AlternatingRowsDefaultCellStyle.ForeColor = $fgText

    $btnTheme.Text = if ($dark) { '   Tema Claro' } else { '   Tema Oscuro' }
    Render-FilteredGrid
}

function Switch-View([string]$name) {
    $script:currentView = $name
    $viewCerts.Visible = ($name -eq 'Certificados')
    $viewCloud.Visible = ($name -eq 'Drive')
    $viewEmps.Visible  = ($name -eq 'Empresas')

    $activeBg = [System.Drawing.Color]::FromArgb(37, 99, 235)
    $idleBg   = [System.Drawing.Color]::Transparent
    $btnNavCerts.BackColor = if ($name -eq 'Certificados') { $activeBg } else { $idleBg }
    $btnNavCerts.ForeColor = if ($name -eq 'Certificados') { [System.Drawing.Color]::White } else { [System.Drawing.Color]::FromArgb(203, 213, 225) }
    $btnNavCloud.BackColor = if ($name -eq 'Drive') { $activeBg } else { $idleBg }
    $btnNavCloud.ForeColor = if ($name -eq 'Drive') { [System.Drawing.Color]::White } else { [System.Drawing.Color]::FromArgb(203, 213, 225) }
    $btnNavEmps.BackColor  = if ($name -eq 'Empresas') { $activeBg } else { $idleBg }
    $btnNavEmps.ForeColor  = if ($name -eq 'Empresas') { [System.Drawing.Color]::White } else { [System.Drawing.Color]::FromArgb(203, 213, 225) }

    if ($name -eq 'Drive') { Refresh-CloudStatus }
}

$script:driveFolderUrl = 'https://drive.google.com/drive/folders/1q9ntLBVal9W9IBVFAgoF66fr4AbVombK'

function Refresh-CloudStatus() {
    try {
        $st = & $respaldoScript -Accion Estado
        if ($st.DriveFolderUrl) { $script:driveFolderUrl = $st.DriveFolderUrl }

        if ($st.CredencialesCargadas) {
            $lblDrvSt.Text = "LISTO (Client ID: $($st.ClientIdMask))`r`nCredenciales cifradas localmente con Windows DPAPI."
            $lblDrvSt.ForeColor = [System.Drawing.Color]::FromArgb(22, 163, 74)
        } else {
            $lblDrvSt.Text = "PENDIENTE. Descargue client_secret_*.json de Google Cloud y pulse 'Cargar client_secret.json'."
            $lblDrvSt.ForeColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
        }

        if ($st.GoogleConectado) {
            $fName = if ($st.DriveFolderName) { $st.DriveFolderName } else { 'CERTIFICADOS PAPA - Respaldos' }
            $lblMailSt.Text = "CONECTADO OAuth 2.0 ($($st.ConnectedAt))`r`nCarpeta Drive: $fName (acceso privado)"
            $lblMailSt.ForeColor = [System.Drawing.Color]::FromArgb(22, 163, 74)
            $kpi4.Sub.Text = 'Google OAuth: Conectado'
            $btnRevokeGoogle.Enabled = $true
        } else {
            $lblMailSt.Text = "SIN CONECTAR. Pulse 'Conectar Google' para autorizar solo drive.file + gmail.send."
            $lblMailSt.ForeColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
            $kpi4.Sub.Text = 'Google OAuth: Pendiente'
            $btnRevokeGoogle.Enabled = $false
        }

        $mOrig = [string]$cmbMes.SelectedItem; $aOrig = [int]$numAnio.Value
        $leaf = if ($script:raiz) { Split-Path $script:raiz -Leaf } else { "CERTIFICADOS $mOrig $aOrig" }
        if (-not $txtZipName.Text.Trim()) {
            $txtZipName.Text = "$leaf - $(Get-Date -Format 'yyyy-MM-dd').zip"
        }
        if (-not $txtEmailSubj.Text.Trim()) {
            $txtEmailSubj.Text = "Certificados Mensuales - $leaf"
        }
    } catch {}
}

function Set-BusyBanner([string]$msg, [int]$val = 0, [int]$max = 100) {
    $lblStatus.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
    $lblStatus.Text = "  [TRABAJANDO]  $msg"
    if ($max -gt 0) {
        $prog.Maximum = $max
        $prog.Value = [Math]::Min([Math]::Max($val, 0), $max)
    }
    [System.Windows.Forms.Application]::DoEvents()
}

function Set-IdleBanner([string]$msg) {
    $lblStatus.BackColor = [System.Drawing.Color]::Transparent
    $lblStatus.ForeColor = if ($script:darkMode) { [System.Drawing.Color]::FromArgb(241, 245, 249) } else { [System.Drawing.Color]::FromArgb(15, 23, 42) }
    $lblStatus.Text = $msg
    [System.Windows.Forms.Application]::DoEvents()
}

function Set-AllButtonsEnabled([bool]$enabled) {
    foreach ($c in @($btnGenerar,$btnSimular,$btnDeshacer,$btnAuto,$btnTopBackup,$btnNuevaEmpQuick,$cmbMes,$numAnio,$txtFolioIni,$btnQuickBackup,$btnSideCambiar)) {
        $c.Enabled = $enabled
    }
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

    $lblVigencia.Text = "Validez: 01 $mDest $aDest -> 15 $mHasta $aHasta"
    $kpi1.Val.Text = "$mOrig $aOrig"
    $kpi2.Val.Text = "$mDest $aDest"
    $kpi4.Val.Text = $script:lastTimeText
    if ($script:raiz) { $lblSideFolder.Text = Split-Path $script:raiz -Leaf }

    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    if (Test-InventoryValid $invPath $mOrig $aOrig) {
        $rows = @(Import-Csv -LiteralPath $invPath)
        $nums = @($rows | Where-Object { $_.FolioNum -match '^\d+$' } | ForEach-Object { [int]$_.FolioNum })
        if ($nums.Count -gt 0) {
            $maxF = ($nums | Measure-Object -Maximum).Maximum
            $autoStart = $maxF + 1
            if ($resetFolioBox -or -not ($txtFolioIni.Text.Trim())) {
                $script:suppressEvents = $true; $txtFolioIni.Text = Format-Folio $autoStart; $script:suppressEvents = $false
            }
            $newStart = Get-DesiredStartFolio $autoStart
            $newEnd = $newStart + $rows.Count - 1
            $dups = @($nums | Group-Object | Where-Object { $_.Count -gt 1 })
            $kpi1.Sub.Text = "$($rows.Count) docs (Max: $(Format-Folio $maxF))"
            $kpi2.Sub.Text = "Folios $(Format-Folio $newStart) al $(Format-Folio $newEnd)"
            if ($dups.Count -gt 0) { $kpi1.Sub.Text += " · $($dups.Count) dup" }
            return
        }
    }
    $diskCnt = @(Get-MonthFilesOnDisk $mOrig $aOrig).Count
    if ($resetFolioBox) { $script:suppressEvents = $true; $txtFolioIni.Text = ''; $script:suppressEvents = $false }
    $kpi1.Sub.Text = "$diskCnt archivos en disco"
    $kpi2.Sub.Text = 'Pulse Revisar / Simular'
}

function Render-FilteredGrid() {
    $q = $txtBuscar.Text.Trim()
    $flt = [string]$cmbFiltro.SelectedItem
    $grid.Rows.Clear()
    $shown = 0
    foreach ($it in $script:allGridItems) {
        if ($flt -eq 'Listos para crear' -and $it.Estado -ne 'LISTO PARA CREAR') { continue }
        if ($flt -eq 'Ya existen' -and $it.Estado -ne 'YA EXISTE') { continue }
        if ($flt -eq 'Con error' -and $it.Estado -notlike 'ERROR*') { continue }
        if ($q) {
            $hay = "$($it.Num) $($it.Empresa) $($it.ArchivoNuevo) $($it.FolioAnt) $($it.FolioNuevo) $($it.Estado)"
            if ($hay.IndexOf($q, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        }
        $rowIdx = $grid.Rows.Add('Abrir', $it.Num, $it.Empresa, $it.ArchivoNuevo, $it.FolioAnt, $it.FolioNuevo, $it.Estado)
        $grid.Rows[$rowIdx].Tag = $it
        if ($it.Estado -eq 'YA EXISTE') {
            $grid.Rows[$rowIdx].DefaultCellStyle.BackColor = if ($script:darkMode) { [System.Drawing.Color]::FromArgb(20, 62, 42) } else { [System.Drawing.Color]::FromArgb(220, 252, 231) }
            $grid.Rows[$rowIdx].DefaultCellStyle.ForeColor = if ($script:darkMode) { [System.Drawing.Color]::FromArgb(187, 247, 208) } else { [System.Drawing.Color]::FromArgb(20, 83, 45) }
        } elseif ($it.Estado -like 'ERROR*') {
            $grid.Rows[$rowIdx].DefaultCellStyle.BackColor = if ($script:darkMode) { [System.Drawing.Color]::FromArgb(95, 25, 25) } else { [System.Drawing.Color]::FromArgb(254, 226, 226) }
            $grid.Rows[$rowIdx].DefaultCellStyle.ForeColor = if ($script:darkMode) { [System.Drawing.Color]::FromArgb(254, 202, 202) } else { [System.Drawing.Color]::FromArgb(153, 27, 27) }
        }
        $grid.Rows[$rowIdx].Cells['Abrir'].Style.BackColor = [System.Drawing.Color]::FromArgb(22, 163, 74)
        $grid.Rows[$rowIdx].Cells['Abrir'].Style.ForeColor = [System.Drawing.Color]::White
        $shown++
    }
    $lblMatchCount.Text = "Mostrando $shown de $($script:allGridItems.Count)"
}

function Load-SimulationGrid([bool]$forceExtract = $false, [bool]$resetFolioBox = $false) {
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) { return }
    $mOrig = [string]$cmbMes.SelectedItem; $aOrig = [int]$numAnio.Value
    if (-not $mOrig) { return }
    $next1 = Get-NextMonth $mOrig $aOrig; $mDest = $next1.Mes; $aDest = $next1.Anio

    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    $validInv = Test-InventoryValid $invPath $mOrig $aOrig
    $readTimeNote = ''

    if ($forceExtract -or -not $validInv) {
        $diskFiles = @(Get-MonthFilesOnDisk $mOrig $aOrig)
        if ($diskFiles.Count -eq 0) {
            $script:allGridItems = @(); Render-FilteredGrid; Update-HeaderLabels $true
            $kpi3.Val.Text = '0 / 0'; $kpi3.Sub.Text = 'Sin archivos'
            Set-IdleBanner "No se encontraron certificados de $mOrig en las carpetas del anio $aOrig."
            return
        }
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor; Set-AllButtonsEnabled $false
        $swRead = [System.Diagnostics.Stopwatch]::StartNew()
        Set-BusyBanner "Iniciando Word para leer $($diskFiles.Count) documentos de $mOrig $aOrig..." 0 $diskFiles.Count
        try {
            $cb = {
                param($idx, $tot, $rel)
                $pct = [int](($idx / [double]$tot) * 100)
                $elap = $swRead.Elapsed.ToString('mm\:ss')
                Set-BusyBanner "Leyendo $idx de $tot ($pct%) [$elap]: $(Split-Path $rel -Leaf)" $idx $tot
            }
            & (Join-Path $tools 'extraer-mes.ps1') -Mes $mOrig -Anio $aOrig -Raiz $script:raiz -OnProgress $cb | Out-Null
            $swRead.Stop()
            $script:lastTimeText = Format-Duration $swRead.Elapsed
            $readTimeNote = "  |  Lectura: $($script:lastTimeText)"
        } finally {
            $form.Cursor = [System.Windows.Forms.Cursors]::Default; Set-AllButtonsEnabled $true
        }
    }

    if (-not (Test-Path -LiteralPath $invPath)) { return }
    $rows = @(Import-Csv -LiteralPath $invPath)
    foreach ($r in $rows) { if ($r.Rel) { $r.Path = Join-Path $script:raiz $r.Rel.TrimStart('\') } }
    if ($rows.Count -eq 0) { return }

    $faltantes = @($rows | Where-Object { $_.FolioNum -notmatch '^\d+$' })
    if ($faltantes.Count -gt 0) {
        $manualPath = Join-Path $tools 'folios-manuales.csv'
        $manualList = if (Test-Path -LiteralPath $manualPath) { @(Import-Csv -LiteralPath $manualPath) } else { @() }
        foreach ($f in $faltantes) {
            $val = Request-ManualFolio $f.Rel $f.FileName
            if ($val -match '^[0-9\.]+$') {
                $f.FolioRaw = $val; $f.FolioNum = ($val -replace '\.', '')
                $manualList = @($manualList | Where-Object { $_.Rel -ne $f.Rel }) + @([pscustomobject]@{ Rel = $f.Rel; Folio = $val })
            }
        }
        if ($manualList.Count -gt 0) { $manualList | Export-Csv -LiteralPath $manualPath -NoTypeInformation -Encoding UTF8 }
        $rows | Export-Csv -LiteralPath $invPath -NoTypeInformation -Encoding UTF8
    }

    $nums = @($rows | Where-Object { $_.FolioNum -match '^\d+$' } | ForEach-Object { [int]$_.FolioNum })
    $maxFolio = if ($nums.Count -gt 0) { ($nums | Measure-Object -Maximum).Maximum } else { 0 }
    $autoStart = $maxFolio + 1
    if ($resetFolioBox -or -not ($txtFolioIni.Text.Trim())) {
        $script:suppressEvents = $true; $txtFolioIni.Text = Format-Folio $autoStart; $script:suppressEvents = $false
    }
    $nextFolio = Get-DesiredStartFolio $autoStart

    $errByRel = @{}
    $destLogPath = Join-Path $tools ("log-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)
    if (Test-Path -LiteralPath $destLogPath) {
        foreach ($lr in @(Import-Csv -LiteralPath $destLogPath)) {
            if ($lr.Status -eq 'ERROR' -and $lr.Rel) { $errByRel[$lr.Rel] = $lr.Notes }
        }
    }

    $items = @(); $i = 0; $listos = 0; $existentes = 0; $erroresPrev = 0
    foreach ($r in $rows) {
        $i++
        $newName = Get-NewFileName $r.FileName $mOrig $mDest $aOrig $aDest
        $srcDir = Split-Path $r.Path -Parent
        $dstDir = if ((Split-Path $srcDir -Leaf) -match '^\d{4}$' -and (Split-Path $srcDir -Leaf) -ne "$aDest") {
            Join-Path (Split-Path $srcDir -Parent) "$aDest"
        } else { $srcDir }
        $dstPath = Join-Path $dstDir $newName
        $newFolioStr = Format-Folio $nextFolio; $nextFolio++

        $yaExiste = Test-Path -LiteralPath $dstPath
        $estado = if ($yaExiste) { $existentes++; 'YA EXISTE' }
                  elseif ($errByRel.ContainsKey($r.Rel)) { $erroresPrev++; "ERROR: $($errByRel[$r.Rel])" }
                  else { $listos++; 'LISTO PARA CREAR' }
        $parts = $r.Rel.TrimStart('\') -split '\\'
        $emp = if ($parts.Count -ge 2) { "$($parts[0]) \ $($parts[1])" } else { $parts[0] }
        $items += [pscustomobject]@{
            Num = $i; Empresa = $emp; ArchivoNuevo = $newName; FolioAnt = $r.FolioRaw; FolioNuevo = $newFolioStr
            Estado = $estado; SrcPath = $r.Path; DstPath = $dstPath; Rel = $r.Rel
        }
    }
    $script:allGridItems = $items
    Render-FilteredGrid
    Update-HeaderLabels $false
    $kpi3.Val.Text = "$existentes / $($rows.Count)"
    $kpi3.Sub.Text = "$listos por crear" + $(if ($erroresPrev -gt 0) { " · $erroresPrev errores" } else { ' · OK' })
    $prog.Maximum = [Math]::Max(1, $rows.Count); $prog.Value = $rows.Count
    Set-IdleBanner "Listo · $($rows.Count) certificados ($listos por crear, $existentes ya existen)$readTimeNote"
}

function Open-RowDocument([int]$rowIndex) {
    if ($rowIndex -lt 0 -or $rowIndex -ge $grid.Rows.Count) { return }
    $it = $grid.Rows[$rowIndex].Tag
    if (-not $it) { return }
    if ($it.DstPath -and (Test-Path -LiteralPath $it.DstPath)) { Start-Process -FilePath $it.DstPath }
    elseif ($it.SrcPath -and (Test-Path -LiteralPath $it.SrcPath)) { Start-Process -FilePath $it.SrcPath }
}

function Select-DetectedMonthAndLoad([bool]$autoLoadIfValid = $true) {
    $det = Find-LatestBaseMonth
    $script:suppressEvents = $true
    $cmbMes.SelectedItem = $det.Mes; $numAnio.Value = $det.Anio
    $script:suppressEvents = $false
    Update-HeaderLabels $true
    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $det.Mes.ToLowerInvariant(), $det.Anio)
    if ($autoLoadIfValid -and (Test-InventoryValid $invPath $det.Mes $det.Anio)) {
        Load-SimulationGrid $false $true
    } else {
        $script:allGridItems = @(); Render-FilteredGrid
        $kpi3.Val.Text = "0 / $($det.Count)"; $kpi3.Sub.Text = 'Pendiente de lectura'
        Set-IdleBanner "Carpeta cargada: $(Split-Path $script:raiz -Leaf) · Ultimo mes: $($det.Mes) $($det.Anio) ($($det.Count) archivos). Pulse '1. Revisar / Simular'."
    }
}

# ==================== EVENTOS ====================
$btnNavCerts.Add_Click({ Switch-View 'Certificados' })
$btnNavCloud.Add_Click({ Switch-View 'Drive' })
$btnNavEmps.Add_Click({ Switch-View 'Empresas' })
$btnQuickBackup.Add_Click({ Switch-View 'Drive' })
$btnTopBackup.Add_Click({ Switch-View 'Drive' })

$btnTheme.Add_Click({
    Apply-Theme (-not $script:darkMode)
    Save-UiTheme $script:darkMode
})

$btnSideCarpeta.Add_Click({
    if ($script:raiz -and (Test-Path -LiteralPath $script:raiz)) { Start-Process explorer.exe -ArgumentList "`"$script:raiz`"" }
})
$btnSideCambiar.Add_Click({
    $nueva = Select-CertificatesFolder $script:raiz
    if ($nueva) {
        $script:raiz = $nueva
        $txtZipName.Text = "$(Split-Path $nueva -Leaf) - $(Get-Date -Format 'yyyy-MM-dd').zip"
        Select-DetectedMonthAndLoad $true
    }
})

$txtBuscar.Add_TextChanged({ Render-FilteredGrid })
$cmbFiltro.Add_SelectedIndexChanged({ Render-FilteredGrid })

$grid.Add_CellContentClick({ param($s,$e); if ($e.RowIndex -ge 0 -and $grid.Columns[$e.ColumnIndex].Name -eq 'Abrir') { Open-RowDocument $e.RowIndex } })
$grid.Add_CellDoubleClick({ param($s,$e); Open-RowDocument $e.RowIndex })

function On-MonthOrYearChanged() {
    if ($script:suppressEvents) { return }
    $mOrig = [string]$cmbMes.SelectedItem; $aOrig = [int]$numAnio.Value
    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    if (Test-InventoryValid $invPath $mOrig $aOrig) { Load-SimulationGrid $false $true }
    else {
        $script:allGridItems = @(); Render-FilteredGrid; Update-HeaderLabels $true
        $cnt = @(Get-MonthFilesOnDisk $mOrig $aOrig).Count
        Set-IdleBanner "Mes cambiado a $mOrig $aOrig ($cnt archivos en disco). Pulse '1. Revisar / Simular'."
    }
}
$cmbMes.Add_SelectedIndexChanged({ On-MonthOrYearChanged })
$numAnio.Add_ValueChanged({ On-MonthOrYearChanged })
$txtFolioIni.Add_Leave({
    if ($script:suppressEvents) { return }
    $mOrig = [string]$cmbMes.SelectedItem; $aOrig = [int]$numAnio.Value
    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    if (Test-InventoryValid $invPath $mOrig $aOrig) { Load-SimulationGrid $false $false }
})

$btnAuto.Add_Click({ Select-DetectedMonthAndLoad $true })

$btnSimular.Add_Click({
    if (-not $script:raiz) { return }
    $mOrig = [string]$cmbMes.SelectedItem; $aOrig = [int]$numAnio.Value
    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    if (Test-InventoryValid $invPath $mOrig $aOrig) {
        $r = [System.Windows.Forms.MessageBox]::Show($form, "El inventario de $mOrig $aOrig ya esta listo.`r`n- SI: releer los documentos en Word desde cero.`r`n- NO: actualizar vista previa instantanea.", 'Revisar / Simular', 'YesNoCancel', 'Question', 'Button2')
        if ($r -eq [System.Windows.Forms.DialogResult]::Yes) { Load-SimulationGrid $true $true }
        elseif ($r -eq [System.Windows.Forms.DialogResult]::No) { Load-SimulationGrid $false $false }
    } else { Load-SimulationGrid $true $true }
})

$btnGenerar.Add_Click({
    if (-not $script:raiz) { return }
    $mOrig = [string]$cmbMes.SelectedItem; $aOrig = [int]$numAnio.Value
    $next1 = Get-NextMonth $mOrig $aOrig; $mDest = $next1.Mes; $aDest = $next1.Anio
    $next2 = Get-NextMonth $mDest $aDest; $mHasta = $next2.Mes; $aHasta = $next2.Anio

    # Limpiar filtro durante generacion para mostrar progreso exacto
    $txtBuscar.Text = ''; $cmbFiltro.SelectedIndex = 0
    Load-SimulationGrid $false $false
    if ($script:allGridItems.Count -eq 0) { return }

    $invPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mOrig.ToLowerInvariant(), $aOrig)
    $invRows = @(Import-Csv -LiteralPath $invPath)
    $nums = @($invRows | Where-Object { $_.FolioNum -match '^\d+$' } | ForEach-Object { [int]$_.FolioNum })
    if ($nums.Count -lt $invRows.Count) {
        [System.Windows.Forms.MessageBox]::Show($form, 'Faltan folios por completar en el mes origen.', 'Aviso', 'OK', 'Warning') | Out-Null; return
    }
    $maxFolio = ($nums | Measure-Object -Maximum).Maximum
    $startFolio = Get-DesiredStartFolio ($maxFolio + 1)
    $endFolio = $startFolio + $invRows.Count - 1
    $dups = @($nums | Group-Object | Where-Object { $_.Count -gt 1 })

    $porCrear = @($script:allGridItems | Where-Object { $_.Estado -ne 'YA EXISTE' }).Count
    $yaExisten = $script:allGridItems.Count - $porCrear
    if ($porCrear -eq 0) {
        [System.Windows.Forms.MessageBox]::Show($form, "Todos los certificados de $mDest $aDest ($yaExisten) ya existen.", 'Listo', 'OK', 'Information') | Out-Null; return
    }

    $dupWarn = if ($dups.Count -gt 0) { "`r`nAVISO: El mes origen tenia $($dups.Count) folios repetidos; los nuevos seran 100% unicos." } else { '' }
    $ans = [System.Windows.Forms.MessageBox]::Show($form, "¿Crear certificados de $mDest $aDest?`r`n- Validez: 01 $mDest $aDest al 15 $mHasta $aHasta`r`n- Folios: $(Format-Folio $startFolio) al $(Format-Folio $endFolio)`r`n- Por crear: $porCrear (Ya existen: $yaExisten)$dupWarn", "Confirmar $mDest $aDest", 'YesNo', 'Question')
    if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor; Set-AllButtonsEnabled $false
    $totalDocs = $script:allGridItems.Count
    $prog.Minimum = 0; $prog.Maximum = $totalDocs; $prog.Value = 0
    $swGen = [System.Diagnostics.Stopwatch]::StartNew()

    try {
        Set-BusyBanner "Iniciando Word para crear $mDest $aDest..." 0 $totalDocs
        $cbGen = {
            param($idx, $tot, $rel)
            $pct = [int](($idx / [double]$tot) * 100)
            $elap = $swGen.Elapsed.ToString('mm\:ss')
            Set-BusyBanner "Creando y verificando $idx de $tot ($pct%) [$elap]: $(Split-Path $rel -Leaf)" $idx $tot
            if ($idx -ge 1 -and $idx -le $grid.Rows.Count) {
                $grid.Rows[$idx - 1].Cells['Estado'].Value = 'PROCESANDO...'
                $grid.FirstDisplayedScrollingRowIndex = [Math]::Max(0, $idx - 5)
            }
        }
        & (Join-Path $tools 'generar-mes.ps1') -Origen $mOrig -OrigenAnio $aOrig -Destino $mDest -DestinoAnio $aDest -HastaMes $mHasta -HastaAnio $aHasta -FolioInicial $startFolio -Raiz $script:raiz -PermitirDuplicadosOrigen -OnProgress $cbGen | Out-Null
        $swGen.Stop()
        $duracionStr = Format-Duration $swGen.Elapsed
        $script:lastTimeText = $duracionStr

        $logPath = Join-Path $tools ("log-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)
        $creadosNuevos = 0; $saltados = 0; $erroresList = @()
        if (Test-Path -LiteralPath $logPath) {
            $lrows = @(Import-Csv -LiteralPath $logPath | Where-Object { $_.DestPath -and $_.DestPath.StartsWith($script:raiz, [System.StringComparison]::OrdinalIgnoreCase) })
            $creadosNuevos = @($lrows | Where-Object { $_.Status -eq 'CREATED-OK' }).Count
            $saltados = @($lrows | Where-Object { $_.Status -eq 'SKIP-ya-existe' }).Count
            $erroresList = @($lrows | Where-Object { $_.Status -eq 'ERROR' })
            $newInvPath = Join-Path $tools ("inventario-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)
            if ($erroresList.Count -eq 0 -and $saltados -eq 0 -and $creadosNuevos -eq $totalDocs) {
                $newInvRows = foreach ($lr in $lrows) {
                    [pscustomobject]@{
                        Path = $lr.DestPath; Rel = $lr.DestPath.Substring($script:raiz.Length); FileName = $lr.Dest
                        FolioRaw = $lr.NewFolio; FolioNum = ($lr.NewFolio -replace '\.', '')
                        Desde = "Desde el 01 de $mDest $aDest"; Hasta = "Hasta el 15 de $mHasta $aHasta"; MesLabel = "$mDest / $aDest"; Error = ''
                    }
                }
                $newInvRows | Export-Csv -LiteralPath $newInvPath -NoTypeInformation -Encoding UTF8
            } elseif (Test-Path -LiteralPath $newInvPath) { Remove-Item -LiteralPath $newInvPath -Force -ErrorAction SilentlyContinue }
        }
        $prog.Value = $totalDocs
        Load-SimulationGrid $false $false
        Set-IdleBanner "Terminado en $duracionStr · Creados: $creadosNuevos | Ya existian: $saltados | Errores: $($erroresList.Count)"
        $summaryMsg = "Certificados de $mDest $aDest finalizados.`r`n- Creados nuevos: $creadosNuevos`r`n- Ya existian: $saltados`r`n- Errores: $($erroresList.Count)`r`n- Tiempo total (generacion y verificacion): $duracionStr"
        [System.Windows.Forms.MessageBox]::Show($form, $summaryMsg, 'Proceso Completado', 'OK', $(if ($erroresList.Count -gt 0) { 'Warning' } else { 'Information' })) | Out-Null
    } catch {
        Set-IdleBanner "Error: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show($form, "Error:`r`n$($_.Exception.Message)", 'Error', 'OK', 'Error') | Out-Null
    } finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default; Set-AllButtonsEnabled $true
    }
})

$btnDeshacer.Add_Click({
    if (-not $script:raiz) { return }
    $mOrig = [string]$cmbMes.SelectedItem; $aOrig = [int]$numAnio.Value
    $next1 = Get-NextMonth $mOrig $aOrig; $mDest = $next1.Mes; $aDest = $next1.Anio
    $logPath = Join-Path $tools ("log-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)
    if (-not (Test-Path -LiteralPath $logPath)) {
        [System.Windows.Forms.MessageBox]::Show($form, "No hay registro de creacion para $mDest $aDest.", 'Aviso', 'OK', 'Information') | Out-Null; return
    }
    $toDelete = @(Import-Csv -LiteralPath $logPath | Where-Object { $_.Status -match '^CREATED' -and $_.DestPath -and $_.DestPath.StartsWith($script:raiz, [System.StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $_.DestPath) })
    if ($toDelete.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show($form, "No se encontraron archivos creados de $mDest $aDest.", 'Aviso', 'OK', 'Information') | Out-Null; return
    }
    if (Confirm-DoubleVerification $mDest $aDest $toDelete.Count) {
        foreach ($item in $toDelete) { Remove-Item -LiteralPath $item.DestPath -Force -ErrorAction SilentlyContinue }
        Remove-Item -LiteralPath $logPath -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath (Join-Path $tools ("inventario-{0}-{1}.csv" -f $mDest.ToLowerInvariant(), $aDest)) -Force -ErrorAction SilentlyContinue
        Load-SimulationGrid $false $false
        [System.Windows.Forms.MessageBox]::Show($form, "Eliminados $($toDelete.Count) certificados de $mDest $aDest.", 'Deshacer completado', 'OK', 'Information') | Out-Null
    }
})

$addCompanyHandler = {
    $res = Show-NewCompanyOrBranchDialog ([string]$cmbMes.SelectedItem) ([int]$numAnio.Value)
    if ($res) {
        Load-SimulationGrid $false $true
        [System.Windows.Forms.MessageBox]::Show($form, "Creado con exito!`r`nCarpeta: $($res.CarpetaCreada)`r`nFolio: $($res.FolioAsignado)", 'Listo', 'OK', 'Information') | Out-Null
    }
}
$btnNuevaEmpQuick.Add_Click($addCompanyHandler)
$btnEmpAddBig.Add_Click($addCompanyHandler)

$btnNormPlan.Add_Click({
    if (-not $script:raiz) { return }
    $txtEmpOut.Text = "Ejecutando auditoria de carpetas en $($script:raiz)...`r`n"
    [System.Windows.Forms.Application]::DoEvents()
    $out = & (Join-Path $tools 'normalizar-carpetas.ps1') -Raiz $script:raiz *>&1 | Out-String
    $txtEmpOut.Text = $out
})

# -------- EVENTOS VISTA DRIVE Y CORREO --------
function Append-CloudLog([string]$msg) {
    $txtCloudLog.AppendText("[$(Get-Date -Format 'HH:mm:ss')] $msg`r`n")
    $txtCloudLog.SelectionStart = $txtCloudLog.TextLength
    $txtCloudLog.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}

$btnOpenDriveWeb.Add_Click({ Start-Process $script:driveFolderUrl })

$btnGuideOAuth.Add_Click({ Show-GoogleCloudGuideDialog })

$btnImportCreds.Add_Click({
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    $ofd.Title = 'Seleccionar archivo client_secret_*.json de Google Cloud'
    $ofd.Filter = 'Credenciales OAuth Google (*.json)|*.json'
    if ($ofd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            & $respaldoScript -Accion ImportarCredenciales -CredentialsJsonPath $ofd.FileName | Out-Null
            Append-CloudLog "Credenciales OAuth 2.0 importadas y cifradas con Windows DPAPI."
            Refresh-CloudStatus
            [System.Windows.Forms.MessageBox]::Show($form, "Credenciales cargadas y cifradas correctamente.`r`nAhora pulse 'Conectar Google' en el Paso 2.", 'Listo', 'OK', 'Information') | Out-Null
        } catch {
            Append-CloudLog "ERROR importando credenciales: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show($form, "Error al cargar archivo JSON:`r`n$($_.Exception.Message)", 'Error', 'OK', 'Error') | Out-Null
        }
    }
})

$btnConnectGoogle.Add_Click({
    $btnConnectGoogle.Enabled = $false; $btnImportCreds.Enabled = $false; $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        Append-CloudLog 'Iniciando autorizacion OAuth 2.0 + PKCE (permisos minimos: drive.file + gmail.send)...'
        $cb = { param($st,$pct,$det); $progCloud.Value = [Math]::Min($pct,100); Append-CloudLog "$st ($pct%): $det" }
        & $respaldoScript -Accion ConectarGoogle -OnProgress $cb | Out-Null
        Refresh-CloudStatus
        [System.Windows.Forms.MessageBox]::Show($form, "¡Cuenta de Google conectada de forma segura (OAuth 2.0 + PKCE)!`r`n`r`nPermisos otorgados:`r`n- drive.file (solo archivos subidos por esta app)`r`n- gmail.send (solo envio de correos, sin lectura de bandeja)", 'Conectado', 'OK', 'Information') | Out-Null
    } catch {
        Append-CloudLog "ERROR OAuth: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show($form, "No se pudo conectar la cuenta de Google:`r`n$($_.Exception.Message)", 'Error', 'OK', 'Error') | Out-Null
    } finally {
        $btnConnectGoogle.Enabled = $true; $btnImportCreds.Enabled = $true; $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
})

$btnRevokeGoogle.Add_Click({
    $ans = [System.Windows.Forms.MessageBox]::Show($form, "¿Revocar el acceso OAuth 2.0 en Google y eliminar los tokens guardados en este PC?", 'Revocar Acceso', 'YesNo', 'Question')
    if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    try {
        & $respaldoScript -Accion DesconectarGoogle | Out-Null
        Append-CloudLog 'Sesion OAuth revocada en Google y tokens locales eliminados.'
        Refresh-CloudStatus
        [System.Windows.Forms.MessageBox]::Show($form, 'Acceso revocado y tokens eliminados correctamente.', 'Desconectado', 'OK', 'Information') | Out-Null
    } catch {
        Append-CloudLog "ERROR revocando: $($_.Exception.Message)"
    }
})

$btnTestMail.Add_Click({
    $btnTestMail.Enabled = $false; $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        Append-CloudLog 'Enviando correo de prueba a parra2002@gmail.com...'
        & $respaldoScript -Accion ProbarCorreo -Destinatario 'parra2002@gmail.com' | Out-Null
        Append-CloudLog 'Correo de prueba enviado correctamente a parra2002@gmail.com.'
        [System.Windows.Forms.MessageBox]::Show($form, 'Correo de prueba enviado correctamente a parra2002@gmail.com. Revisa tu bandeja de entrada.', 'Correo Enviado', 'OK', 'Information') | Out-Null
    } catch {
        Append-CloudLog "ERROR correo: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show($form, "Error al enviar correo de prueba:`r`n$($_.Exception.Message)", 'Error', 'OK', 'Error') | Out-Null
    } finally {
        $btnTestMail.Enabled = $true; $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
})

$btnOpenBackups.Add_Click({
    $bDir = Join-Path $tools 'respaldos'
    if (-not (Test-Path -LiteralPath $bDir)) { New-Item -ItemType Directory -Path $bDir -Force | Out-Null }
    Start-Process explorer.exe -ArgumentList "`"$bDir`""
})

$btnRunCloud.Add_Click({
    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) {
        [System.Windows.Forms.MessageBox]::Show($form, 'Primero seleccione la carpeta de certificados.', 'Sin carpeta', 'OK', 'Warning') | Out-Null; return
    }
    $destMail = if ($rbToPapa.Checked) { 'fumiclean@gmail.com' } else { 'parra2002@gmail.com' }
    $zipName = $txtZipName.Text.Trim()
    if (-not $zipName) { $zipName = "$(Split-Path $script:raiz -Leaf) - $(Get-Date -Format 'yyyy-MM-dd').zip" }

    $modoDesc = if ($chkSoloZip.Checked) {
        "SOLO crear copia limpia y archivo .ZIP local ($zipName)."
    } else {
        "1. Crear copia limpia de: $(Split-Path $script:raiz -Leaf)`r`n2. Comprimir en: $zipName`r`n3. Subir a Google Drive (carpeta CERTIFICADOS PAPA)`r`n4. Enviar correo con enlace de descarga a: $destMail"
    }
    $ans = [System.Windows.Forms.MessageBox]::Show($form, "¿Confirmar proceso de respaldo?`r`n`r`n$modoDesc", 'Confirmar Respaldo y Envio', 'YesNo', 'Question')
    if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    $btnRunCloud.Enabled = $false; $btnConnectGoogle.Enabled = $false; $btnImportCreds.Enabled = $false
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $progCloud.Value = 0
    $swCloud = [System.Diagnostics.Stopwatch]::StartNew()
    Append-CloudLog "=== Iniciando respaldo ($zipName) -> Destinatario: $destMail ==="

    try {
        $cb = {
            param($stage, $pct, $detail)
            $progCloud.Value = [Math]::Min([Math]::Max($pct, 0), 100)
            $elap = $swCloud.Elapsed.ToString('mm\:ss')
            Append-CloudLog "[$stage $pct% | $elap] $detail"
        }
        $asuntoMail = $txtEmailSubj.Text.Trim()
        if (-not $asuntoMail) { $asuntoMail = "Certificados Mensuales - $(Split-Path $script:raiz -Leaf)" }
        $resumen = "$($kpi1.Val.Text) ($($kpi1.Sub.Text)) | $($kpi2.Val.Text) ($($kpi2.Sub.Text))"
        $res = & $respaldoScript `
            -Accion RespaldarYEnviar `
            -Raiz $script:raiz `
            -NombreZip $zipName `
            -Destinatario $destMail `
            -Asunto $asuntoMail `
            -ResumenMes $resumen `
            -SoloZip:($chkSoloZip.Checked) `
            -ConservarZipLocal:($chkKeepLocalZip.Checked) `
            -OnProgress $cb

        $swCloud.Stop()
        $durStr = Format-Duration $swCloud.Elapsed
        $script:lastTimeText = $durStr
        $kpi4.Val.Text = $durStr
        Append-CloudLog "=== COMPLETADO en $durStr | ZIP: $($res.ZipSizeMB) MB | Link: $($res.DriveLink) ==="

        $msgOk = "¡Respaldo completado con exito!`r`n`r`n- Archivo: $($res.ZipName) ($($res.ZipSizeMB) MB, $($res.TotalFiles) archivos)`r`n- Tiempo total: $durStr"
        if ($res.DriveLink) { $msgOk += "`r`n- Enlace Drive: $($res.DriveLink)" }
        if ($res.EmailSent) { $msgOk += "`r`n- Correo enviado a: $($res.Destinatario)" }
        [System.Windows.Forms.MessageBox]::Show($form, $msgOk, 'Respaldo Completado', 'OK', 'Information') | Out-Null
    } catch {
        Append-CloudLog "ERROR: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show($form, "Error en el proceso:`r`n`r`n$($_.Exception.Message)", 'Error', 'OK', 'Error') | Out-Null
    } finally {
        $btnRunCloud.Enabled = $true; $btnConnectGoogle.Enabled = $true; $btnImportCreds.Enabled = $true
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
})

# ==================== ACTUALIZACIONES (MODO A - BANNER DISCRETO) ====================
function Show-UpdateBanner($updInfo) {
    if (-not $updInfo -or -not $updInfo.Disponible) { return }
    $script:pendingUpdate = $updInfo
    $shortTitle = if ($updInfo.Titulo -and $updInfo.Titulo.Length -gt 64) { $updInfo.Titulo.Substring(0, 64) + '...' } else { $updInfo.Titulo }
    $lblUpdateBanner.Text = "Nueva actualizacion en maxi-personal ($($updInfo.VersionRemota)): $shortTitle"
    $pnlUpdateBanner.Visible = $true
}

function Start-BackgroundUpdateCheck([bool]$manual = $false) {
    if (-not (Test-Path -LiteralPath $actualizadorScript)) { return }
    if ($manual) { $btnCheckUpdate.Text = '   Buscando...'; $btnCheckUpdate.Enabled = $false }

    $ps = [powershell]::Create()
    [void]$ps.AddScript({
        param($scriptPath)
        & $scriptPath -Accion Comprobar -Canal 'maxi-personal' -TimeoutSec 6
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
            $btnCheckUpdate.Text = '   Buscar actualizaciones'
            $btnCheckUpdate.Enabled = $true
        }
        if ($res -and $res.Disponible) {
            Show-UpdateBanner $res
        } elseif ($st.Manual) {
            if ($res -and $res.Error) {
                [System.Windows.Forms.MessageBox]::Show($form, "No se pudo consultar GitHub:`r`n$($res.Error)", 'Actualizaciones', 'OK', 'Warning') | Out-Null
            } else {
                $verLoc = if ($res) { $res.VersionLocal } else { 'actual' }
                [System.Windows.Forms.MessageBox]::Show($form, "Tu version personal (maxi-personal) ya esta al dia ($verLoc).", 'Sin actualizaciones', 'OK', 'Information') | Out-Null
            }
        }
    })
    $tmr.Start()
}

$btnCheckUpdate.Add_Click({ Start-BackgroundUpdateCheck $true })
$btnDismissUpdate.Add_Click({ $pnlUpdateBanner.Visible = $false })
$btnViewUpdate.Add_Click({
    $url = if ($script:pendingUpdate -and $script:pendingUpdate.HtmlUrl) { $script:pendingUpdate.HtmlUrl } else { 'https://github.com/T0G0D-ED/script-certificados/commits/maxi-personal' }
    Start-Process $url
})
$btnDoUpdate.Add_Click({
    if (-not $script:pendingUpdate) { return }
    $u = $script:pendingUpdate
    $modo = if ($u.Metodo -eq 'git') { 'git pull origin maxi-personal' } else { 'descarga directa desde GitHub (conservando tus datos y configuracion)' }
    $ans = [System.Windows.Forms.MessageBox]::Show(
        $form,
        "¿Actualizar ahora a $($u.VersionRemota)?`r`n`r`nCambio: $($u.Titulo)`r`nMetodo: $modo`r`n`r`nTus certificados, inventarios y credenciales de Drive/Gmail NO se modificaran. La aplicacion se reiniciara al terminar.",
        'Actualizar Aplicacion',
        'YesNo',
        'Question'
    )
    if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    $btnDoUpdate.Enabled = $false; $btnDoUpdate.Text = 'Actualizando...'
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    [System.Windows.Forms.Application]::DoEvents()
    try {
        $r = & $actualizadorScript -Accion Aplicar -Canal 'maxi-personal'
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

# ==================== INICIALIZACION ====================
Apply-Theme $script:darkMode
Switch-View 'Certificados'

$form.Add_Shown({
    try {
        $consolePtr = [Console.Win32]::GetConsoleWindow()
        if ($consolePtr -ne [IntPtr]::Zero) { [void][Console.Win32]::ShowWindow($consolePtr, 0) }
    } catch {}
    $form.WindowState = [System.Windows.Forms.FormWindowState]::Normal
    $form.TopMost = $true; $form.Activate(); $form.TopMost = $false
    [System.Windows.Forms.Application]::DoEvents()

    Start-BackgroundUpdateCheck $false

    if (-not $script:raiz -or -not (Test-Path -LiteralPath $script:raiz)) {
        [System.Windows.Forms.MessageBox]::Show($form, "Bienvenido.`r`nSeleccione la carpeta donde tiene guardados sus certificados.", 'Seleccionar Carpeta', 'OK', 'Information') | Out-Null
        $sel = Select-CertificatesFolder $proj
        if ($sel) { $script:raiz = $sel }
        else { $script:suppressEvents = $false; Set-IdleBanner "Sin carpeta seleccionada. Use 'Cambiar Carpeta...' en la barra lateral."; return }
    } else {
        $resolvedRoot = Resolve-RealCertificatesRoot $script:raiz
        if ($resolvedRoot -and $resolvedRoot -ne $script:raiz) {
            $script:raiz = $resolvedRoot
            [IO.File]::WriteAllText($configFile, $script:raiz, (New-Object Text.UTF8Encoding($false)))
        }
    }
    if ($script:raiz) {
        $txtZipName.Text = "$(Split-Path $script:raiz -Leaf) - $(Get-Date -Format 'yyyy-MM-dd').zip"
    }
    Select-DetectedMonthAndLoad $true
    Refresh-CloudStatus
    $script:suppressEvents = $false
})

[void]$form.ShowDialog()
