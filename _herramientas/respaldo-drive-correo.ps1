param(
    [ValidateSet('Estado','InstalarRclone','ConectarDrive','GuardarCorreo','ProbarCorreo','RespaldarYEnviar')]
    [string]$Accion = 'Estado',
    [string]$Raiz = '',
    [string]$NombreZip = '',
    [string]$Destinatario = 'parra2002@gmail.com',
    [string]$Asunto = '',
    [string]$ResumenMes = '',
    [string]$GmailFrom = 'parra2002@gmail.com',
    [string]$GmailAppPassword = '',
    [string]$DriveFolderId = '1q9ntLBVal9W9IBVFAgoF66fr4AbVombK',
    [switch]$SoloZip,
    [switch]$ConservarZipLocal,
    [scriptblock]$OnProgress = $null
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$tools = $PSScriptRoot
$binDir = Join-Path $tools 'bin'
$rcloneExe = Join-Path $binDir 'rclone.exe'
$rcloneConf = Join-Path $tools 'rclone.conf'
$cfgPath = Join-Path $tools 'mi-config.json'
$backupDir = Join-Path $tools 'respaldos'

function Get-MyConfig() {
    $def = [ordered]@{
        DriveFolderId = '1q9ntLBVal9W9IBVFAgoF66fr4AbVombK'
        DriveFolderUrl = 'https://drive.google.com/drive/folders/1q9ntLBVal9W9IBVFAgoF66fr4AbVombK'
        GmailFrom = 'parra2002@gmail.com'
        EmailPapa = 'fumiclean@gmail.com'
        EmailPrueba = 'parra2002@gmail.com'
        GmailAppPasswordDpapi = ''
        Theme = 'Light'
    }
    if (Test-Path -LiteralPath $cfgPath) {
        try {
            $loaded = Get-Content -Raw -LiteralPath $cfgPath | ConvertFrom-Json
            foreach ($k in @($def.Keys)) {
                if ($null -ne $loaded.$k -and "$($loaded.$k)" -ne '') {
                    $def[$k] = $loaded.$k
                }
            }
        } catch {}
    }
    return [pscustomobject]$def
}

function Save-MyConfig($cfg) {
    $json = $cfg | ConvertTo-Json -Depth 4
    [System.IO.File]::WriteAllText($cfgPath, $json, (New-Object System.Text.UTF8Encoding($false)))
}

function Get-DecryptedAppPassword($cfg) {
    if (-not $cfg.GmailAppPasswordDpapi) { return '' }
    $sec = ConvertTo-SecureString -String $cfg.GmailAppPasswordDpapi
    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
    try { return [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr) }
    finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
}

function Test-DriveConnected() {
    if (-not (Test-Path -LiteralPath $rcloneExe)) { return $false }
    if (-not (Test-Path -LiteralPath $rcloneConf)) { return $false }
    $txt = Get-Content -Raw -LiteralPath $rcloneConf -ErrorAction SilentlyContinue
    return ($txt -match '\[gdrive_papa\]' -and $txt -match 'token\s*=')
}

function Report-Step([string]$stage, [int]$pct, [string]$detail) {
    Write-Host ("[{0} {1}%] {2}" -f $stage, $pct, $detail)
    if ($OnProgress) { & $OnProgress $stage $pct $detail }
}

function Send-GmailMessage([string]$from, [string]$appPwd, [string]$to, [string]$subject, [string]$htmlBody, [string]$attachPath = '') {
    if (-not $from) { throw 'Falta configurar el correo remitente (parra2002@gmail.com).' }
    if (-not $appPwd) { throw 'Falta configurar la Contrasena de Aplicacion de Gmail. Use el boton "Configurar Correo Gmail".' }
    if (-not $to) { throw 'Falta indicar el correo destinatario.' }

    $msg = New-Object System.Net.Mail.MailMessage
    $msg.From = New-Object System.Net.Mail.MailAddress($from, 'Generador de Certificados - Parra & Mauro')
    $msg.To.Add($to)
    $msg.Subject = $subject
    $msg.SubjectEncoding = [System.Text.Encoding]::UTF8
    $msg.Body = $htmlBody
    $msg.BodyEncoding = [System.Text.Encoding]::UTF8
    $msg.IsBodyHtml = $true

    if ($attachPath -and (Test-Path -LiteralPath $attachPath)) {
        $sizeMB = (Get-Item -LiteralPath $attachPath).Length / 1MB
        if ($sizeMB -le 24) {
            $att = New-Object System.Net.Mail.Attachment($attachPath)
            $msg.Attachments.Add($att)
        }
    }

    $smtp = New-Object System.Net.Mail.SmtpClient('smtp.gmail.com', 587)
    $smtp.EnableSsl = $true
    $smtp.DeliveryMethod = [System.Net.Mail.SmtpDeliveryMethod]::Network
    $smtp.UseDefaultCredentials = $false
    $smtp.Credentials = New-Object System.Net.NetworkCredential($from, ($appPwd -replace '\s+', ''))
    $smtp.Timeout = 60000
    try {
        $smtp.Send($msg)
    } finally {
        $msg.Dispose()
        $smtp.Dispose()
    }
}

$cfg = Get-MyConfig

switch ($Accion) {
    'Estado' {
        return [pscustomobject]@{
            RcloneInstalado = (Test-Path -LiteralPath $rcloneExe)
            DriveConectado = (Test-DriveConnected)
            CorreoConfigurado = (-not [string]::IsNullOrWhiteSpace($cfg.GmailAppPasswordDpapi))
            GmailFrom = $cfg.GmailFrom
            EmailPapa = $cfg.EmailPapa
            EmailPrueba = $cfg.EmailPrueba
            DriveFolderId = $cfg.DriveFolderId
            DriveFolderUrl = $cfg.DriveFolderUrl
            RcloneExe = $rcloneExe
        }
    }

    'InstalarRclone' {
        if (-not (Test-Path -LiteralPath $binDir)) { New-Item -ItemType Directory -Path $binDir -Force | Out-Null }
        if (Test-Path -LiteralPath $rcloneExe) {
            Report-Step 'RCLONE' 100 'rclone.exe ya esta instalado.'
            return $rcloneExe
        }
        Report-Step 'RCLONE' 15 'Descargando rclone oficial para Windows (64-bit)...'
        $url = 'https://downloads.rclone.org/rclone-current-windows-amd64.zip'
        $tmpZip = Join-Path $env:TEMP ("rclone_" + [guid]::NewGuid().ToString('N') + '.zip')
        $tmpDir = Join-Path $env:TEMP ("rclone_ext_" + [guid]::NewGuid().ToString('N'))
        try {
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            Invoke-WebRequest -Uri $url -OutFile $tmpZip -UseBasicParsing
            Report-Step 'RCLONE' 70 'Extrayendo rclone.exe...'
            [System.IO.Compression.ZipFile]::ExtractToDirectory($tmpZip, $tmpDir)
            $found = Get-ChildItem -LiteralPath $tmpDir -Recurse -Filter 'rclone.exe' | Select-Object -First 1
            if (-not $found) { throw 'No se encontro rclone.exe dentro del paquete descargado.' }
            Copy-Item -LiteralPath $found.FullName -Destination $rcloneExe -Force
            Unblock-File -LiteralPath $rcloneExe -ErrorAction SilentlyContinue
            Report-Step 'RCLONE' 100 'rclone.exe instalado correctamente.'
        } finally {
            Remove-Item -LiteralPath $tmpZip -Force -ErrorAction SilentlyContinue
            Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
        }
        return $rcloneExe
    }

    'ConectarDrive' {
        if (-not (Test-Path -LiteralPath $rcloneExe)) {
            & $PSCommandPath -Accion InstalarRclone -OnProgress $OnProgress | Out-Null
        }
        $folderId = if ($DriveFolderId) { $DriveFolderId } else { $cfg.DriveFolderId }
        Report-Step 'DRIVE' 30 'Abriendo navegador para autorizar acceso a Google Drive...'
        # Crea o actualiza el remote gdrive_papa apuntando directamente a la carpeta CERTIFICADOS PAPA
        $proc = Start-Process -FilePath $rcloneExe -ArgumentList @(
            '--config', "`"$rcloneConf`"",
            'config', 'create', 'gdrive_papa', 'drive',
            'scope=drive',
            "root_folder_id=$folderId"
        ) -Wait -PassThru -NoNewWindow
        if ($proc.ExitCode -ne 0 -or -not (Test-DriveConnected)) {
            throw 'No se completo la autorizacion de Google Drive. Intente nuevamente y acepte los permisos en el navegador.'
        }
        $cfg.DriveFolderId = $folderId
        $cfg.DriveFolderUrl = "https://drive.google.com/drive/folders/$folderId"
        Save-MyConfig $cfg
        Report-Step 'DRIVE' 100 'Google Drive conectado correctamente a CERTIFICADOS PAPA.'
        return $true
    }

    'GuardarCorreo' {
        if ($GmailFrom) { $cfg.GmailFrom = $GmailFrom.Trim() }
        if ($GmailAppPassword) {
            $cleanPwd = ($GmailAppPassword -replace '\s+', '')
            $sec = ConvertTo-SecureString -String $cleanPwd -AsPlainText -Force
            $cfg.GmailAppPasswordDpapi = ConvertFrom-SecureString -SecureString $sec
        }
        Save-MyConfig $cfg
        return $true
    }

    'ProbarCorreo' {
        $pwd = if ($GmailAppPassword) { $GmailAppPassword } else { Get-DecryptedAppPassword $cfg }
        $from = if ($GmailFrom) { $GmailFrom } else { $cfg.GmailFrom }
        $html = @"
<div style="font-family:'Segoe UI',Arial,sans-serif;max-width:560px;margin:0 auto;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">
  <div style="background:#1e40af;color:#fff;padding:20px 24px;">
    <h2 style="margin:0;font-size:20px;">Prueba de Correo — Generador de Certificados</h2>
  </div>
  <div style="padding:24px;color:#1e293b;line-height:1.6;">
    <p>Hola! Este es un correo de prueba enviado correctamente desde tu version personal del <strong>Generador Mensual de Certificados</strong>.</p>
    <p style="color:#16a34a;font-weight:bold;">&#10004; Conexion SMTP con Gmail verificada correctamente.</p>
    <p style="font-size:12px;color:#64748b;">Fecha: $(Get-Date -Format 'dd/MM/yyyy HH:mm')</p>
  </div>
</div>
"@
        Send-GmailMessage $from $pwd $Destinatario 'Prueba de conexion - Generador de Certificados' $html
        return $true
    }

    'RespaldarYEnviar' {
        if (-not $Raiz -or -not (Test-Path -LiteralPath $Raiz)) {
            throw 'No se indico una carpeta de certificados valida para respaldar.'
        }
        $Raiz = (Get-Item -LiteralPath $Raiz).FullName.TrimEnd('\')
        $folderLeaf = Split-Path $Raiz -Leaf
        if (-not $NombreZip) {
            $NombreZip = "{0} - {1}.zip" -f $folderLeaf, (Get-Date -Format 'yyyy-MM-dd_HHmm')
        }
        if (-not $NombreZip.EndsWith('.zip', [System.StringComparison]::OrdinalIgnoreCase)) {
            $NombreZip += '.zip'
        }

        if (-not (Test-Path -LiteralPath $backupDir)) { New-Item -ItemType Directory -Path $backupDir -Force | Out-Null }
        $swTotal = [System.Diagnostics.Stopwatch]::StartNew()

        # ---------- PASO 1: Copia limpia de la carpeta ----------
        $copyStage = Join-Path $backupDir ("copia_" + [guid]::NewGuid().ToString('N'))
        $zipPath = Join-Path $backupDir $NombreZip
        if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }

        Report-Step 'COPIA' 2 "Escaneando archivos en $folderLeaf..."
        $allFiles = @(Get-ChildItem -LiteralPath $Raiz -Recurse -File -ErrorAction SilentlyContinue | Where-Object {
            $_.Name -notmatch '^~' -and $_.Extension -ne '.tmp'
        })
        if ($allFiles.Count -eq 0) { throw "No se encontraron archivos para respaldar en $Raiz." }

        $totalFiles = $allFiles.Count
        New-Item -ItemType Directory -Path $copyStage -Force | Out-Null

        try {
            $i = 0
            foreach ($f in $allFiles) {
                $i++
                $rel = $f.FullName.Substring($Raiz.Length).TrimStart('\')
                $dstFile = Join-Path $copyStage $rel
                $dstSub = Split-Path $dstFile -Parent
                if (-not (Test-Path -LiteralPath $dstSub)) { New-Item -ItemType Directory -Path $dstSub -Force | Out-Null }
                Copy-Item -LiteralPath $f.FullName -Destination $dstFile -Force
                if (($i % 25 -eq 0) -or ($i -eq $totalFiles)) {
                    $pct = [int](($i / [double]$totalFiles) * 30)
                    Report-Step 'COPIA' $pct ("Copiando archivos ($i de $totalFiles)...")
                }
            }

            # ---------- PASO 2: Comprimir copia a .ZIP ----------
            Report-Step 'ZIP' 32 "Creando archivo $NombreZip ($totalFiles archivos)..."
            $zipArchive = [System.IO.Compression.ZipFile]::Open($zipPath, [System.IO.Compression.ZipArchiveMode]::Create)
            try {
                $copiedFiles = @(Get-ChildItem -LiteralPath $copyStage -Recurse -File)
                $j = 0
                foreach ($cf in $copiedFiles) {
                    $j++
                    $entryName = ($cf.FullName.Substring($copyStage.Length).TrimStart('\')).Replace('\', '/')
                    [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                        $zipArchive,
                        $cf.FullName,
                        $entryName,
                        [System.IO.Compression.CompressionLevel]::Fastest
                    )
                    if (($j % 20 -eq 0) -or ($j -eq $copiedFiles.Count)) {
                        $pct = 32 + [int](($j / [double]$copiedFiles.Count) * 33)
                        Report-Step 'ZIP' $pct ("Comprimiendo ($j de $($copiedFiles.Count)): $($cf.Name)")
                    }
                }
            } finally {
                $zipArchive.Dispose()
            }
        } finally {
            # Borrar siempre la copia sin comprimir para liberar espacio en disco
            if (Test-Path -LiteralPath $copyStage) {
                Remove-Item -LiteralPath $copyStage -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        $zipSizeMB = [Math]::Round((Get-Item -LiteralPath $zipPath).Length / 1MB, 1)
        Report-Step 'ZIP' 65 ("ZIP creado: $NombreZip ($zipSizeMB MB)")

        $driveLink = ''
        $emailSent = $false

        if (-not $SoloZip) {
            # ---------- PASO 3: Subir .ZIP a Google Drive (CERTIFICADOS PAPA) ----------
            if (-not (Test-DriveConnected)) {
                throw 'Google Drive no esta conectado todavia. Pulse "Conectar Google Drive" una vez y vuelva a intentarlo.'
            }
            Report-Step 'DRIVE' 68 ("Subiendo $NombreZip ($zipSizeMB MB) a Google Drive (CERTIFICADOS PAPA)...")

            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $rcloneExe
            $psi.Arguments = "--config `"$rcloneConf`" copyto `"$zipPath`" `"gdrive_papa:$NombreZip`" --drive-chunk-size 32M --stats 1s --stats-one-line -v"
            $psi.RedirectStandardError = $true
            $psi.RedirectStandardOutput = $false
            $psi.UseShellExecute = $false
            $psi.CreateNoWindow = $true
            $p = New-Object System.Diagnostics.Process
            $p.StartInfo = $psi
            [void]$p.Start()

            $errLog = @()
            while ($null -ne ($line = $p.StandardError.ReadLine())) {
                $errLog += $line
                if ($line -match '(\d+)%') {
                    $upPct = [int]$Matches[1]
                    $barPct = 68 + [int]($upPct * 0.24)
                    $cleanLine = ($line -replace '^\d{4}/\d{2}/\d{2}\s+\d{2}:\d{2}:\d{2}\s+INFO\s*:\s*', '').Trim()
                    Report-Step 'DRIVE' $barPct ("Subiendo a Drive ($upPct%): $cleanLine")
                }
            }
            $p.WaitForExit()
            if ($p.ExitCode -ne 0) {
                $tail = ($errLog | Select-Object -Last 6) -join "`n"
                throw "Error al subir a Google Drive (codigo $($p.ExitCode)): $tail"
            }

            Report-Step 'DRIVE' 93 'Obteniendo enlace directo de descarga desde Google Drive...'
            $linkOut = & $rcloneExe --config "$rcloneConf" link "gdrive_papa:$NombreZip" 2>&1
            if ($LASTEXITCODE -eq 0 -and $linkOut) {
                $driveLink = ($linkOut | Select-Object -First 1).ToString().Trim()
            } else {
                $driveLink = $cfg.DriveFolderUrl
            }

            # ---------- PASO 4: Enviar correo con enlace de descarga ----------
            Report-Step 'CORREO' 96 "Enviando correo a $Destinatario..."
            $pwd = Get-DecryptedAppPassword $cfg
            if (-not $Asunto) {
                $Asunto = "Respaldo Certificados - $NombreZip"
            }
            $resumenHtml = if ($ResumenMes) { "<p><strong>Resumen:</strong> $ResumenMes</p>" } else { '' }
            $attachNote = if ($zipSizeMB -le 24) {
                '<p style="font-size:13px;color:#475569;">El archivo ZIP tambien viene adjunto directamente en este correo.</p>'
            } else {
                "<p style=`"font-size:13px;color:#475569;`">Como el archivo pesa <strong>$zipSizeMB MB</strong> (supera el limite de 25 MB de adjuntos de Gmail), quedo subido en tu carpeta de Google Drive <strong>CERTIFICADOS PAPA</strong> listo para descargar con un clic.</p>"
            }

            $html = @"
<div style="font-family:'Segoe UI',Arial,sans-serif;max-width:600px;margin:0 auto;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;background:#ffffff;">
  <div style="background:linear-gradient(135deg,#1d4ed8,#1e3a8a);color:#ffffff;padding:24px 28px;">
    <h2 style="margin:0;font-size:21px;">Certificados Mensuales — Parra &amp; Mauro Ltda.</h2>
    <p style="margin:6px 0 0 0;opacity:0.9;font-size:14px;">Respaldo actualizado y listo para descargar</p>
  </div>
  <div style="padding:26px 28px;color:#1e293b;line-height:1.6;">
    <p>Hola,</p>
    <p>Se ha generado y subido el respaldo comprimido de los certificados a Google Drive:</p>
    <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:14px 18px;margin:16px 0;">
      <p style="margin:4px 0;"><strong>Archivo:</strong> $NombreZip</p>
      <p style="margin:4px 0;"><strong>Archivos incluidos:</strong> $totalFiles documentos</p>
      <p style="margin:4px 0;"><strong>Tamano comprimido:</strong> $zipSizeMB MB</p>
      <p style="margin:4px 0;"><strong>Fecha:</strong> $(Get-Date -Format 'dd/MM/yyyy HH:mm')</p>
      $resumenHtml
    </div>
    $attachNote
    <div style="text-align:center;margin:26px 0;">
      <a href="$driveLink" style="background:#16a34a;color:#ffffff;text-decoration:none;font-weight:bold;font-size:16px;padding:14px 28px;border-radius:8px;display:inline-block;">
        Descargar Certificados (.ZIP) desde Drive
      </a>
    </div>
    <p style="font-size:12px;color:#64748b;word-break:break-all;">Enlace directo: <a href="$driveLink">$driveLink</a></p>
  </div>
</div>
"@
            $attachIfSmall = if ($zipSizeMB -le 24) { $zipPath } else { '' }
            Send-GmailMessage $cfg.GmailFrom $pwd $Destinatario $Asunto $html $attachIfSmall
            $emailSent = $true

            if (-not $ConservarZipLocal -and (Test-Path -LiteralPath $zipPath)) {
                Remove-Item -LiteralPath $zipPath -Force -ErrorAction SilentlyContinue
            }
        }

        $swTotal.Stop()
        Report-Step 'LISTO' 100 ("Proceso completado en $([int][Math]::Round($swTotal.Elapsed.TotalSeconds)) seg.")

        return [pscustomobject]@{
            ZipPath = $zipPath
            ZipName = $NombreZip
            ZipSizeMB = $zipSizeMB
            TotalFiles = $totalFiles
            DriveLink = $driveLink
            EmailSent = $emailSent
            Destinatario = $Destinatario
            ElapsedSeconds = [int][Math]::Round($swTotal.Elapsed.TotalSeconds)
        }
    }
}
