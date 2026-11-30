# Instalador automatico - Generador Mensual de Certificados (Edicion Personal - Maxi)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Windows.Forms
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

Write-Host "=================================================================" -ForegroundColor Cyan
Write-Host " Instalando Generador de Certificados (Edicion Personal - Maxi)" -ForegroundColor Cyan
Write-Host "=================================================================" -ForegroundColor Cyan

$desktop = [Environment]::GetFolderPath('Desktop')
$installDir = Join-Path $desktop 'Generador-Certificados-Maxi'
$zipUrl = 'https://github.com/T0G0D-ED/script-certificados/archive/refs/heads/maxi-personal.zip'
$apiUrl = 'https://api.github.com/repos/T0G0D-ED/script-certificados/commits/maxi-personal'
$tempZip = Join-Path $env:TEMP ("Generador-Certificados-Maxi-" + [guid]::NewGuid().ToString('N') + ".zip")

Write-Host "1. Descargando edicion personal (rama maxi-personal) desde GitHub..."
Invoke-WebRequest -Uri $zipUrl -OutFile $tempZip -UseBasicParsing
Unblock-File -LiteralPath $tempZip -ErrorAction SilentlyContinue

$remoteSha = ''
try {
    $c = Invoke-RestMethod -Uri $apiUrl -Headers @{ 'User-Agent' = 'Generador-Certificados-Installer/1.2' } -TimeoutSec 6 -UseBasicParsing
    if ($c.sha) { $remoteSha = [string]$c.sha }
} catch {}

Write-Host "2. Instalando en: $installDir"
if (-not (Test-Path -LiteralPath $installDir)) {
    New-Item -ItemType Directory -Path $installDir -Force | Out-Null
}
$tempExtract = Join-Path $env:TEMP ("cert_extract_maxi_" + [guid]::NewGuid().ToString('N'))
[System.IO.Compression.ZipFile]::ExtractToDirectory($tempZip, $tempExtract)
$srcRoot = $tempExtract
if (-not (Test-Path -LiteralPath (Join-Path $srcRoot '_herramientas'))) {
    $sub = Get-ChildItem -LiteralPath $tempExtract -Directory | Select-Object -First 1
    if ($sub) { $srcRoot = $sub.FullName }
}

$dstTools = Join-Path $installDir '_herramientas'
if (-not (Test-Path -LiteralPath $dstTools)) { New-Item -ItemType Directory -Path $dstTools -Force | Out-Null }

# Copiar solo scripts y recursos sin tocar configuracion/credenciales previas si existian
$protected = @('mi-config.json', 'google-oauth-secure.json', 'rclone.conf')
Get-ChildItem -LiteralPath (Join-Path $srcRoot '_herramientas') -File | ForEach-Object {
    if ($protected -contains $_.Name.ToLowerInvariant()) { return }
    Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $dstTools $_.Name) -Force
}
foreach ($rf in @('Abrir-Generador-Certificados.bat', 'README.md', 'instalar.ps1')) {
    $p = Join-Path $srcRoot $rf
    if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination (Join-Path $installDir $rf) -Force }
}

Remove-Item -LiteralPath $tempExtract -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $tempZip -Force -ErrorAction SilentlyContinue

# Guardar el SHA instalado en version.json para deteccion de actualizaciones
$verJson = [ordered]@{ canal = 'maxi-personal'; version = 'personal'; commit = $remoteSha } | ConvertTo-Json -Depth 3
[System.IO.File]::WriteAllText((Join-Path $dstTools 'version.json'), $verJson, (New-Object System.Text.UTF8Encoding($false)))

# 3. Reescribir scripts localmente con UTF-8 BOM para PowerShell 5.1 y desbloquear
Get-ChildItem -LiteralPath $dstTools -Filter '*.ps1' -File | ForEach-Object {
    $txt = [System.IO.File]::ReadAllText($_.FullName, [System.Text.Encoding]::UTF8)
    Remove-Item -LiteralPath $_.FullName -Force
    [System.IO.File]::WriteAllText($_.FullName, $txt, (New-Object System.Text.UTF8Encoding($true)))
}
Get-ChildItem -LiteralPath $installDir -Recurse -File | ForEach-Object {
    Unblock-File -LiteralPath $_.FullName -ErrorAction SilentlyContinue
}

# 4. Crear Acceso Directo con powershell.exe (firmado por Microsoft) + icono personal (icono-maxi.ico)
$icoPath = Join-Path $dstTools 'icono-maxi.ico'
if (-not (Test-Path -LiteralPath $icoPath)) { $icoPath = Join-Path $dstTools 'icono-certificados.ico' }
$appScript = Join-Path $dstTools 'app-certificados.ps1'
$psSigned = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"

$wsh = New-Object -ComObject WScript.Shell
foreach ($lnkDest in @(
    (Join-Path $desktop 'Generador de Certificados (Maxi).lnk'),
    (Join-Path $installDir 'Abrir Generador de Certificados (Maxi).lnk')
)) {
    $sc = $wsh.CreateShortcut($lnkDest)
    $sc.TargetPath = $psSigned
    $sc.Arguments = "-Sta -NoProfile -ExecutionPolicy Bypass -File `"$appScript`""
    $sc.WorkingDirectory = $installDir
    if (Test-Path -LiteralPath $icoPath) { $sc.IconLocation = "$icoPath,0" }
    $sc.Description = 'Abrir Generador Mensual de Certificados (Edicion Personal - Maxi)'
    $sc.Save()
}

Write-Host ""
Write-Host "INSTALACION COMPLETADA CON EXITO!" -ForegroundColor Green
Write-Host "- Se creo el icono 'Generador de Certificados (Maxi)' en su Escritorio." -ForegroundColor Green
Write-Host "- Incluye deteccion automatica de actualizaciones de la rama maxi-personal." -ForegroundColor Green
Write-Host "- Abriendo la aplicacion..." -ForegroundColor Yellow

Start-Process -FilePath $psSigned -ArgumentList "-Sta -NoProfile -ExecutionPolicy Bypass -File `"$appScript`"" -WorkingDirectory $installDir
