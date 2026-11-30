param(
    [ValidateSet('Comprobar','Aplicar')]
    [string]$Accion = 'Comprobar',
    [ValidateSet('main','maxi-personal')]
    [string]$Canal = 'main',
    [string]$RepoOwner = 'T0G0D-ED',
    [string]$RepoName = 'script-certificados',
    [int]$TimeoutSec = 6
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

$tools = $PSScriptRoot
$proj = Split-Path $tools -Parent
$versionFile = Join-Path $tools 'version.json'
$headers = @{ 'User-Agent' = 'Generador-Certificados-Updater/1.2' }

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Read-VersionInfo() {
    $def = [ordered]@{
        canal = $Canal
        version = if ($Canal -eq 'main') { 'v1.2.0' } else { 'personal' }
        commit = ''
    }
    if (Test-Path -LiteralPath $versionFile) {
        try {
            $obj = Get-Content -Raw -LiteralPath $versionFile | ConvertFrom-Json
            if ($obj.canal) { $def.canal = [string]$obj.canal }
            if ($obj.version) { $def.version = [string]$obj.version }
            if ($obj.commit) { $def.commit = [string]$obj.commit }
        } catch {}
    }
    return [pscustomobject]$def
}

function Save-VersionInfo([string]$canalName, [string]$ver, [string]$sha) {
    $obj = [ordered]@{
        canal = $canalName
        version = $ver
        commit = $sha
    }
    $json = $obj | ConvertTo-Json -Depth 3
    [System.IO.File]::WriteAllText($versionFile, $json, (New-Object System.Text.UTF8Encoding($false)))
}

function Parse-SemVer([string]$tag) {
    if (-not $tag) { return $null }
    $clean = ($tag.Trim() -replace '^[vV]', '')
    if ($clean -match '^(\d+)(?:\.(\d+))?(?:\.(\d+))?') {
        $maj = [int]$Matches[1]
        $min = if ($Matches[2]) { [int]$Matches[2] } else { 0 }
        $pat = if ($Matches[3]) { [int]$Matches[3] } else { 0 }
        return (New-Object System.Version($maj, $min, $pat))
    }
    return $null
}

function Test-IsGitWorkspace() {
    if (-not (Test-Path -LiteralPath (Join-Path $proj '.git'))) { return $false }
    $gitCmd = Get-Command git -ErrorAction SilentlyContinue
    return ($null -ne $gitCmd)
}

function Invoke-GitSafe([string[]]$gitArgs) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = 'git'
    $psi.Arguments = (@('-C', "`"$proj`"") + $gitArgs) -join ' '
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $p = [System.Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEnd()
    $err = $p.StandardError.ReadToEnd()
    $p.WaitForExit()
    return [pscustomobject]@{ ExitCode = $p.ExitCode; StdOut = $out.Trim(); StdErr = $err.Trim() }
}

function Check-Update() {
    $local = Read-VersionInfo
    try {
        if ($Canal -eq 'main') {
            $url = "https://api.github.com/repos/$RepoOwner/$RepoName/releases/latest"
            $rel = Invoke-RestMethod -Uri $url -Headers $headers -TimeoutSec $TimeoutSec -UseBasicParsing
            $remoteTag = [string]$rel.tag_name
            $vLocal = Parse-SemVer $local.version
            $vRemote = Parse-SemVer $remoteTag
            $isNewer = $false
            if ($vRemote -and $vLocal) {
                $isNewer = ($vRemote -gt $vLocal)
            } elseif ($remoteTag -and ($remoteTag -ne $local.version)) {
                $isNewer = $true
            }

            $dlUrl = "https://github.com/$RepoOwner/$RepoName/archive/refs/heads/main.zip"
            if ($rel.assets) {
                $asset = $rel.assets | Where-Object { $_.name -eq 'Generador-Certificados-App.zip' } | Select-Object -First 1
                if ($asset -and $asset.browser_download_url) { $dlUrl = [string]$asset.browser_download_url }
            }

            $title = if ($rel.name) { [string]$rel.name } else { "Version $remoteTag" }
            $notes = if ($rel.body) { ([string]$rel.body).Trim() } else { '' }
            return [pscustomobject]@{
                Disponible = $isNewer
                Canal = 'main'
                Metodo = 'release'
                VersionLocal = $local.version
                VersionRemota = $remoteTag
                RemoteSha = ''
                Titulo = $title
                Notas = $notes
                DownloadUrl = $dlUrl
                HtmlUrl = [string]$rel.html_url
                Error = ''
            }
        } else {
            # Canal maxi-personal: detecta via Git local o Commit SHA remoto
            $url = "https://api.github.com/repos/$RepoOwner/$RepoName/commits/$Canal"
            $c = Invoke-RestMethod -Uri $url -Headers $headers -TimeoutSec $TimeoutSec -UseBasicParsing
            $remoteSha = [string]$c.sha
            $remoteShort = if ($remoteSha.Length -ge 7) { $remoteSha.Substring(0, 7) } else { $remoteSha }
            $firstLine = (([string]$c.commit.message) -split "`r?`n")[0].Trim()
            $zipUrl = "https://github.com/$RepoOwner/$RepoName/archive/refs/heads/$Canal.zip"

            $isGit = Test-IsGitWorkspace
            if ($isGit) {
                $curHead = Invoke-GitSafe @('rev-parse', 'HEAD')
                $localSha = if ($curHead.ExitCode -eq 0) { $curHead.StdOut } else { '' }
                $localShort = if ($localSha.Length -ge 7) { $localSha.Substring(0, 7) } else { 'local' }
                $hasUpdate = $false
                if ($localSha -and $remoteSha -and ($localSha -ne $remoteSha)) {
                    # Si el commit remoto ya es ancestro de HEAD, estamos adelantados localmente -> no pedir update
                    $anc = Invoke-GitSafe @('merge-base', '--is-ancestor', $remoteSha, 'HEAD')
                    $hasUpdate = ($anc.ExitCode -ne 0)
                }
                return [pscustomobject]@{
                    Disponible = $hasUpdate
                    Canal = $Canal
                    Metodo = 'git'
                    VersionLocal = $localShort
                    VersionRemota = $remoteShort
                    RemoteSha = $remoteSha
                    Titulo = $firstLine
                    Notas = [string]$c.commit.message
                    DownloadUrl = $zipUrl
                    HtmlUrl = [string]$c.html_url
                    Error = ''
                }
            } else {
                $localSha = [string]$local.commit
                $localShort = if ($localSha.Length -ge 7) { $localSha.Substring(0, 7) } else { 'sin-registro' }
                $hasUpdate = ($remoteSha -and ($localSha -ne $remoteSha))
                return [pscustomobject]@{
                    Disponible = $hasUpdate
                    Canal = $Canal
                    Metodo = 'zip'
                    VersionLocal = $localShort
                    VersionRemota = $remoteShort
                    RemoteSha = $remoteSha
                    Titulo = $firstLine
                    Notas = [string]$c.commit.message
                    DownloadUrl = $zipUrl
                    HtmlUrl = [string]$c.html_url
                    Error = ''
                }
            }
        }
    } catch {
        return [pscustomobject]@{
            Disponible = $false
            Canal = $Canal
            Metodo = if ($Canal -eq 'main') { 'release' } else { 'zip' }
            VersionLocal = $local.version
            VersionRemota = ''
            RemoteSha = ''
            Titulo = ''
            Notas = ''
            DownloadUrl = ''
            HtmlUrl = "https://github.com/$RepoOwner/$RepoName"
            Error = $_.Exception.Message
        }
    }
}

function Apply-ZipUpdate($info) {
    $tempZip = Join-Path $env:TEMP ("cert_upd_" + [guid]::NewGuid().ToString('N') + '.zip')
    $tempExt = Join-Path $env:TEMP ("cert_upd_ext_" + [guid]::NewGuid().ToString('N'))
    try {
        Invoke-WebRequest -Uri $info.DownloadUrl -Headers $headers -OutFile $tempZip -TimeoutSec 45 -UseBasicParsing
        Unblock-File -LiteralPath $tempZip -ErrorAction SilentlyContinue
        [System.IO.Compression.ZipFile]::ExtractToDirectory($tempZip, $tempExt)

        # Detectar si el zip trae carpeta raiz envuelta (archive/refs/heads/*.zip) o plano (Release zip)
        $srcRoot = $tempExt
        if (-not (Test-Path -LiteralPath (Join-Path $srcRoot '_herramientas'))) {
            $sub = Get-ChildItem -LiteralPath $tempExt -Directory | Select-Object -First 1
            if ($sub -and (Test-Path -LiteralPath (Join-Path $sub.FullName '_herramientas'))) {
                $srcRoot = $sub.FullName
            }
        }
        $srcTools = Join-Path $srcRoot '_herramientas'
        if (-not (Test-Path -LiteralPath $srcTools)) {
            throw 'El paquete descargado no contiene la carpeta _herramientas.'
        }

        # Copiar solo archivos de codigo de _herramientas (preservando mi-config.json, google-oauth-secure.json, rclone.conf, bin/, respaldos/, CSVs)
        $protectedNames = @('mi-config.json', 'google-oauth-secure.json', 'rclone.conf')
        Get-ChildItem -LiteralPath $srcTools -File | ForEach-Object {
            if ($protectedNames -contains $_.Name.ToLowerInvariant()) { return }
            if ($_.Extension -in @('.csv', '.zip')) { return }
            $dest = Join-Path $tools $_.Name
            if ($_.Extension -eq '.ps1') {
                $txt = [System.IO.File]::ReadAllText($_.FullName, [System.Text.Encoding]::UTF8)
                [System.IO.File]::WriteAllText($dest, $txt, (New-Object System.Text.UTF8Encoding($true)))
            } else {
                Copy-Item -LiteralPath $_.FullName -Destination $dest -Force
            }
            Unblock-File -LiteralPath $dest -ErrorAction SilentlyContinue
        }

        # Copiar archivos raiz seguros si vienen en el paquete (sin tocar carpetas de certificados)
        foreach ($rootFile in @('Abrir-Generador-Certificados.bat', 'README.md', 'instalar.ps1')) {
            $rfSrc = Join-Path $srcRoot $rootFile
            if (Test-Path -LiteralPath $rfSrc) {
                $rfDst = Join-Path $proj $rootFile
                Copy-Item -LiteralPath $rfSrc -Destination $rfDst -Force
                Unblock-File -LiteralPath $rfDst -ErrorAction SilentlyContinue
            }
        }

        # Guardar nueva version / commit instalado
        $newVer = if ($info.Canal -eq 'main' -and $info.VersionRemota) { $info.VersionRemota } else { 'personal' }
        $newSha = if ($info.RemoteSha) { $info.RemoteSha } else { '' }
        Save-VersionInfo $info.Canal $newVer $newSha

        # Si es maxi-personal y existe icono-maxi.ico, actualizar icono de los accesos directos existentes
        if ($info.Canal -eq 'maxi-personal') {
            $maxiIco = Join-Path $tools 'icono-maxi.ico'
            if (Test-Path -LiteralPath $maxiIco) {
                try {
                    $desktop = [Environment]::GetFolderPath('Desktop')
                    $wsh = New-Object -ComObject WScript.Shell
                    foreach ($lnk in @(
                        (Join-Path $desktop 'Generador de Certificados (Maxi).lnk'),
                        (Join-Path $proj 'Abrir Generador de Certificados (Maxi).lnk')
                    )) {
                        if (Test-Path -LiteralPath $lnk) {
                            $sc = $wsh.CreateShortcut($lnk)
                            $sc.IconLocation = "$maxiIco,0"
                            $sc.Save()
                        }
                    }
                } catch {}
            }
        }
    } finally {
        Remove-Item -LiteralPath $tempZip -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $tempExt -Recurse -Force -ErrorAction SilentlyContinue
    }
}

if ($Accion -eq 'Comprobar') {
    return (Check-Update)
}

# Accion: Aplicar
$info = Check-Update
if ($info.Error) {
    throw "No se pudo consultar GitHub: $($info.Error)"
}
if (-not $info.Disponible) {
    return [pscustomobject]@{
        Actualizado = $false
        Mensaje = "Ya tienes la ultima version instalada ($($info.VersionLocal))."
        Info = $info
    }
}

if ($info.Metodo -eq 'git') {
    $dirty = Invoke-GitSafe @('status', '--porcelain', '--untracked-files=no')
    if ($dirty.StdOut) {
        throw "Tienes cambios locales sin guardar en tu repositorio Git:`r`n$($dirty.StdOut)`r`nGuarda o haz commit de tus cambios antes de actualizar."
    }
    $pull = Invoke-GitSafe @('pull', '--ff-only', 'origin', $Canal)
    if ($pull.ExitCode -ne 0) {
        throw "No se pudo ejecutar git pull automaticamente:`r`n$($pull.StdErr)"
    }
    return [pscustomobject]@{
        Actualizado = $true
        Mensaje = "Repositorio actualizado por Git al commit $($info.VersionRemota)."
        Info = $info
    }
} else {
    Apply-ZipUpdate $info
    return [pscustomobject]@{
        Actualizado = $true
        Mensaje = "Actualizacion instalada correctamente ($($info.VersionRemota))."
        Info = $info
    }
}
