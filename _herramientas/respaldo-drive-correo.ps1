param(
    [ValidateSet('Estado','ImportarCredenciales','ConectarGoogle','DesconectarGoogle','ProbarCorreo','RespaldarYEnviar')]
    [string]$Accion = 'Estado',
    [string]$CredentialsJsonPath = '',
    [string]$Raiz = '',
    [string]$NombreZip = '',
    [string]$Destinatario = 'parra2002@gmail.com',
    [string]$Asunto = '',
    [string]$ResumenMes = '',
    [switch]$SoloZip,
    [switch]$ConservarZipLocal,
    [scriptblock]$OnProgress = $null
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$tools = $PSScriptRoot
$cfgPath = Join-Path $tools 'mi-config.json'
$secPath = Join-Path $tools 'google-oauth-secure.json'
$backupDir = Join-Path $tools 'respaldos'

# Principio de minimo privilegio:
# - drive.file: SOLO puede crear y administrar archivos/carpetas creados por esta app (NO puede leer ni borrar otros archivos de tu Drive)
# - gmail.send: SOLO puede enviar correos (NO puede leer tu bandeja de entrada ni borrar correos)
$OAUTH_SCOPES = 'https://www.googleapis.com/auth/drive.file https://www.googleapis.com/auth/gmail.send'

function Protect-Dpapi([string]$plain) {
    if ([string]::IsNullOrEmpty($plain)) { return '' }
    $sec = ConvertTo-SecureString -String $plain -AsPlainText -Force
    return (ConvertFrom-SecureString -SecureString $sec)
}

function Unprotect-Dpapi([string]$cipher) {
    if ([string]::IsNullOrWhiteSpace($cipher)) { return '' }
    $sec = ConvertTo-SecureString -String $cipher
    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
    try { return [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr) }
    finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
}

function ConvertTo-Base64Url([byte[]]$bytes) {
    return ([Convert]::ToBase64String($bytes).Replace('+', '-').Replace('/', '_').TrimEnd('='))
}

function New-RandomBase64Url([int]$byteLen = 32) {
    $buf = New-Object byte[] $byteLen
    $rng = New-Object System.Security.Cryptography.RNGCryptoServiceProvider
    try { $rng.GetBytes($buf) } finally { $rng.Dispose() }
    return (ConvertTo-Base64Url $buf)
}

function Get-MyConfig() {
    $def = [ordered]@{
        DriveFolderId = ''
        DriveFolderName = 'CERTIFICADOS PAPA - Respaldos'
        DriveFolderUrl = 'https://drive.google.com/drive/folders/1q9ntLBVal9W9IBVFAgoF66fr4AbVombK'
        EmailPapa = 'fumiclean@gmail.com'
        EmailPrueba = 'parra2002@gmail.com'
        Theme = 'Light'
    }
    if (Test-Path -LiteralPath $cfgPath) {
        try {
            $loaded = Get-Content -Raw -LiteralPath $cfgPath | ConvertFrom-Json
            foreach ($k in @($def.Keys)) {
                if ($null -ne $loaded.$k -and "$($loaded.$k)" -ne '') { $def[$k] = $loaded.$k }
            }
        } catch {}
    }
    return [pscustomobject]$def
}

function Save-MyConfig($cfg) {
    $json = $cfg | ConvertTo-Json -Depth 4
    [System.IO.File]::WriteAllText($cfgPath, $json, (New-Object System.Text.UTF8Encoding($false)))
}

function Get-OAuthStore() {
    $def = [ordered]@{
        ClientId = ''
        ClientSecretDpapi = ''
        RefreshTokenDpapi = ''
        AccessTokenDpapi = ''
        ExpiresAtUtc = ''
        ConnectedAt = ''
        Scopes = $OAUTH_SCOPES
    }
    if (Test-Path -LiteralPath $secPath) {
        try {
            $loaded = Get-Content -Raw -LiteralPath $secPath | ConvertFrom-Json
            foreach ($k in @($def.Keys)) {
                if ($null -ne $loaded.$k) { $def[$k] = [string]$loaded.$k }
            }
        } catch {}
    }
    return [pscustomobject]$def
}

function Save-OAuthStore($st) {
    $json = $st | ConvertTo-Json -Depth 4
    [System.IO.File]::WriteAllText($secPath, $json, (New-Object System.Text.UTF8Encoding($false)))
}

function Report-Step([string]$stage, [int]$pct, [string]$detail) {
    Write-Host ("[{0} {1}%] {2}" -f $stage, $pct, $detail)
    if ($OnProgress) { & $OnProgress $stage $pct $detail }
}

function Get-ValidAccessToken() {
    $st = Get-OAuthStore
    if (-not $st.ClientId) { throw 'Primero cargue su archivo client_secret_*.json de Google Cloud.' }
    if (-not $st.RefreshTokenDpapi) { throw 'Cuenta de Google no conectada. Pulse "2. Conectar Cuenta Google (OAuth 2.0)".' }

    if ($st.AccessTokenDpapi -and $st.ExpiresAtUtc) {
        try {
            $exp = [datetime]::Parse($st.ExpiresAtUtc).ToUniversalTime()
            if ($exp -gt [datetime]::UtcNow.AddMinutes(2)) {
                return (Unprotect-Dpapi $st.AccessTokenDpapi)
            }
        } catch {}
    }

    $refreshTok = Unprotect-Dpapi $st.RefreshTokenDpapi
    $clientSec = Unprotect-Dpapi $st.ClientSecretDpapi
    $body = @{
        client_id     = $st.ClientId
        refresh_token = $refreshTok
        grant_type    = 'refresh_token'
    }
    if ($clientSec) { $body.client_secret = $clientSec }

    $resp = Invoke-RestMethod -Method Post -Uri 'https://oauth2.googleapis.com/token' -Body $body -ContentType 'application/x-www-form-urlencoded' -UseBasicParsing
    if (-not $resp.access_token) { throw 'Google no devolvio un access_token valido al renovar la sesion.' }

    $st.AccessTokenDpapi = Protect-Dpapi ([string]$resp.access_token)
    $secExp = if ($resp.expires_in) { [int]$resp.expires_in } else { 3500 }
    $st.ExpiresAtUtc = [datetime]::UtcNow.AddSeconds($secExp).ToString('o')
    Save-OAuthStore $st
    return [string]$resp.access_token
}

function Ensure-AppDriveFolder([string]$accessToken, $cfg) {
    $hdrs = @{ Authorization = "Bearer $accessToken" }
    if ($cfg.DriveFolderId) {
        try {
            $chk = Invoke-RestMethod -Method Get -Uri "https://www.googleapis.com/drive/v3/files/$($cfg.DriveFolderId)?fields=id,name,trashed,webViewLink" -Headers $hdrs -UseBasicParsing
            if ($chk.id -and -not $chk.trashed) {
                $cfg.DriveFolderName = [string]$chk.name
                if ($chk.webViewLink) { $cfg.DriveFolderUrl = [string]$chk.webViewLink }
                Save-MyConfig $cfg
                return $cfg.DriveFolderId
            }
        } catch {}
    }

    # Crear carpeta dedicada administrada por la app bajo permiso estricto drive.file
    $folderName = if ($cfg.DriveFolderName) { $cfg.DriveFolderName } else { 'CERTIFICADOS PAPA - Respaldos' }
    $metaObj = @{
        name     = $folderName
        mimeType = 'application/vnd.google-apps.folder'
    }
    $metaBytes = [System.Text.Encoding]::UTF8.GetBytes(($metaObj | ConvertTo-Json -Compress))
    $created = Invoke-RestMethod -Method Post -Uri 'https://www.googleapis.com/drive/v3/files?fields=id,name,webViewLink' -Headers $hdrs -Body $metaBytes -ContentType 'application/json; charset=utf-8' -UseBasicParsing
    $cfg.DriveFolderId = [string]$created.id
    $cfg.DriveFolderName = [string]$created.name
    $cfg.DriveFolderUrl = if ($created.webViewLink) { [string]$created.webViewLink } else { "https://drive.google.com/drive/folders/$($created.id)" }
    Save-MyConfig $cfg
    return $cfg.DriveFolderId
}

function Upload-ZipToDriveResumable([string]$accessToken, [string]$zipPath, [string]$fileName, [string]$folderId) {
    $fileInfo = Get-Item -LiteralPath $zipPath
    $totalBytes = [long]$fileInfo.Length

    # 1. Iniciar sesion de subida resumible (soporta archivos de 500 MB+ sin saturar memoria)
    $metaJson = (@{ name = $fileName; parents = @($folderId) } | ConvertTo-Json -Compress)
    $metaBytes = [System.Text.Encoding]::UTF8.GetBytes($metaJson)

    $initReq = [System.Net.HttpWebRequest]::Create('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id,name,webViewLink,webContentLink')
    $initReq.Method = 'POST'
    $initReq.Headers.Add('Authorization', "Bearer $accessToken")
    $initReq.Headers.Add('X-Upload-Content-Type', 'application/zip')
    $initReq.Headers.Add('X-Upload-Content-Length', $totalBytes.ToString())
    $initReq.ContentType = 'application/json; charset=utf-8'
    $initReq.ContentLength = $metaBytes.Length
    $initReq.Timeout = 60000
    $reqStream = $initReq.GetRequestStream()
    try { $reqStream.Write($metaBytes, 0, $metaBytes.Length) } finally { $reqStream.Close() }

    $uploadUri = ''
    $initResp = $initReq.GetResponse()
    try { $uploadUri = $initResp.Headers['Location'] } finally { $initResp.Close() }
    if (-not $uploadUri) { throw 'Google Drive no devolvio URL de subida resumible.' }

    # 2. Subir por bloques de 8 MB (multiplo exacto de 256 KB exigido por Google Drive)
    $chunkSize = 8 * 1024 * 1024
    $buffer = New-Object byte[] $chunkSize
    $fs = [System.IO.File]::OpenRead($zipPath)
    $uploaded = [long]0
    $resultJson = ''
    $swUp = [System.Diagnostics.Stopwatch]::StartNew()

    try {
        while ($uploaded -lt $totalBytes) {
            $read = $fs.Read($buffer, 0, $chunkSize)
            if ($read -le 0) { break }
            $endByte = $uploaded + $read - 1

            $putReq = [System.Net.HttpWebRequest]::Create($uploadUri)
            $putReq.Method = 'PUT'
            $putReq.AllowWriteStreamBuffering = $false
            $putReq.ContentType = 'application/zip'
            $putReq.ContentLength = $read
            $putReq.Headers.Add('Content-Range', "bytes $uploaded-$endByte/$totalBytes")
            $putReq.Timeout = 180000
            $putReq.ReadWriteTimeout = 180000

            $ps = $putReq.GetRequestStream()
            try { $ps.Write($buffer, 0, $read) } finally { $ps.Close() }

            $statusCode = 0
            try {
                $putResp = $putReq.GetResponse()
                try {
                    $statusCode = [int]$putResp.StatusCode
                    $sr = New-Object System.IO.StreamReader($putResp.GetResponseStream(), [System.Text.Encoding]::UTF8)
                    $resultJson = $sr.ReadToEnd()
                    $sr.Close()
                } finally { $putResp.Close() }
            } catch [System.Net.WebException] {
                $wResp = $_.Exception.Response
                if ($null -ne $wResp) {
                    $statusCode = [int]$wResp.StatusCode
                    $wResp.Close()
                } else {
                    throw
                }
            }

            if ($statusCode -notin @(200, 201, 308)) {
                throw "Error subiendo bloque a Google Drive (HTTP $statusCode)."
            }

            $uploaded += $read
            $upPct = [int](($uploaded / [double]$totalBytes) * 100)
            $barPct = 66 + [int]($upPct * 0.26)
            $mbDone = [Math]::Round($uploaded / 1MB, 1)
            $mbTot = [Math]::Round($totalBytes / 1MB, 1)
            $mbps = if ($swUp.Elapsed.TotalSeconds -gt 0.5) { [Math]::Round(($uploaded / 1MB) / $swUp.Elapsed.TotalSeconds, 1) } else { 0 }
            Report-Step 'DRIVE' $barPct ("Subiendo a Drive ($upPct%): $mbDone / $mbTot MB ($mbps MB/s)")
        }
    } finally {
        $fs.Close()
    }

    if (-not $resultJson) { throw 'La subida termino sin recibir confirmacion de Google Drive.' }
    return ($resultJson | ConvertFrom-Json)
}

function Grant-PrivateDriveAccess([string]$accessToken, [string]$fileId, [string]$email) {
    if (-not $email) { return }
    # Compartir de forma PRIVADA solo con el correo destinatario (nunca publico para todo internet)
    $hdrs = @{ Authorization = "Bearer $accessToken" }
    $bodyBytes = [System.Text.Encoding]::UTF8.GetBytes((@{
        role         = 'reader'
        type         = 'user'
        emailAddress = $email
    } | ConvertTo-Json -Compress))
    try {
        Invoke-RestMethod -Method Post -Uri "https://www.googleapis.com/drive/v3/files/$fileId/permissions?sendNotificationEmail=false" -Headers $hdrs -Body $bodyBytes -ContentType 'application/json; charset=utf-8' -UseBasicParsing | Out-Null
    } catch {
        # Si el destinatario ya es el propietario del archivo (modo prueba parra2002), Google ignora/rechaza duplicar permiso
    }
}

function Send-GmailApiMessage([string]$accessToken, [string]$to, [string]$subject, [string]$htmlBody, [string]$attachPath = '') {
    $subjB64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($subject))
    $encodedSubj = '=?UTF-8?B?' + $subjB64 + '?='
    $htmlB64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($htmlBody))

    $useAttach = $false
    if ($attachPath -and (Test-Path -LiteralPath $attachPath)) {
        $szMB = (Get-Item -LiteralPath $attachPath).Length / 1MB
        if ($szMB -le 20) { $useAttach = $true }
    }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("To: $to")
    [void]$sb.AppendLine("Subject: $encodedSubj")
    [void]$sb.AppendLine('MIME-Version: 1.0')

    if (-not $useAttach) {
        [void]$sb.AppendLine('Content-Type: text/html; charset="UTF-8"')
        [void]$sb.AppendLine('Content-Transfer-Encoding: base64')
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($htmlB64)
    } else {
        $boundary = 'cert_mix_' + [guid]::NewGuid().ToString('N')
        $attName = Split-Path $attachPath -Leaf
        $attB64 = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($attachPath))
        [void]$sb.AppendLine("Content-Type: multipart/mixed; boundary=`"$boundary`"")
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine("--$boundary")
        [void]$sb.AppendLine('Content-Type: text/html; charset="UTF-8"')
        [void]$sb.AppendLine('Content-Transfer-Encoding: base64')
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($htmlB64)
        [void]$sb.AppendLine("--$boundary")
        [void]$sb.AppendLine("Content-Type: application/zip; name=`"$attName`"")
        [void]$sb.AppendLine("Content-Disposition: attachment; filename=`"$attName`"")
        [void]$sb.AppendLine('Content-Transfer-Encoding: base64')
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($attB64)
        [void]$sb.AppendLine("--$boundary--")
    }

    $rawBytes = [System.Text.Encoding]::ASCII.GetBytes($sb.ToString())
    $rawB64Url = ConvertTo-Base64Url $rawBytes
    $payload = [System.Text.Encoding]::UTF8.GetBytes((@{ raw = $rawB64Url } | ConvertTo-Json -Compress))
    $hdrs = @{ Authorization = "Bearer $accessToken" }
    Invoke-RestMethod -Method Post -Uri 'https://gmail.googleapis.com/gmail/v1/users/me/messages/send' -Headers $hdrs -Body $payload -ContentType 'application/json; charset=utf-8' -UseBasicParsing | Out-Null
}

$cfg = Get-MyConfig
$oauth = Get-OAuthStore

switch ($Accion) {
    'Estado' {
        $hasCreds = -not [string]::IsNullOrWhiteSpace($oauth.ClientId)
        $isConn = $hasCreds -and (-not [string]::IsNullOrWhiteSpace($oauth.RefreshTokenDpapi))
        return [pscustomobject]@{
            CredencialesCargadas = $hasCreds
            GoogleConectado      = $isConn
            ClientIdMask         = if ($hasCreds -and $oauth.ClientId.Length -gt 18) { $oauth.ClientId.Substring(0, 14) + '...' } else { $oauth.ClientId }
            ConnectedAt          = $oauth.ConnectedAt
            Scopes               = $OAUTH_SCOPES
            DriveFolderId        = $cfg.DriveFolderId
            DriveFolderName      = $cfg.DriveFolderName
            DriveFolderUrl       = $cfg.DriveFolderUrl
            EmailPapa            = $cfg.EmailPapa
            EmailPrueba          = $cfg.EmailPrueba
        }
    }

    'ImportarCredenciales' {
        if (-not $CredentialsJsonPath -or -not (Test-Path -LiteralPath $CredentialsJsonPath)) {
            throw 'Seleccione un archivo JSON de credenciales OAuth valido descargado de Google Cloud.'
        }
        $raw = Get-Content -Raw -LiteralPath $CredentialsJsonPath | ConvertFrom-Json
        $node = if ($raw.installed) { $raw.installed } elseif ($raw.web) { $raw.web } else { $raw }
        if (-not $node.client_id) {
            throw 'El archivo seleccionado no contiene un client_id de OAuth 2.0 (App de escritorio).'
        }
        $oauth.ClientId = [string]$node.client_id
        $oauth.ClientSecretDpapi = if ($node.client_secret) { Protect-Dpapi ([string]$node.client_secret) } else { '' }
        # Al cambiar credenciales, limpiar tokens anteriores para forzar autorizacion limpia
        $oauth.RefreshTokenDpapi = ''
        $oauth.AccessTokenDpapi = ''
        $oauth.ExpiresAtUtc = ''
        $oauth.ConnectedAt = ''
        Save-OAuthStore $oauth
        return $true
    }

    'ConectarGoogle' {
        if (-not $oauth.ClientId) {
            throw 'Primero cargue su archivo client_secret_*.json (Paso 1) desde Google Cloud Console.'
        }

        $codeVerifier = New-RandomBase64Url 48
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try {
            $challengeBytes = $sha.ComputeHash([System.Text.Encoding]::ASCII.GetBytes($codeVerifier))
            $codeChallenge = ConvertTo-Base64Url $challengeBytes
        } finally { $sha.Dispose() }
        $state = New-RandomBase64Url 24

        # TcpListener en 127.0.0.1 con puerto efimero (NO requiere permisos de Administrador en Windows)
        $listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
        $listener.Start()
        $port = $listener.LocalEndpoint.Port
        $redirectUri = "http://127.0.0.1:$port/callback"

        $authUrl = 'https://accounts.google.com/o/oauth2/v2/auth' +
            '?client_id=' + [uri]::EscapeDataString($oauth.ClientId) +
            '&redirect_uri=' + [uri]::EscapeDataString($redirectUri) +
            '&response_type=code' +
            '&scope=' + [uri]::EscapeDataString($OAUTH_SCOPES) +
            '&access_type=offline' +
            '&prompt=consent' +
            '&code_challenge=' + [uri]::EscapeDataString($codeChallenge) +
            '&code_challenge_method=S256' +
            '&state=' + [uri]::EscapeDataString($state)

        Report-Step 'OAUTH' 20 'Abriendo navegador seguro de Google (permisos minimos: drive.file + gmail.send)...'
        Start-Process $authUrl

        $authCode = ''
        $authErr = ''
        $swWait = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            while ($swWait.Elapsed.TotalSeconds -lt 180) {
                if ($listener.Pending()) {
                    $client = $listener.AcceptTcpClient()
                    try {
                        $ns = $client.GetStream()
                        $ns.ReadTimeout = 5000
                        $buf = New-Object byte[] 8192
                        $bytesRead = $ns.Read($buf, 0, $buf.Length)
                        $reqText = [System.Text.Encoding]::UTF8.GetString($buf, 0, $bytesRead)
                        $firstLine = ($reqText -split "`r?`n")[0]

                        $okPage = $false
                        if ($firstLine -match 'GET\s+([^\s]+)\s+HTTP') {
                            $reqPath = $Matches[1]
                            if ($reqPath -match '^/callback\?(.+)$') {
                                $qs = $Matches[1]
                                $params = @{}
                                foreach ($pair in ($qs -split '&')) {
                                    $kv = $pair -split '=', 2
                                    if ($kv.Count -eq 2) {
                                        $params[$kv[0]] = [uri]::UnescapeDataString($kv[1].Replace('+', ' '))
                                    }
                                }
                                if ($params['error']) {
                                    $authErr = "Autorizacion cancelada o denegada: $($params['error'])"
                                } elseif ($params['state'] -ne $state) {
                                    $authErr = 'Error de seguridad OAuth (state no coincide). Intente nuevamente.'
                                } elseif ($params['code']) {
                                    $authCode = $params['code']
                                    $okPage = $true
                                }
                            }
                        }

                        $htmlResp = if ($okPage) {
                            '<!doctype html><html><meta charset="utf-8"><body style="font-family:Segoe UI,Arial;text-align:center;padding:56px;background:#f8fafc;color:#0f172a;"><div style="max-width:460px;margin:0 auto;background:#fff;padding:32px;border-radius:14px;box-shadow:0 4px 20px rgba(0,0,0,.08);"><h2 style="color:#16a34a;margin-top:0;">&#10004; Conectado de forma segura</h2><p>OAuth 2.0 + PKCE verificado con permisos minimos (<code>drive.file</code> + <code>gmail.send</code>).</p><p style="color:#64748b;font-size:13px;">Ya puedes cerrar esta pestana y volver a la aplicacion.</p></div></body></html>'
                        } else {
                            '<!doctype html><html><meta charset="utf-8"><body style="font-family:Segoe UI,Arial;text-align:center;padding:56px;"><h2 style="color:#dc2626;">No se completo la autorizacion</h2><p>Puedes cerrar esta pestana y volver a intentarlo desde la aplicacion.</p></body></html>'
                        }
                        $bodyBytes = [System.Text.Encoding]::UTF8.GetBytes($htmlResp)
                        $httpHdr = "HTTP/1.1 200 OK`r`nContent-Type: text/html; charset=utf-8`r`nContent-Length: $($bodyBytes.Length)`r`nConnection: close`r`n`r`n"
                        $hdrBytes = [System.Text.Encoding]::ASCII.GetBytes($httpHdr)
                        $ns.Write($hdrBytes, 0, $hdrBytes.Length)
                        $ns.Write($bodyBytes, 0, $bodyBytes.Length)
                        $ns.Flush()
                    } finally {
                        $client.Close()
                    }
                    if ($authCode -or $authErr) { break }
                }
                if ([System.Windows.Forms.Application]) { [System.Windows.Forms.Application]::DoEvents() }
                Start-Sleep -Milliseconds 120
            }
        } finally {
            $listener.Stop()
        }

        if ($authErr) { throw $authErr }
        if (-not $authCode) { throw 'Tiempo de espera agotado (3 min). No se recibio respuesta desde Google.' }

        Report-Step 'OAUTH' 65 'Intercambiando codigo PKCE por tokens seguros...'
        $clientSec = Unprotect-Dpapi $oauth.ClientSecretDpapi
        $tokenBody = @{
            code          = $authCode
            client_id     = $oauth.ClientId
            redirect_uri  = $redirectUri
            grant_type    = 'authorization_code'
            code_verifier = $codeVerifier
        }
        if ($clientSec) { $tokenBody.client_secret = $clientSec }

        $tok = Invoke-RestMethod -Method Post -Uri 'https://oauth2.googleapis.com/token' -Body $tokenBody -ContentType 'application/x-www-form-urlencoded' -UseBasicParsing
        if (-not $tok.access_token) { throw 'Google no devolvio access_token.' }
        if (-not $tok.refresh_token) { throw 'Google no devolvio refresh_token. Intente revocar permisos previos y volver a conectar.' }

        $oauth.AccessTokenDpapi = Protect-Dpapi ([string]$tok.access_token)
        $oauth.RefreshTokenDpapi = Protect-Dpapi ([string]$tok.refresh_token)
        $secExp = if ($tok.expires_in) { [int]$tok.expires_in } else { 3500 }
        $oauth.ExpiresAtUtc = [datetime]::UtcNow.AddSeconds($secExp).ToString('o')
        $oauth.ConnectedAt = (Get-Date -Format 'dd/MM/yyyy HH:mm')
        $oauth.Scopes = $OAUTH_SCOPES
        Save-OAuthStore $oauth

        Report-Step 'DRIVE' 85 'Preparando carpeta dedicada en Google Drive (permiso minimo drive.file)...'
        $fid = Ensure-AppDriveFolder ([string]$tok.access_token) $cfg
        Report-Step 'OAUTH' 100 "Conectado con exito! Carpeta Drive lista (ID: $fid)."
        return $true
    }

    'DesconectarGoogle' {
        $tokToRevoke = ''
        if ($oauth.RefreshTokenDpapi) { $tokToRevoke = Unprotect-Dpapi $oauth.RefreshTokenDpapi }
        elseif ($oauth.AccessTokenDpapi) { $tokToRevoke = Unprotect-Dpapi $oauth.AccessTokenDpapi }
        if ($tokToRevoke) {
            try {
                Invoke-RestMethod -Method Post -Uri 'https://oauth2.googleapis.com/revoke' -Body @{ token = $tokToRevoke } -ContentType 'application/x-www-form-urlencoded' -UseBasicParsing | Out-Null
            } catch {}
        }
        $oauth.RefreshTokenDpapi = ''
        $oauth.AccessTokenDpapi = ''
        $oauth.ExpiresAtUtc = ''
        $oauth.ConnectedAt = ''
        Save-OAuthStore $oauth
        return $true
    }

    'ProbarCorreo' {
        $accessToken = Get-ValidAccessToken
        $html = @"
<div style="font-family:'Segoe UI',Arial,sans-serif;max-width:560px;margin:0 auto;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">
  <div style="background:linear-gradient(135deg,#4f46e5,#1d4ed8);color:#fff;padding:20px 24px;">
    <h2 style="margin:0;font-size:20px;">Prueba Segura OAuth 2.0 — Generador de Certificados</h2>
  </div>
  <div style="padding:24px;color:#1e293b;line-height:1.6;">
    <p>Hola! Este correo fue enviado usando <strong>OAuth 2.0 + PKCE</strong> con permiso minimo (<code>gmail.send</code>), sin Contrase&ntilde;as de Aplicaci&oacute;n.</p>
    <p style="color:#16a34a;font-weight:bold;">&#10004; Conexion segura con Gmail API verificada correctamente.</p>
    <p style="font-size:12px;color:#64748b;">Fecha: $(Get-Date -Format 'dd/MM/yyyy HH:mm')</p>
  </div>
</div>
"@
        Send-GmailApiMessage $accessToken $Destinatario 'Prueba OAuth 2.0 segura - Generador de Certificados' $html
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

        # ---------- PASO 1: Copia limpia ----------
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

            # ---------- PASO 2: Comprimir a .ZIP ----------
            Report-Step 'ZIP' 32 "Creando archivo $NombreZip ($totalFiles archivos)..."
            $zipArchive = [System.IO.Compression.ZipFile]::Open($zipPath, [System.IO.Compression.ZipArchiveMode]::Create)
            try {
                $copiedFiles = @(Get-ChildItem -LiteralPath $copyStage -Recurse -File)
                $j = 0
                foreach ($cf in $copiedFiles) {
                    $j++
                    $entryName = ($cf.FullName.Substring($copyStage.Length).TrimStart('\')).Replace('\', '/')
                    [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                        $zipArchive, $cf.FullName, $entryName, [System.IO.Compression.CompressionLevel]::Fastest
                    )
                    if (($j % 20 -eq 0) -or ($j -eq $copiedFiles.Count)) {
                        $pct = 32 + [int](($j / [double]$copiedFiles.Count) * 32)
                        Report-Step 'ZIP' $pct ("Comprimiendo ($j de $($copiedFiles.Count)): $($cf.Name)")
                    }
                }
            } finally {
                $zipArchive.Dispose()
            }
        } finally {
            if (Test-Path -LiteralPath $copyStage) {
                Remove-Item -LiteralPath $copyStage -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        $zipSizeMB = [Math]::Round((Get-Item -LiteralPath $zipPath).Length / 1MB, 1)
        Report-Step 'ZIP' 64 ("ZIP creado: $NombreZip ($zipSizeMB MB)")

        $driveLink = ''
        $emailSent = $false

        if (-not $SoloZip) {
            # ---------- PASO 3: Subir .ZIP a Google Drive con OAuth 2.0 (drive.file) ----------
            Report-Step 'DRIVE' 65 'Validando sesion OAuth 2.0 segura...'
            $accessToken = Get-ValidAccessToken
            $folderId = Ensure-AppDriveFolder $accessToken $cfg

            Report-Step 'DRIVE' 66 ("Iniciando subida segura de $NombreZip ($zipSizeMB MB) a Drive...")
            $uploadedFile = Upload-ZipToDriveResumable $accessToken $zipPath $NombreZip $folderId
            $driveLink = if ($uploadedFile.webViewLink) { [string]$uploadedFile.webViewLink } else { "https://drive.google.com/file/d/$($uploadedFile.id)/view" }

            # Compartir de forma PRIVADA exclusivamente con el destinatario
            Report-Step 'DRIVE' 93 "Configurando acceso privado en Drive para $Destinatario..."
            Grant-PrivateDriveAccess $accessToken ([string]$uploadedFile.id) $Destinatario

            # ---------- PASO 4: Enviar correo con Gmail API (gmail.send) ----------
            Report-Step 'CORREO' 96 "Enviando correo seguro a $Destinatario..."
            if (-not $Asunto) { $Asunto = "Respaldo Certificados - $NombreZip" }
            $resumenHtml = if ($ResumenMes) { "<p><strong>Resumen:</strong> $ResumenMes</p>" } else { '' }
            $attachNote = if ($zipSizeMB -le 20) {
                '<p style="font-size:13px;color:#475569;">El archivo ZIP tambi&eacute;n viene adjunto directamente en este correo.</p>'
            } else {
                "<p style=`"font-size:13px;color:#475569;`">El archivo pesa <strong>$zipSizeMB MB</strong> y qued&oacute; compartido de forma <strong>privada</strong> exclusivamente con tu correo en Google Drive.</p>"
            }

            $html = @"
<div style="font-family:'Segoe UI',Arial,sans-serif;max-width:600px;margin:0 auto;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;background:#ffffff;">
  <div style="background:linear-gradient(135deg,#4f46e5,#1e3a8a);color:#ffffff;padding:24px 28px;">
    <h2 style="margin:0;font-size:21px;">Certificados Mensuales &mdash; Parra &amp; Mauro Ltda.</h2>
    <p style="margin:6px 0 0 0;opacity:0.9;font-size:14px;">Respaldo actualizado compartido de forma privada en Drive</p>
  </div>
  <div style="padding:26px 28px;color:#1e293b;line-height:1.6;">
    <p>Hola,</p>
    <p>Se ha generado y subido el respaldo comprimido de los certificados a Google Drive:</p>
    <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:14px 18px;margin:16px 0;">
      <p style="margin:4px 0;"><strong>Archivo:</strong> $NombreZip</p>
      <p style="margin:4px 0;"><strong>Archivos incluidos:</strong> $totalFiles documentos</p>
      <p style="margin:4px 0;"><strong>Tama&ntilde;o comprimido:</strong> $zipSizeMB MB</p>
      <p style="margin:4px 0;"><strong>Fecha:</strong> $(Get-Date -Format 'dd/MM/yyyy HH:mm')</p>
      $resumenHtml
    </div>
    $attachNote
    <div style="text-align:center;margin:26px 0;">
      <a href="$driveLink" style="background:#16a34a;color:#ffffff;text-decoration:none;font-weight:bold;font-size:16px;padding:14px 28px;border-radius:8px;display:inline-block;">
        Descargar Certificados (.ZIP) desde Drive
      </a>
    </div>
    <p style="font-size:12px;color:#64748b;word-break:break-all;">Enlace privado de descarga: <a href="$driveLink">$driveLink</a></p>
  </div>
</div>
"@
            $attachIfSmall = if ($zipSizeMB -le 20) { $zipPath } else { '' }
            Send-GmailApiMessage $accessToken $Destinatario $Asunto $html $attachIfSmall
            $emailSent = $true

            if (-not $ConservarZipLocal -and (Test-Path -LiteralPath $zipPath)) {
                Remove-Item -LiteralPath $zipPath -Force -ErrorAction SilentlyContinue
            }
        }

        $swTotal.Stop()
        Report-Step 'LISTO' 100 ("Proceso completado en $([int][Math]::Round($swTotal.Elapsed.TotalSeconds)) seg.")

        return [pscustomobject]@{
            ZipPath        = $zipPath
            ZipName        = $NombreZip
            ZipSizeMB      = $zipSizeMB
            TotalFiles     = $totalFiles
            DriveLink      = $driveLink
            EmailSent      = $emailSent
            Destinatario   = $Destinatario
            ElapsedSeconds = [int][Math]::Round($swTotal.Elapsed.TotalSeconds)
        }
    }
}
