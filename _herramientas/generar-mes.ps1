param(
    [string]$Origen = 'DICIEMBRE',     # mes del documento fuente
    [int]$OrigenAnio = 2026,
    [string]$Destino = 'ENERO',        # mes a generar
    [int]$DestinoAnio = 2027,
    [string]$HastaMes = '',            # mes del "Hasta el" (se calcula automaticamente si se omite)
    [int]$HastaAnio = 0,               # anio del "Hasta el" (se calcula automaticamente si se omite)
    [string]$DiaDesde = '01',
    [string]$DiaHasta = '15',
    [int]$FolioInicial = 0,            # si > 0, fuerza el primer folio de la secuencia nueva
    [string]$Inventario = '',          # CSV de extraer-mes.ps1 (por defecto inventario-<origen>-<anio>.csv)
    [string]$Raiz = '',                # carpeta raiz de certificados
    [string]$OnlyRel = '',
    [int]$MaxFiles = 0,
    [switch]$PermitirDuplicadosOrigen, # permite generar aunque el mes anterior tenga folios repetidos
    [switch]$DryRun,                   # solo muestra el plan, no crea nada
    [scriptblock]$OnProgress = $null
)
$ErrorActionPreference = 'Stop'
$tools = $PSScriptRoot
$meses = @('ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE')

$Origen = $Origen.ToUpperInvariant()
$Destino = $Destino.ToUpperInvariant()
if (-not $HastaMes -or $HastaAnio -le 0) {
    $dIdx = [array]::IndexOf($meses, $Destino)
    if ($dIdx -lt 0) { throw "Mes destino invalido: $Destino" }
    if ($dIdx -eq 11) {
        if (-not $HastaMes) { $HastaMes = 'ENERO' }
        if ($HastaAnio -le 0) { $HastaAnio = $DestinoAnio + 1 }
    } else {
        if (-not $HastaMes) { $HastaMes = $meses[$dIdx + 1] }
        if ($HastaAnio -le 0) { $HastaAnio = $DestinoAnio }
    }
}
$HastaMes = $HastaMes.ToUpperInvariant()

$logPath = Join-Path $tools ("log-{0}-{1}.csv" -f $Destino.ToLowerInvariant(), $DestinoAnio)
if (-not $Inventario) { $Inventario = Join-Path $tools ("inventario-{0}-{1}.csv" -f $Origen.ToLowerInvariant(), $OrigenAnio) }
if (-not (Test-Path -LiteralPath $Inventario)) {
    throw "No existe el inventario de origen: $Inventario"
}
$inventory = @(Import-Csv -LiteralPath $Inventario)
if ($inventory.Count -eq 0) {
    throw "El inventario de $Origen $OrigenAnio esta vacio (0 documentos)."
}
if ($Raiz -and (Test-Path -LiteralPath $Raiz)) {
    $raizClean = (Get-Item -LiteralPath $Raiz).FullName.TrimEnd('\')
    foreach ($r in $inventory) {
        if ($r.Rel) { $r.Path = Join-Path $raizClean $r.Rel.TrimStart('\') }
    }
}

function Format-Folio([int]$n) {
    $s = $n.ToString()
    if ($s.Length -le 3) { return $s }
    return $s.Insert($s.Length - 3, '.')
}

# Reemplaza grupos de un regex dentro de un parrafo, tocando solo esos caracteres
# (el resto del texto y su formato quedan intactos).
function Set-GroupInParagraph($doc, $para, [string]$pattern, [hashtable]$newByGroup) {
    $txt = $para.Range.Text
    $m = [regex]::Match($txt, $pattern, 'IgnoreCase')
    if (-not $m.Success) { return $false }
    $start = $para.Range.Start
    foreach ($g in ($newByGroup.Keys | Sort-Object { $m.Groups[$_].Index } -Descending)) {
        $grp = $m.Groups[$g]
        if (-not $grp.Success) { continue }
        if ($grp.Value -ceq $newByGroup[$g]) { continue }
        $r = $doc.Range($start + $grp.Index, $start + $grp.Index + $grp.Length)
        # Comprobar que el rango realmente coincide con lo capturado (evita desfase por campos/imagenes inline)
        if ($r.Text -ceq $grp.Value) {
            $r.Text = $newByGroup[$g]
        } else {
            # Fallback seguro usando Find dentro del parrafo
            $rg = $para.Range.Duplicate
            $fd = $rg.Find
            $fd.ClearFormatting() | Out-Null
            $fd.Replacement.ClearFormatting() | Out-Null
            [void]$fd.Execute($grp.Value, $true, $false, $false, $false, $false, $true, 0, $false, $newByGroup[$g], 1)
        }
    }
    return $true
}

# Inserta el dia cuando el documento origen decia "Desde el    de   NOVIEMBRE 2026" (sin numero de dia)
function Update-DateLine($doc, $para, [string]$keyword, [string]$rxWithDay, [string]$rxNoDay, [string]$newDay, [string]$newMonth, [string]$newYear) {
    $txt = $para.Range.Text
    if ([regex]::IsMatch($txt, $rxWithDay, 'IgnoreCase')) {
        return (Set-GroupInParagraph $doc $para $rxWithDay @{ d = $newDay; m = $newMonth; a = $newYear })
    }
    $mNo = [regex]::Match($txt, $rxNoDay, 'IgnoreCase')
    if ($mNo.Success) {
        # Primero actualizar mes y anio
        [void](Set-GroupInParagraph $doc $para $rxNoDay @{ m = $newMonth; a = $newYear })
        # Luego insertar el numero de dia en medio de los espacios entre "Desde el" / "Hasta el" y "de"
        $txt2 = $para.Range.Text
        $m2 = [regex]::Match($txt2, $rxNoDay, 'IgnoreCase')
        if ($m2.Success) {
            $spGrp = $m2.Groups['sp']
            $spLen = $spGrp.Length
            $mid = [Math]::Max(1, [int]($spLen / 2))
            $insPos = $para.Range.Start + $spGrp.Index + $mid
            $insertStr = if ($spLen -le 2) { " $newDay " } else { $newDay }
            $repLen = if ($spLen -ge ($mid + $newDay.Length + 1)) { $newDay.Length } else { 0 }
            $rIns = $doc.Range($insPos, $insPos + $repLen)
            if ($repLen -eq 0 -or $rIns.Text -match '^\s+$') {
                $rIns.Text = $insertStr
            } else {
                $rIns2 = $doc.Range($insPos, $insPos)
                $rIns2.Text = " $newDay "
            }
            return $true
        }
    }
    return $false
}

$rxFolio = 'FOLIO\s*N[^\d\s]{0,2}\s*[:\-]?\s*(?<f>[0-9][0-9\.]*)'
$rxDesde = 'Desde\s+el\s+(?<d>\d{1,2})\s+de\s+(?<m>[A-Za-z]+)\s+(?:del?\s+)?(?<a>\d{4})'
$rxDesdeSinDia = 'Desde\s+el(?<sp>\s+)de\s+(?<m>[A-Za-z]+)\s+(?:del?\s+)?(?<a>\d{4})'
$rxHasta = 'Hasta\s+el\s+(?<d>\d{1,2})\s+de\s+(?<m>[A-Za-z]+)\s+(?:del?\s+)?(?<a>\d{4})'
$rxHastaSinDia = 'Hasta\s+el(?<sp>\s+)de\s+(?<m>[A-Za-z]+)\s+(?:del?\s+)?(?<a>\d{4})'
# Etiqueta mes/anio generica: actualiza aunque el mes anterior tuviera una etiqueta atrasada (ej. OCTUBRE / 2026 o NOVIEMBRE / 2025)
$rxLabel = '(?<m>ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE)\s*/\s*(?<a>20\d{2})'

# Folio fuera del cuerpo (encabezados, pies, cuadros de texto)
function Update-FolioStories($doc, [string]$old, [string]$new) {
    $cnt = 0
    foreach ($sr in $doc.StoryRanges) {
        $r = $sr
        while ($r) {
            if ($r.StoryType -ne 1) {
                $m = [regex]::Match($r.Text, $rxFolio)
                if ($m.Success) {
                    $actualOld = $m.Groups['f'].Value.TrimEnd('.')
                    if ($actualOld -eq $old -or ($actualOld -replace '\.','') -eq ($old -replace '\.','')) {
                        $rr = $r.Duplicate
                        $f = $rr.Find
                        $f.ClearFormatting() | Out-Null
                        $f.Replacement.ClearFormatting() | Out-Null
                        if ($f.Execute($actualOld, $true, $false, $false, $false, $false, $true, 0, $false, $new, 1)) { $cnt++ }
                    }
                }
            }
            $r = $r.NextStoryRange
        }
    }
    try {
        foreach ($sh in $doc.Shapes) {
            try {
                $tr = $sh.TextFrame.TextRange
                $m = [regex]::Match($tr.Text, $rxFolio)
                if ($m.Success) {
                    $actualOld = $m.Groups['f'].Value.TrimEnd('.')
                    if ($actualOld -eq $old -or ($actualOld -replace '\.','') -eq ($old -replace '\.','')) {
                        $f = $tr.Find
                        $f.ClearFormatting() | Out-Null
                        $f.Replacement.ClearFormatting() | Out-Null
                        if ($f.Execute($actualOld, $true, $false, $false, $false, $false, $true, 0, $false, $new, 1)) { $cnt++ }
                    }
                }
            } catch {}
        }
    } catch {}
    return $cnt
}

function Update-Certificate($doc, [string]$oldFolio, [string]$newFolio) {
    $n = @{ folio = 0; desde = 0; hasta = 0; label = 0 }
    $oldFolioClean = ($oldFolio -replace '\.', '')
    foreach ($para in $doc.Paragraphs) {
        $txt = $para.Range.Text
        if ($txt -match $rxFolio) {
            $foundF = $Matches['f'].TrimEnd('.')
            if ($foundF -eq $oldFolio -or ($foundF -replace '\.','') -eq $oldFolioClean) {
                $rg = $para.Range.Duplicate
                $fd = $rg.Find
                $fd.ClearFormatting() | Out-Null
                $fd.Replacement.ClearFormatting() | Out-Null
                if ($fd.Execute($foundF, $true, $false, $false, $false, $false, $true, 0, $false, $newFolio, 1)) { $n.folio++ }
            }
        }
        if ($txt -match 'Desde\s+el') {
            if (Update-DateLine $doc $para 'Desde' $rxDesde $rxDesdeSinDia $DiaDesde $Destino "$DestinoAnio") { $n.desde++ }
        }
        if ($txt -match 'Hasta\s+el') {
            if (Update-DateLine $doc $para 'Hasta' $rxHasta $rxHastaSinDia $DiaHasta $HastaMes "$HastaAnio") { $n.hasta++ }
        }
        if ($txt -match $rxLabel) {
            if (Set-GroupInParagraph $doc $para $rxLabel @{ m = $Destino; a = "$DestinoAnio" }) { $n.label++ }
        }
    }
    if ($n.folio -eq 0) {
        $n.folio += (Update-FolioStories $doc $oldFolio $newFolio)
    }
    return $n
}

# Verificacion sobre el documento ya guardado y reabierto
function Test-Certificate($word, [string]$path, [string]$newFolio, [string]$oldFolio) {
    $errs = @()
    $doc = $word.Documents.Open($path, $false, $true, $false)
    try {
        $all = $doc.Content.Text
        foreach ($sr in $doc.StoryRanges) { $r = $sr; while ($r) { if ($r.StoryType -ne 1) { $all += ' ' + $r.Text }; $r = $r.NextStoryRange } }
        try { foreach ($sh in $doc.Shapes) { try { $all += ' ' + $sh.TextFrame.TextRange.Text } catch {} } } catch {}
        $t = [regex]::Replace(($all -replace "[`r`n`a`t]", ' '), '\s+', ' ')
    } finally {
        try { $doc.Close([ref]$false) } catch {}
        try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null } catch {}
    }
    if ($t -notmatch $rxFolio) { $errs += 'sin-folio' }
    elseif ($Matches['f'].TrimEnd('.') -ne $newFolio) { $errs += "folio-incorrecto($($Matches['f']))" }
    if ($t -notmatch $rxDesde) { $errs += 'sin-desde' }
    elseif ($Matches['d'] -ne $DiaDesde -or $Matches['m'] -cne $Destino -or $Matches['a'] -ne "$DestinoAnio") { $errs += "desde-incorrecto($($Matches[0]))" }
    if ($t -notmatch $rxHasta) { $errs += 'sin-hasta' }
    elseif ($Matches['d'] -ne $DiaHasta -or $Matches['m'] -cne $HastaMes -or $Matches['a'] -ne "$HastaAnio") { $errs += "hasta-incorrecto($($Matches[0]))" }
    if ($t -match ('(?i)' + $Origen + '\s*/\s*' + $OrigenAnio)) { $errs += 'etiqueta-mes-vieja' }
    return $errs
}

# ---------- Plan ----------
$nums = @()
foreach ($row in $inventory) { if ($row.FolioNum -match '^\d+$') { $nums += [int]$row.FolioNum } }
$sinFolio = @($inventory | Where-Object { $_.FolioNum -notmatch '^\d+$' })
if ($sinFolio.Count -gt 0) {
    $lista = ($sinFolio | Select-Object -First 5 | ForEach-Object { Split-Path $_.Rel -Leaf }) -join ', '
    throw ("Hay {0} documentos sin folio en el inventario de {1} {2} ({3}). Revise o ingrese los folios manualmente primero." -f $sinFolio.Count, $Origen, $OrigenAnio, $lista)
}
$dup = @($nums | Group-Object | Where-Object { $_.Count -gt 1 })
if ($dup.Count -gt 0 -and -not $PermitirDuplicadosOrigen) {
    Write-Host ("AVISO: {0} folios repetidos en el mes origen ({1}). Los certificados nuevos se generaran con folios unicos correlativos." -f $dup.Count, (($dup | ForEach-Object Name) -join ', ')) -ForegroundColor Yellow
}

$maxFolio = ($nums | Measure-Object -Maximum).Maximum
$next = if ($FolioInicial -gt 0) { $FolioInicial } else { $maxFolio + 1 }
Write-Host "Folio maximo $Origen = $maxFolio; la secuencia de $Destino empieza en $next"

function Get-TargetDir([string]$srcFile, [int]$destYear) {
    $srcDir = Split-Path $srcFile -Parent
    $dirName = Split-Path $srcDir -Leaf
    if ($dirName -match '^\d{4}$' -and $dirName -ne "$destYear") {
        $parent = Split-Path $srcDir -Parent
        return (Join-Path $parent "$destYear")
    }
    return $srcDir
}

function Get-NewFileName([string]$fileName, [string]$origMes, [string]$destMes, [int]$origAnio, [int]$destAnio) {
    $n = [regex]::Replace($fileName, $origMes, $destMes, 'IgnoreCase')
    if ($origAnio -ne $destAnio) {
        if ($n -match "$origAnio") {
            $n = $n.Replace("$origAnio", "$destAnio")
        } elseif ($n -match "$($origAnio - 1)") {
            # Caso archivos que conservaban el anio anterior en el nombre (ej. 2025 dentro de carpeta 2026)
            $n = $n.Replace("$($origAnio - 1)", "$destAnio")
        }
    }
    return $n
}

$plan = @()
foreach ($row in $inventory) {
    $newName = Get-NewFileName $row.FileName $Origen $Destino $OrigenAnio $DestinoAnio
    $dstDir = Get-TargetDir $row.Path $DestinoAnio
    $plan += [pscustomobject]@{ Row = $row; NewName = $newName; DestDir = $dstDir; NewFolio = (Format-Folio $next); OldFolio = $row.FolioRaw }
    $next++
}
$targets = @($plan)
if ($OnlyRel) { $targets = @($targets | Where-Object { $_.Row.Rel -eq $OnlyRel }) }
if ($MaxFiles -gt 0) { $targets = @($targets | Select-Object -First $MaxFiles) }

if ($DryRun) {
    Write-Host '--- DRY RUN: no se crea nada ---'
    foreach ($t in $targets) {
        $dst = Join-Path $t.DestDir $t.NewName
        $estado = if (-not (Test-Path -LiteralPath $t.Row.Path)) { 'FALTA-FUENTE' } elseif ($t.NewName -ceq $t.Row.FileName -and $t.DestDir -eq (Split-Path $t.Row.Path -Parent)) { 'NOMBRE-IGUAL' } elseif (Test-Path -LiteralPath $dst) { 'YA-EXISTE' } else { 'CREARIA' }
        Write-Host ("{0,-13} {1} -> {2}  folio {3} -> {4}" -f $estado, $t.Row.FileName, $t.NewName, $t.OldFolio, $t.NewFolio)
    }
    return
}

# ---------- Ejecucion ----------
$sw = [System.Diagnostics.Stopwatch]::StartNew()
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $word.Options.CheckSpellingAsYouType = $false
    $word.Options.CheckGrammarAsYouType = $false
    $word.Options.Pagination = $false
} catch {}
$logs = @()
try {
    $i = 0
    foreach ($t in $targets) {
        $i++
        $row = $t.Row
        $src = $row.Path
        if (-not (Test-Path -LiteralPath $t.DestDir)) { New-Item -ItemType Directory -Path $t.DestDir -Force | Out-Null }
        $dst = Join-Path $t.DestDir $t.NewName
        $status = ''; $notes = ''
        Write-Host ("[{0}/{1}] {2}" -f $i, $targets.Count, $row.Rel)
        if ($OnProgress) { & $OnProgress $i $targets.Count $row.Rel }

        if (-not (Test-Path -LiteralPath $src)) { $status = 'SKIP-missing-source' }
        elseif ($t.NewName -ceq $row.FileName -and $t.DestDir -eq (Split-Path $src -Parent)) { $status = 'SKIP-name-sin-mes' }
        elseif (Test-Path -LiteralPath $dst) { $status = 'SKIP-ya-existe' }
        else {
            $hashAntes = (Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash
            Copy-Item -LiteralPath $src -Destination $dst
            $doc = $null
            try {
                $doc = $word.Documents.Open($dst, $false, $false, $false)
                $n = Update-Certificate $doc $row.FolioRaw $t.NewFolio
                $doc.Save()
                $doc.Close([ref]$false)
                try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null } catch {}
                $doc = $null
                $errs = @(Test-Certificate $word $dst $t.NewFolio $row.FolioRaw)
                if ((Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash -ne $hashAntes) { $errs += 'ORIGINAL-MODIFICADO' }
                if ($errs.Count -gt 0) { throw ('verificacion: ' + ($errs -join ';')) }
                $status = 'CREATED-OK'
                $notes = "folio=$($n.folio) desde=$($n.desde) hasta=$($n.hasta) etiqueta=$($n.label)"
            } catch {
                $status = 'ERROR'
                $notes = $_.Exception.Message
                if ($doc) {
                    try { $doc.Close([ref]$false) } catch {}
                    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null } catch {}
                }
                # Solo borramos la copia que acabamos de crear nosotros
                if (Test-Path -LiteralPath $dst) { Remove-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue }
            }
        }
        $logs += [pscustomobject]@{
            Rel = $row.Rel; Source = $row.FileName; Dest = $t.NewName
            OldFolio = $row.FolioRaw; NewFolio = $t.NewFolio
            Status = $status; Notes = $notes; DestPath = $dst
        }
        Write-Host ("  -> {0} folio {1} => {2} {3}" -f $status, $row.FolioRaw, $t.NewFolio, $notes)
    }
} finally {
    try { $word.Quit() } catch {}
    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null } catch {}
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

if (Test-Path -LiteralPath $logPath) {
    $existing = @(Import-Csv -LiteralPath $logPath)
    $keep = $existing | Where-Object { $rel = $_.Rel; -not ($logs | Where-Object { $_.Rel -eq $rel }) }
    $logs = @($keep) + @($logs)
}
$logs | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8
$sw.Stop()
Write-Host ("Log: {0}" -f $logPath)
Write-Host ("Tiempo total (generacion y verificacion): {0:mm\:ss} ({1} seg)" -f $sw.Elapsed, [int][Math]::Round($sw.Elapsed.TotalSeconds))
$logs | Group-Object Status | ForEach-Object { "{0}: {1}" -f $_.Name, $_.Count }
