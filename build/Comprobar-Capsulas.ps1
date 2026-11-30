# =====================================================================
#  Comprobar-Capsulas.ps1 - comprueba las fichas de las cápsulas sin abrir
#  Excel (EF-39). Corre igual en Windows PowerShell 5.1 y en PowerShell 7
#  de Linux, donde la ejecuta .github/workflows/capsulas.yml.
#
#  Cada par tiene capsulas/par-N/capsula.json con dos entradas, «teoria» y
#  «practica» (formato en capsulas/README.md). Comprueba:
#    1. Las 8 carpetas par-1 a par-8, cada una con su ficha; «par» es N y
#       el tema está en español e inglés.
#    2. Cada entrada tiene su tarjeta (EF-nn), su expositor, un estado
#       «reserva» o «lista» y las rutas de sus dos pistas, <entrada>.es.vtt
#       y <entrada>.en.vtt, en la carpeta del par.
#    3. Una entrada en «reserva» se acepta sin título, duración ni enlace;
#       si los tiene, deben ser del tipo correcto.
#    4. Una entrada en «lista» (las condiciones del §4 del enunciado):
#       - título en español y en inglés, y enlace https al video;
#       - duración de 1 a 300 s (5:00 como máximo);
#       - las dos pistas existen y son WebVTT válido: cabecera WEBVTT, cues
#         con texto, en orden y dentro de la duración (0,5 s de margen);
#       - las dos pistas tienen los mismos cues, con el inicio y el final
#         de cada uno a 0,5 s como mucho de su pareja;
#       - el tiempo en pantalla de los cues cubre al menos el 85 % del
#         video. Los huecos entre cues no cuentan.
#  -Raiz        comprueba otra copia del repositorio.
#  -Autoprueba  crea en una carpeta temporal una ficha de muestra completa,
#               que debe pasar, y casos rotos que deben fallar: más de 300
#               s, sin la pista EN, un cue desincronizado, sin título y
#               otros; no toca capsulas/.
#  Sale con código 1 si algo falla.
# =====================================================================
param([string]$Raiz = '', [switch]$Autoprueba)
$ErrorActionPreference = 'Stop'
if (-not $Raiz) { $Raiz = Split-Path -Parent $PSScriptRoot }
$Raiz = [IO.Path]::GetFullPath($Raiz)

$MAX_S = 300          # 5:00 por video (§4)
$MARGEN_S = 0.5       # sincronía ES/EN y final de los cues
$COBERTURA = 0.85     # parte del video que cubren los subtítulos
$PARES = 8
$ENTRADAS = 'teoria', 'practica'

function Leer([string]$ruta) { return ([IO.File]::ReadAllText($ruta, [Text.UTF8Encoding]::new($false))) }
# un campo de un objeto de ConvertFrom-Json, o $null si no está
function Campo($obj, [string]$nombre) {
    if ($null -eq $obj) { return $null }
    $p = $obj.PSObject.Properties[$nombre]
    if ($null -eq $p) { return $null }
    return $p.Value
}
function EsTexto($v) { return ($v -is [string]) -and $v.Trim().Length -gt 0 }
function EsNumero($v) { return ($v -is [int]) -or ($v -is [long]) -or ($v -is [double]) -or ($v -is [decimal]) }

# «hh:mm:ss.mmm» o «mm:ss.mmm», en segundos; $null si no es un tiempo
function Segundos([string]$t) {
    if ($t -match '^(?:(\d{2,}):)?([0-5]\d):([0-5]\d)\.(\d{3})$') {
        $h = if ($Matches[1]) { [int]$Matches[1] } else { 0 }
        return $h * 3600 + [int]$Matches[2] * 60 + [int]$Matches[3] + [int]$Matches[4] / 1000.0
    }
    return $null
}

# Lee una pista WebVTT: @{ cues = @(@{ ini; fin; texto }); errores = @() }
function LeerVtt([string]$ruta) {
    $res = @{ cues = New-Object System.Collections.Generic.List[object]; errores = New-Object System.Collections.Generic.List[string] }
    $texto = Leer $ruta
    if ($texto.Length -gt 0 -and $texto[0] -eq [char]0xFEFF) { $texto = $texto.Substring(1) }
    $lineas = $texto -split "`r?`n"
    if ($lineas.Count -eq 0 -or $lineas[0] -notmatch '^WEBVTT([ \t].*)?$') { $res.errores.Add('no empieza por WEBVTT'); return $res }
    $i = 1
    while ($i -lt $lineas.Count) {
        $l = $lineas[$i]
        if ($l -match '-->') {
            if ($l -notmatch '^\s*(\S+)\s+-->\s+(\S+)(\s.*)?$') { $res.errores.Add("línea $($i + 1): tiempo mal escrito «$l»"); $i++; continue }
            $ini = Segundos $Matches[1]; $fin = Segundos $Matches[2]
            if ($null -eq $ini -or $null -eq $fin) { $res.errores.Add("línea $($i + 1): tiempo mal escrito «$l»"); $i++; continue }
            $i++
            $txt = New-Object System.Collections.Generic.List[string]
            while ($i -lt $lineas.Count -and $lineas[$i].Trim().Length -gt 0) { $txt.Add($lineas[$i]); $i++ }
            $n = $res.cues.Count + 1
            if ($txt.Count -eq 0) { $res.errores.Add("cue $n sin texto") }
            if ($fin -le $ini) { $res.errores.Add(("cue {0}: termina ({1:N3} s) antes de empezar ({2:N3} s)" -f $n, $fin, $ini)) }
            if ($res.cues.Count -gt 0 -and $ini -lt $res.cues[$res.cues.Count - 1].fin) { $res.errores.Add(("cue {0}: empieza ({1:N3} s) antes de que acabe el anterior" -f $n, $ini)) }
            $res.cues.Add(@{ ini = $ini; fin = $fin; texto = ($txt -join ' ') })
        } else {
            $i++
        }
    }
    if ($res.cues.Count -eq 0) { $res.errores.Add('no tiene cues') }
    return $res
}

# Los errores de una entrada (teoria o practica) de la ficha de un par
function ErroresEntrada([string]$carpeta, [string]$nombre, $e) {
    $err = New-Object System.Collections.Generic.List[string]
    if ($null -eq $e) { $err.Add("falta la entrada «$nombre»"); return , $err }
    $tarjeta = Campo $e 'tarjeta'; $estado = Campo $e 'estado'; $expositor = Campo $e 'expositor'
    $titulo = Campo $e 'titulo'; $dur = Campo $e 'duracion_s'; $video = Campo $e 'video'; $subs = Campo $e 'subtitulos'
    if (-not ((EsTexto $tarjeta) -and $tarjeta -match '^EF-\d+$')) { $err.Add('tarjeta: debe ser EF-nn') }
    if (-not (EsTexto $expositor)) { $err.Add('falta el expositor') }
    if ($estado -ne 'reserva' -and $estado -ne 'lista') { $err.Add("estado «$estado»: debe ser reserva o lista") }
    foreach ($idioma in 'es', 'en') {
        $ruta = Campo $subs $idioma
        if ($ruta -ne "$nombre.$idioma.vtt") { $err.Add("subtitulos.${idioma}: debe ser «$nombre.$idioma.vtt»") }
    }
    if ($estado -eq 'reserva') {
        foreach ($idioma in 'es', 'en') { $v = Campo $titulo $idioma; if ($null -ne $v -and -not ($v -is [string])) { $err.Add("titulo.${idioma}: debe ser texto o null") } }
        if ($null -ne $dur -and -not (EsNumero $dur)) { $err.Add('duracion_s: debe ser un número o null') }
        if ($null -ne $video -and -not ($video -is [string])) { $err.Add('video: debe ser texto o null') }
        return , $err
    }
    if ($estado -ne 'lista') { return , $err }
    # lista: lo que pide el §4 del enunciado
    foreach ($idioma in 'es', 'en') { if (-not (EsTexto (Campo $titulo $idioma))) { $err.Add("falta el título en $(if ($idioma -eq 'es') { 'español' } else { 'inglés' })") } }
    if (-not ((EsTexto $video) -and $video -match '^https://\S+$')) { $err.Add('video: falta el enlace https') }
    $duracion = $null
    if (-not (EsNumero $dur)) { $err.Add('duracion_s: falta la duración en segundos') }
    elseif ($dur -le 0) { $err.Add("duracion_s: $dur no es una duración") }
    elseif ($dur -gt $MAX_S) { $err.Add(("dura {0} s: más de {1} s (5:00)" -f $dur, $MAX_S)) }
    else { $duracion = [double]$dur }
    $pistas = @{}
    foreach ($idioma in 'es', 'en') {
        $ruta = Join-Path $carpeta "$nombre.$idioma.vtt"
        if (-not (Test-Path -LiteralPath $ruta -PathType Leaf)) { $err.Add("falta la pista $(if ($idioma -eq 'es') { 'ES' } else { 'EN' }): $nombre.$idioma.vtt"); continue }
        $vtt = LeerVtt $ruta
        foreach ($x in $vtt.errores) { $err.Add("$nombre.$idioma.vtt: $x") }
        $pistas[$idioma] = $vtt
    }
    if ($pistas.Count -lt 2) { return , $err }
    $es = $pistas['es'].cues; $en = $pistas['en'].cues
    if ($es.Count -eq 0 -or $en.Count -eq 0) { return , $err }
    if ($es.Count -ne $en.Count) {
        $err.Add(("ES tiene {0} cues y EN {1}: deben ser los mismos" -f $es.Count, $en.Count))
    } else {
        for ($k = 0; $k -lt $es.Count; $k++) {
            $di = [Math]::Abs($es[$k].ini - $en[$k].ini); $df = [Math]::Abs($es[$k].fin - $en[$k].fin)
            if ($di -gt $MARGEN_S -or $df -gt $MARGEN_S) { $err.Add(("cue {0} desincronizado: ES {1:N3}-{2:N3} s, EN {3:N3}-{4:N3} s (más de {5} s)" -f ($k + 1), $es[$k].ini, $es[$k].fin, $en[$k].ini, $en[$k].fin, $MARGEN_S)) }
        }
    }
    if ($null -ne $duracion) {
        foreach ($idioma in 'es', 'en') {
            $c = $pistas[$idioma].cues
            $ultimo = $c[$c.Count - 1].fin
            if ($ultimo -gt $duracion + $MARGEN_S) { $err.Add(("{0}.{1}.vtt: el último cue acaba a los {2:N3} s, después del video ({3} s)" -f $nombre, $idioma, $ultimo, $duracion)) }
            $segundosConSubtitulos = 0.0
            foreach ($cue in $c) {
                $fin = [Math]::Min($duracion, $cue.fin)
                $segundosConSubtitulos += [Math]::Max(0.0, $fin - $cue.ini)
            }
            $cubre = $segundosConSubtitulos / $duracion
            if ($cubre -lt $COBERTURA) { $err.Add(("{0}.{1}.vtt: los subtítulos cubren el {2:P0} del video (mínimo {3:P0})" -f $nombre, $idioma, $cubre, $COBERTURA)) }
        }
    }
    return , $err
}

# Los errores de la ficha de un par (una lista, vacía si está bien)
function ErroresFicha([string]$carpeta, [int]$n) {
    $err = New-Object System.Collections.Generic.List[string]
    $ruta = Join-Path $carpeta 'capsula.json'
    if (-not (Test-Path -LiteralPath $ruta -PathType Leaf)) { $err.Add('falta capsula.json'); return , $err }
    try { $f = (Leer $ruta) | ConvertFrom-Json } catch { $err.Add("capsula.json no es JSON válido: $($_.Exception.Message)"); return , $err }
    if ((Campo $f 'par') -ne $n) { $err.Add("par: debe ser $n") }
    $tema = Campo $f 'tema'
    if (-not ((EsTexto (Campo $tema 'es')) -and (EsTexto (Campo $tema 'en')))) { $err.Add('tema: falta en español o en inglés') }
    foreach ($nombre in $ENTRADAS) {
        foreach ($x in (ErroresEntrada $carpeta $nombre (Campo $f $nombre))) { $err.Add("${nombre}: $x") }
    }
    return , $err
}

# Una línea por par: «par-N: teoria reserva · practica lista» y sus errores
function Resumen([string]$carpeta) {
    try {
        $f = (Leer (Join-Path $carpeta 'capsula.json')) | ConvertFrom-Json
        return (($ENTRADAS | ForEach-Object { "{0} {1}" -f $_, (Campo (Campo $f $_) 'estado') }) -join ' · ')
    } catch { return '' }
}

# --- autoprueba: una muestra completa y casos rotos, en una carpeta temporal ---
function Pista([string]$cabecera, $cues) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("$cabecera`r`n`r`n")
    $k = 0
    foreach ($c in $cues) {
        $k++
        $a = [TimeSpan]::FromSeconds($c[0]); $b = [TimeSpan]::FromSeconds($c[1])
        [void]$sb.Append(("{0}`r`n{1:hh\:mm\:ss\.fff} --> {2:hh\:mm\:ss\.fff}`r`n{3}`r`n`r`n" -f $k, $a, $b, $c[2]))
    }
    return $sb.ToString()
}
function Muestra([string]$dir, [scriptblock]$romper) {
    New-Item -ItemType Directory -Force $dir | Out-Null
    $ficha = [ordered]@{
        par = 1
        tema = [ordered]@{ es = 'Von Neumann, registros y ciclo de instrucción'; en = 'Von Neumann, registers and the instruction cycle' }
        teoria = [ordered]@{
            tarjeta = 'EF-40'; estado = 'lista'; expositor = 'Muestra'
            titulo = [ordered]@{ es = 'Muestra: el ciclo de instrucción'; en = 'Sample: the instruction cycle' }
            duracion_s = 240; video = 'https://example.org/muestra-teoria'
            subtitulos = [ordered]@{ es = 'teoria.es.vtt'; en = 'teoria.en.vtt' }
        }
        practica = [ordered]@{
            tarjeta = 'EF-40'; estado = 'reserva'; expositor = 'Muestra'
            titulo = [ordered]@{ es = $null; en = $null }; duracion_s = $null; video = $null
            subtitulos = [ordered]@{ es = 'practica.es.vtt'; en = 'practica.en.vtt' }
        }
    }
    # 12 cues de 18 s cada 19 s: suman 216 s y cubren el 90 % de 240 s
    $cuesEs = @(); $cuesEn = @()
    for ($k = 0; $k -lt 12; $k++) {
        $cuesEs += , @((2 + 19 * $k), (20 + 19 * $k), "Frase $($k + 1) en español.")
        $cuesEn += , @((2 + 19 * $k + 0.2), (20 + 19 * $k + 0.2), "Sentence $($k + 1) in English.")
    }
    $pistas = @{ es = (Pista 'WEBVTT' $cuesEs); en = (Pista 'WEBVTT' $cuesEn) }
    if ($romper) { & $romper $ficha $pistas }
    [IO.File]::WriteAllText((Join-Path $dir 'capsula.json'), ($ficha | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
    foreach ($idioma in 'es', 'en') { if ($null -ne $pistas[$idioma]) { [IO.File]::WriteAllText((Join-Path $dir "teoria.$idioma.vtt"), $pistas[$idioma], [Text.UTF8Encoding]::new($false)) } }
}

$script:fallos = 0
if ($Autoprueba) {
    $tmp = Join-Path ([IO.Path]::GetTempPath()) ('capsulas-' + [guid]::NewGuid().ToString('N'))
    # nombre, se espera que falle, texto que debe salir, cómo se rompe
    $casos = @(
        @('muestra completa', $false, '', $null),
        @('más de 300 s', $true, 'más de 300 s', { param($f, $p) $f.teoria.duracion_s = 312 }),
        @('falta la pista EN', $true, 'falta la pista EN', { param($f, $p) $p.en = $null }),
        @('cue desincronizado', $true, 'cue 3 desincronizado', { param($f, $p) $p.en = $p.en -replace '00:00:40\.200 --> 00:00:58\.200', '00:00:41.000 --> 00:00:59.000' }),
        @('falta el título EN', $true, 'falta el título en inglés', { param($f, $p) $f.teoria.titulo.en = '' }),
        @('falta el título ES', $true, 'falta el título en español', { param($f, $p) $f.teoria.titulo.es = $null }),
        @('cobertura menor del 85 %', $true, 'cubren el', { param($f, $p) $f.teoria.duracion_s = 290 }),
        @('hueco largo entre cues', $true, 'cubren el', {
            param($f, $p)
            $p.es = Pista 'WEBVTT' @(@(1, 3, 'Inicio'), @(237, 239, 'Final'))
            $p.en = Pista 'WEBVTT' @(@(1, 3, 'Start'), @(237, 239, 'End'))
        }),
        @('distinto número de cues', $true, 'ES tiene 12 cues y EN 11', { param($f, $p) $p.en = $p.en -replace '(?s)12\r\n00:03:31\.200 --> 00:03:49\.200\r\nSentence 12 in English\.\r\n\r\n', '' }),
        @('sin cabecera WEBVTT', $true, 'no empieza por WEBVTT', { param($f, $p) $p.es = $p.es -replace '^WEBVTT', 'VTT' }),
        @('sin enlace https', $true, 'falta el enlace https', { param($f, $p) $f.teoria.video = 'http://example.org/x' }),
        @('estado desconocido', $true, 'debe ser reserva o lista', { param($f, $p) $f.practica.estado = 'publicada' })
    )
    Write-Host "Autoprueba en $tmp"
    try {
        foreach ($c in $casos) {
            $dir = Join-Path $tmp (($c[0] -replace '[^A-Za-z0-9]+', '-').Trim('-'))
            Muestra $dir $c[3]
            $err = ErroresFicha $dir 1
            $detalle = if ($err.Count) { $err -join ' | ' } else { 'sin errores' }
            $bien = if ($c[1]) { $err.Count -gt 0 -and ($detalle -like "*$($c[2])*") } else { $err.Count -eq 0 }
            if ($bien) { Write-Host ("  OK    {0,-26} {1}" -f $c[0], $detalle) }
            else { $script:fallos++; Write-Host ("  FALLA {0,-26} {1} (se esperaba {2})" -f $c[0], $detalle, $(if ($c[1]) { "un error con «$($c[2])»" } else { 'que pasara' })) }
        }
    } finally {
        Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
    Write-Host ("`nRESUMEN: {0} casos, {1} fallos" -f $casos.Count, $script:fallos)
    if ($script:fallos) { exit 1 }
    exit 0
}

$base = Join-Path $Raiz 'capsulas'
Write-Host "Fichas de $base"
$listas = 0
for ($n = 1; $n -le $PARES; $n++) {
    $carpeta = Join-Path $base "par-$n"
    if (-not (Test-Path -LiteralPath $carpeta -PathType Container)) { $script:fallos++; Write-Host "  FALLA par-${n}: falta la carpeta"; continue }
    $err = ErroresFicha $carpeta $n
    $estados = Resumen $carpeta
    $listas += ([regex]::Matches($estados, ' lista')).Count
    if ($err.Count) {
        $script:fallos += $err.Count
        foreach ($x in $err) { Write-Host "  FALLA par-${n}: $x" }
    } else {
        Write-Host "  OK    par-${n}: $estados"
    }
}
$sobran = @(Get-ChildItem -LiteralPath $base -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -notmatch '^par-[1-8]$' })
foreach ($d in $sobran) { $script:fallos++; Write-Host "  FALLA carpeta inesperada: $($d.Name)" }
Write-Host ("`nRESUMEN: {0} pares, {1} de {2} cápsulas en lista, {3} fallos" -f $PARES, $listas, (2 * $PARES), $script:fallos)
if ($script:fallos) { exit 1 }
exit 0
