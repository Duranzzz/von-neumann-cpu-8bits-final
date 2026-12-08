# =====================================================================
#  Comprobar-Docs.ps1 - comprueba la documentación en español e inglés sin
#  abrir Excel (EF-14). Corre igual en Windows PowerShell 5.1 y en
#  PowerShell 7 de Linux, donde la ejecuta el workflow de GitHub Actions:
#    1. Pares README.md / README_EN.md y docs/MANUAL.md / docs/MANUAL_EN.md:
#       las mismas secciones numeradas («## N. …»), en el mismo orden.
#    2. Bloques generados por Exportar-Doc.ps1 (ISA, TRAZA, MICROPALABRA y,
#       desde EF-29, ECUACIONES):
#       una vez en cada README, el inicio antes del fin, las mismas filas en
#       los dos idiomas y la cabecera en el idioma de cada README.
#    3. Enlaces relativos de los cuatro documentos: el archivo existe y, si
#       llevan ancla (#…), también el encabezado, con la regla de GitHub.
#    4. Un documento en inglés enlaza la versión en inglés de otro cuando
#       existe (README_EN.md, MANUAL_EN.md); solo el selector de idioma
#       («Español») lleva a la española.
#    5. Las tablas generadas de README_EN.md no llevan términos en español
#       ni letras con tilde.
#    6. Imágenes (EF-31): cada ![texto](ruta) de los cuatro documentos lleva
#       texto alternativo y es un PNG; cada archivo de docs/img es un PNG de
#       250 KB o menos y se usa en algún documento en español y en alguno en
#       inglés. Si falta una imagen enlazada, ya falla el punto 3.
#    7. Diagramas Mermaid (EF-32): cada par tiene los mismos diagramas, del
#       mismo tipo y en el mismo orden, y cada README tiene al menos 7.
#  Con -Raiz comprueba una copia del repositorio (la prueba negativa de
#  EF-14). Sale con código 1 si algo falla.
# =====================================================================
param([string]$Raiz = '')
$ErrorActionPreference = 'Stop'
if (-not $Raiz) { $Raiz = Split-Path -Parent $PSScriptRoot }
$Raiz = [IO.Path]::GetFullPath($Raiz)

$script:fallos = 0; $script:correctas = 0
function Falla([string]$t) { $script:fallos++; Write-Host "  FALLA $t" }
function Bien([string]$t) { $script:correctas++; Write-Host "  OK    $t" }

$Pares = @(@('README.md', 'README_EN.md'), @('docs/MANUAL.md', 'docs/MANUAL_EN.md'))
$Bloques = 'ISA', 'TRAZA', 'MICROPALABRA', 'ECUACIONES'
# la cabecera de cada tabla generada, en español y en inglés
$Cabeceras = @{
    ISA          = @('| Opcode | Instrucción |', '| Opcode | Instruction |')
    TRAZA        = @('| # | Dir | Instrucción |', '| # | Addr | Instruction |')
    MICROPALABRA = @('| Bit | Señal |', '| Bit | Signal |')
    ECUACIONES   = @('| Bit | Señal | Ecuación de activación |', '| Bit | Signal | Activation equation |')
}
# palabras de las tablas en español que no deben aparecer en las inglesas
$TerminosEs = @('Instrucción', 'Operación', 'Modo', 'Señal', 'Significado', 'Nivel activo', 'alto',
    'Detiene', 'No opera', 'cola', 'teclado', 'inmediato', 'implícito', 'directo', 'registro',
    'puerto', 'salta', 'salto', 'solo', 'fin', 'Ciclos', 'Efecto', 'instrucciones', 'reloj',
    'Pone', 'Carga', 'Línea', 'lectura', 'escritura', 'interno', 'dato', 'si')

function Ruta([string]$rel) { return [IO.Path]::GetFullPath((Join-Path $Raiz $rel)) }
function Leer([string]$ruta) { return ([IO.File]::ReadAllText($ruta, [Text.UTF8Encoding]::new($false)) -replace "`r`n", "`n") }

# líneas fuera de los bloques de código cercados (```), con su número
function LineasDeTexto([string]$texto) {
    $res = New-Object System.Collections.Generic.List[object]
    $enCodigo = $false; $n = 0
    foreach ($l in $texto.Split("`n")) {
        $n++
        if ($l -match '^\s*(```|~~~)') { $enCodigo = -not $enCodigo; continue }
        if (-not $enCodigo) { $res.Add(@{ n = $n; t = $l }) }
    }
    return , $res
}

# el ancla que GitHub da a un encabezado: el texto que se ve, en minúsculas,
# sin lo que no sea letra, número, espacio, guion o guion bajo, y cada
# espacio cambiado por un guion
function Ancla([string]$encabezado) {
    $t = $encabezado -replace '!\[([^\]]*)\]\([^)]*\)', '$1' -replace '\[([^\]]*)\]\([^)]*\)', '$1'
    $t = $t -replace '<[^>]+>', '' -replace '`', '' -replace '\*\*|__', '' -replace '(?<![\p{L}\p{N}])[*_]|[*_](?![\p{L}\p{N}])', ''
    $t = $t.Trim().ToLowerInvariant()
    $t = [regex]::Replace($t, '[^\p{L}\p{M}\p{N}\p{Pc} \-]', '')
    return $t.Replace(' ', '-')
}

# anclas de un documento: sus encabezados (con -1, -2… si se repiten) y las
# etiquetas <a id> / <a name>
$cacheAnclas = @{}
function AnclasDe([string]$ruta) {
    if ($cacheAnclas.ContainsKey($ruta)) { return , $cacheAnclas[$ruta] }
    $vistas = @{}; $res = New-Object System.Collections.Generic.HashSet[string]
    foreach ($l in (LineasDeTexto (Leer $ruta))) {
        if ($l.t -match '^(#{1,6})\s+(.+?)\s*#*\s*$') {
            $a = Ancla $Matches[2]
            if ($vistas.ContainsKey($a)) { $vistas[$a]++; [void]$res.Add("$a-$($vistas[$a])") } else { $vistas[$a] = 0; [void]$res.Add($a) }
        }
        foreach ($m in [regex]::Matches($l.t, '<a\s+(?:id|name)="([^"]+)"')) { [void]$res.Add($m.Groups[1].Value) }
    }
    $cacheAnclas[$ruta] = $res
    return , $res
}

# la versión en inglés de un documento, si existe: X.md -> X_EN.md
function VersionIngles([string]$ruta) {
    if ($ruta -notmatch '\.md$' -or $ruta -match '_EN\.md$') { return '' }
    $en = $ruta -replace '\.md$', '_EN.md'
    if (Test-Path -LiteralPath $en -PathType Leaf) { return $en }
    return ''
}

# --- 1. secciones numeradas ------------------------------------------------
Write-Host 'Secciones numeradas'
$textos = @{}
foreach ($par in $Pares) {
    $nums = @()
    foreach ($rel in $par) {
        $r = Ruta $rel
        if (-not (Test-Path -LiteralPath $r -PathType Leaf)) { Falla "falta $rel"; $nums += , $null; continue }
        $textos[$rel] = Leer $r
        $lineas = LineasDeTexto $textos[$rel]     # la lista entera: sin enumerarla en una tubería
        $nums += , (@($lineas | Where-Object { $_.t -match '^##\s+(\d+)\.\s' } | ForEach-Object { [void]($_.t -match '^##\s+(\d+)\.\s'); [int]$Matches[1] }) -join ' ')
    }
    if ($null -eq $nums[0] -or $null -eq $nums[1]) { continue }
    if ($nums[0] -eq $nums[1] -and $nums[0]) { Bien ("{0} = {1}: secciones {2}" -f $par[0], $par[1], $nums[0]) }
    else { Falla ("{0} ({1}) frente a {2} ({3})" -f $par[0], $nums[0], $par[1], $nums[1]) }
}

# --- 2. bloques generados --------------------------------------------------
Write-Host 'Bloques generados'
function Bloque([string]$texto, [string]$marca) {
    $ini = "<!-- $($marca):INICIO -->"; $fin = "<!-- $($marca):FIN -->"
    $a = $texto.IndexOf($ini); $b = $texto.IndexOf($fin)
    if ($a -lt 0 -or $b -lt 0) { return @{ error = 'faltan sus marcadores' } }
    if ($texto.IndexOf($ini, $a + 1) -ge 0 -or $texto.IndexOf($fin, $b + 1) -ge 0) { return @{ error = 'marcadores repetidos' } }
    if ($b -lt $a) { return @{ error = 'el fin va antes del inicio' } }
    $cuerpo = $texto.Substring($a + $ini.Length, $b - $a - $ini.Length).Trim()
    return @{ cuerpo = $cuerpo; filas = @($cuerpo.Split("`n") | Where-Object { $_.StartsWith('|') }).Count }
}
$bloquesEn = @{}
if ($textos.ContainsKey('README.md') -and $textos.ContainsKey('README_EN.md')) {
    foreach ($marca in $Bloques) {
        $es = Bloque $textos['README.md'] $marca; $en = Bloque $textos['README_EN.md'] $marca
        if ($es.error) { Falla "README.md, bloque $($marca): $($es.error)"; continue }
        if ($en.error) { Falla "README_EN.md, bloque $($marca): $($en.error)"; continue }
        $bloquesEn[$marca] = $en.cuerpo
        $cabEs = $es.cuerpo.StartsWith($Cabeceras[$marca][0]); $cabEn = $en.cuerpo.StartsWith($Cabeceras[$marca][1])
        if ($es.filas -eq $en.filas -and $cabEs -and $cabEn) { Bien ("{0}: {1} filas en los dos, cabecera en el idioma de cada README" -f $marca, $es.filas) }
        else { Falla ("{0}: filas {1} (ES) y {2} (EN); cabecera ES {3}, EN {4}" -f $marca, $es.filas, $en.filas, $cabEs, $cabEn) }
    }
}

# --- 3 y 4. enlaces relativos ----------------------------------------------
Write-Host 'Enlaces relativos'
foreach ($rel in @($Pares | ForEach-Object { $_ })) {
    if (-not $textos.ContainsKey($rel)) { continue }
    $ruta = Ruta $rel; $dir = Split-Path -Parent $ruta
    $esIngles = $rel -match '_EN\.md$'
    $n = 0; $malos = 0
    foreach ($l in (LineasDeTexto $textos[$rel])) {
        # sin el código en línea, que puede tener corchetes
        $linea = $l.t -replace '`[^`]*`', '``'
        foreach ($m in [regex]::Matches($linea, '!?\[([^\]]*)\]\(\s*<?([^)\s>]+)>?(?:\s+"[^"]*")?\s*\)')) {
            $texto = $m.Groups[1].Value; $destino = $m.Groups[2].Value
            if ($destino -match '^(https?|mailto|ftp):' -or $destino.StartsWith('//')) { continue }
            $n++
            $partes = $destino.Split('#', 2)
            $archivo = [Uri]::UnescapeDataString($partes[0])
            $ancla = if ($partes.Count -gt 1) { [Uri]::UnescapeDataString($partes[1]) } else { '' }
            $objetivo = if ($archivo) { [IO.Path]::GetFullPath((Join-Path $dir $archivo)) } else { $ruta }
            if (-not (Test-Path -LiteralPath $objetivo)) { $malos++; Falla ("{0}:{1} enlace a {2}: no existe" -f $rel, $l.n, $destino); continue }
            if ($ancla -and $objetivo -match '\.md$' -and -not (AnclasDe $objetivo).Contains($ancla.ToLowerInvariant())) {
                $malos++; Falla ("{0}:{1} enlace a {2}: no hay un encabezado con esa ancla" -f $rel, $l.n, $destino); continue
            }
            if ($esIngles -and $texto -ne 'Español') {
                $en = VersionIngles $objetivo
                if ($en) { $malos++; Falla ("{0}:{1} enlace a {2}: el documento tiene versión en inglés ({3})" -f $rel, $l.n, $destino, (Split-Path -Leaf $en)) }
            }
        }
    }
    if ($malos -eq 0) { Bien ("{0}: {1} enlaces relativos correctos{2}" -f $rel, $n, $(if ($esIngles) { ', todos a documentos en inglés' } else { '' })) }
}

# --- 5. tablas en inglés -----------------------------------------------------
Write-Host 'Tablas generadas en inglés'
foreach ($marca in $Bloques) {
    if (-not $bloquesEn.ContainsKey($marca)) { continue }
    $hallados = @($TerminosEs | Where-Object { $bloquesEn[$marca] -match ('(?<![\p{L}])' + [regex]::Escape($_) + '(?![\p{L}])') })
    $tildes = @([regex]::Matches($bloquesEn[$marca], '[áéíóúüñÁÉÍÓÚÜÑ¿¡]') | ForEach-Object { $_.Value } | Select-Object -Unique)
    if ($hallados.Count -eq 0 -and $tildes.Count -eq 0) { Bien "README_EN.md, $($marca): sin términos en español" }
    else { Falla ("README_EN.md, {0}: términos en español {1}{2}" -f $marca, ($hallados -join ', '), $(if ($tildes) { "; letras " + ($tildes -join ' ') } else { '' })) }
}

# --- 6. imágenes ---------------------------------------------------------------
Write-Host 'Imágenes'
$dirImg = Ruta 'docs/img'
$usoEs = @{}; $usoEn = @{}; $malasImg = 0; $nRefs = 0
foreach ($rel in @($Pares | ForEach-Object { $_ })) {
    if (-not $textos.ContainsKey($rel)) { continue }
    $dir = Split-Path -Parent (Ruta $rel)
    foreach ($l in (LineasDeTexto $textos[$rel])) {
        $linea = $l.t -replace '`[^`]*`', '``'
        foreach ($m in [regex]::Matches($linea, '!\[([^\]]*)\]\(\s*<?([^)\s>]+)>?(?:\s+"[^"]*")?\s*\)')) {
            $destino = $m.Groups[2].Value
            if ($destino -match '^(https?|mailto|ftp):' -or $destino.StartsWith('//')) { continue }
            $nRefs++
            $objetivo = [IO.Path]::GetFullPath((Join-Path $dir ([Uri]::UnescapeDataString($destino.Split('#')[0]))))
            if (-not $m.Groups[1].Value.Trim()) { $malasImg++; Falla ("{0}:{1} imagen {2} sin texto alternativo" -f $rel, $l.n, $destino) }
            if ($objetivo -notmatch '\.png$') { $malasImg++; Falla ("{0}:{1} imagen {2}: no es PNG" -f $rel, $l.n, $destino) }
            if ($rel -match '_EN\.md$') { $usoEn[$objetivo] = $true } else { $usoEs[$objetivo] = $true }
        }
    }
}
$archivosImg = @()
if (Test-Path -LiteralPath $dirImg -PathType Container) { $archivosImg = @([IO.Directory]::GetFiles($dirImg) | Sort-Object) }
foreach ($a in $archivosImg) {
    $nombre = 'docs/img/' + [IO.Path]::GetFileName($a)
    $completa = [IO.Path]::GetFullPath($a)
    if ($completa -notmatch '\.png$') { $malasImg++; Falla "$nombre no es PNG"; continue }
    $kb = (Get-Item -LiteralPath $a).Length / 1KB
    if ($kb -gt 250) { $malasImg++; Falla ("{0} pesa {1:N0} KB (máximo 250)" -f $nombre, $kb) }
    if (-not $usoEs.ContainsKey($completa)) { $malasImg++; Falla "$nombre no se usa en README.md ni en docs/MANUAL.md" }
    if (-not $usoEn.ContainsKey($completa)) { $malasImg++; Falla "$nombre no se usa en README_EN.md ni en docs/MANUAL_EN.md" }
}
if ($malasImg -eq 0) { Bien ("docs/img: {0} imágenes de 250 KB o menos, todas usadas en español y en inglés; {1} enlaces de imagen con texto alternativo" -f $archivosImg.Count, $nRefs) }

# --- 7. diagramas Mermaid -----------------------------------------------------
Write-Host 'Diagramas Mermaid'
# los 7 de cada README: arquitectura, bus con buffers tri-estado, ciclo de
# instrucción, Unidad de Control, fallos de página, caché y Gitflow
$MinimoMermaid = 7
foreach ($par in $Pares) {
    if (-not ($textos.ContainsKey($par[0]) -and $textos.ContainsKey($par[1]))) { continue }
    $tipos = @()
    foreach ($rel in $par) { $tipos += , (@([regex]::Matches($textos[$rel], '(?m)^```mermaid[ \t]*\n[ \t]*(\S+)') | ForEach-Object { $_.Groups[1].Value }) -join ' ') }
    $n = @($tipos[0] -split ' ' | Where-Object { $_ }).Count
    $minimo = if ($par[0] -eq 'README.md') { $MinimoMermaid } else { 0 }
    if ($tipos[0] -ceq $tipos[1] -and $n -ge $minimo) { Bien ("{0} = {1}: {2} diagramas Mermaid, del mismo tipo y en el mismo orden" -f $par[0], $par[1], $n) }
    else { Falla ("{0} ({1}) frente a {2} ({3}); mínimo {4}" -f $par[0], $tipos[0], $par[1], $tipos[1], $minimo) }
}

Write-Host ''
Write-Host ("RESUMEN: {0} correctas, {1} fallos" -f $script:correctas, $script:fallos)
if ($script:fallos -gt 0) { exit 1 }
