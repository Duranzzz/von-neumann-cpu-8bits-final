# =====================================================================
#  Comprobar-Sitio.ps1 - monta y comprueba el portal de GitHub Pages
#  (EF-34) sin abrir un navegador. Corre igual en Windows PowerShell 5.1 y
#  en PowerShell 7 de Linux, donde lo ejecuta .github/workflows/sitio.yml.
#
#  El sitio publicado es site/ más los archivos del repositorio que sus
#  páginas usan: README.md, README_EN.md, LICENSE, NOTICE.md, docs/,
#  capsulas/, cuantica/salida/ y assets/branding/. -Montar arma esa carpeta
#  (la misma que sube el workflow) y la comprueba:
#    1. Las páginas: las siete de $PAGINAS, cada una con su data-pagina, la
#       hoja de estilos y js/idioma.js. La cabecera (membrete, cátedra,
#       equipo, selector ES/EN y menú) y el pie son idénticos en todas, y
#       el menú enlaza las siete.
#    2. Los textos: site/i18n/<pagina>.es.json y .en.json tienen las mismas
#       claves, ningún texto vacío y los mismos {marcadores}. Cada clave del
#       HTML (data-i18n, data-i18n-html, data-i18n-alt...) existe, el HTML
#       trae el mismo español que el .es.json y no sobra ninguna clave.
#    3. Los enlaces y recursos: cada href y src relativo de las páginas y de
#       los textos de los dos idiomas existe en el sitio montado; cada #ancla
#       existe en su página; documentacion.html?doc= nombra un documento.
#    4. Los documentos que muestra Documentación (js/markdown.js): sus
#       imágenes existen en el sitio y sus enlaces relativos, en el
#       repositorio. Las 8 fichas de capsulas/ se pueden leer y, en cada
#       entrada en «lista» (EF-37), el video es https y sus dos pistas .vtt
#       están en el sitio y empiezan por WEBVTT.
#  -Montar <dir>  carpeta donde se arma el sitio. Si no se da, se usa una
#                 temporal que se borra al terminar.
#  -Red           además pide cada enlace https (GitHub, la UCB, jsDelivr).
#                 Los enlaces a archivos de este repositorio en develop se
#                 comprueban siempre contra la copia local, sin red.
#                 Un 4xx o 5xx es un fallo; un error de red, un aviso.
#  -Raiz          comprueba otra copia del repositorio.
#  -Autoprueba    copia el repositorio a una carpeta temporal, confirma que
#                 la copia pasa y que cada caso roto falla: una traducción
#                 que falta, un enlace roto, una imagen borrada y otros.
#  Sale con código 1 si algo falla.
# =====================================================================
param([string]$Raiz = '', [string]$Montar = '', [switch]$Red, [switch]$Autoprueba)
$ErrorActionPreference = 'Stop'
if (-not $Raiz) { $Raiz = Split-Path -Parent $PSScriptRoot }
$Raiz = [IO.Path]::GetFullPath($Raiz)

# página -> valor de data-pagina y nombre de sus textos en site/i18n
$PAGINAS = [ordered]@{
    'index.html' = 'inicio'; 'simulador.html' = 'simulador'; 'documentacion.html' = 'documentacion'
    'videos.html' = 'videos'; 'cuantica.html' = 'cuantica'; 'equipo.html' = 'equipo'; 'enlaces.html' = 'enlaces'
}
# lo que se copia del repositorio junto a site/
$ARCHIVOS = 'README.md', 'README_EN.md', 'LICENSE', 'NOTICE.md'
$CARPETAS = 'docs', 'capsulas', 'cuantica/salida', 'assets/branding'
# lo que tiene que estar en la cabecera y el pie comunes
$EN_CABECERA = 'id="membrete"', 'assets/branding/ucb-horizontal-claro.png', 'Sede Santa Cruz',
    'CIR · Ciencias Informáticas y Robótica UCB', 'Carrera de Ingeniería en Inteligencia Artificial', 'Arquitectura de Computadoras (SIS-131)',
    'Ing. Paulo César Loayza Carrasco', 'II-2026', '«En mi compu sí le daba»', 'assets/branding/team-logo.jpeg',
    'data-idioma="es"', 'data-idioma="en"'
$EN_PIE = 'assets/branding/ucb-horizontal-oscuro.png', '/blob/develop/LICENSE', 'documentacion.html?doc=aviso'
$ATRIBUTOS = 'alt', 'title', 'aria-label', 'content', 'href'
# los enlaces a este repositorio en develop se comprueban contra la copia local, sin red
$REPO = 'https://github.com/Duranzzz/von-neumann-cpu-8bits-final'
$PARES = 8

$UTF8 = New-Object System.Text.UTF8Encoding($false)
function Leer([string]$ruta) { return [IO.File]::ReadAllText($ruta, $UTF8) }
function Escribir([string]$ruta, [string]$texto) { [IO.File]::WriteAllText($ruta, $texto, $UTF8) }
function Normal([string]$s) { return ([regex]::Replace($s, '\s+', ' ')).Trim() }
function Decodificar([string]$s) { return [System.Net.WebUtility]::HtmlDecode($s) }
function Unir([string]$base, [string]$rel) { return [IO.Path]::GetFullPath((Join-Path $base ($rel -replace '/', [IO.Path]::DirectorySeparatorChar))) }

# Ruta del repositorio de un enlace relativo escrito en el archivo «desde» (también del repositorio).
function Resolver([string]$desde, [string]$enlace) {
    $partes = New-Object System.Collections.Generic.List[string]
    $dir = $desde -split '/'
    for ($i = 0; $i -lt $dir.Count - 1; $i++) { $partes.Add($dir[$i]) }
    foreach ($trozo in ($enlace -split '/')) {
        if ($trozo -eq '..') { if ($partes.Count) { $partes.RemoveAt($partes.Count - 1) } }
        elseif ($trozo -ne '.' -and $trozo -ne '') { $partes.Add($trozo) }
    }
    return ($partes -join '/')
}

# Arma el sitio en $destino tal como lo publica el workflow.
function MontarSitio([string]$raiz, [string]$destino) {
    $destino = [IO.Path]::GetFullPath($destino)
    if ($destino.TrimEnd('\', '/') -eq $raiz.TrimEnd('\', '/')) { throw 'El sitio no se puede montar en la raíz del repositorio.' }
    if (Test-Path -LiteralPath (Join-Path $destino '.git')) { throw "$destino parece un repositorio; no se borra." }
    if (Test-Path -LiteralPath $destino) { Remove-Item -LiteralPath $destino -Recurse -Force }
    New-Item -ItemType Directory -Force $destino | Out-Null
    Get-ChildItem -LiteralPath (Join-Path $raiz 'site') -Force | ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $destino -Recurse -Force }
    foreach ($a in $ARCHIVOS) { Copy-Item -LiteralPath (Join-Path $raiz $a) -Destination $destino -Force }
    foreach ($c in $CARPETAS) {
        $padre = Split-Path -Parent (Unir $destino $c)
        New-Item -ItemType Directory -Force $padre | Out-Null
        Copy-Item -LiteralPath (Unir $raiz $c) -Destination $padre -Recurse -Force
    }
    return $destino
}

function LeerJson([string]$ruta) {
    $obj = (Leer $ruta) | ConvertFrom-Json
    $dic = [ordered]@{}
    foreach ($p in $obj.PSObject.Properties) { $dic[$p.Name] = $p.Value }
    return $dic
}

# Las etiquetas de un HTML: @{ tag; attrs; fin (índice tras la etiqueta) }
function Etiquetas([string]$html) {
    $lista = New-Object System.Collections.Generic.List[object]
    foreach ($m in [regex]::Matches($html, '<([a-zA-Z][a-zA-Z0-9]*)\b([^>]*?)/?>')) {
        $lista.Add(@{ tag = $m.Groups[1].Value.ToLower(); attrs = $m.Groups[2].Value; fin = $m.Index + $m.Length })
    }
    return $lista
}
function Atributo([string]$attrs, [string]$nombre) {
    $m = [regex]::Match($attrs, '(?:^|\s)' + [regex]::Escape($nombre) + '="([^"]*)"')
    if ($m.Success) { return $m.Groups[1].Value }
    return $null
}

# Devuelve la lista de fallos del sitio montado en $sitio.
function ErroresSitio([string]$raiz, [string]$sitio, [bool]$conRed) {
    $err = New-Object System.Collections.Generic.List[string]
    $externos = New-Object System.Collections.Generic.SortedSet[string]
    $i18n = Join-Path $sitio 'i18n'

    # --- 1. páginas, cabecera y pie ---------------------------------
    $html = @{}
    foreach ($p in $PAGINAS.Keys) {
        $ruta = Join-Path $sitio $p
        if (-not (Test-Path -LiteralPath $ruta)) { $err.Add("falta la página $p"); continue }
        $html[$p] = (Leer $ruta) -replace "`r`n", "`n"
    }
    foreach ($f in Get-ChildItem -LiteralPath (Join-Path $raiz 'site') -Filter *.html) {
        if (-not $PAGINAS.Contains($f.Name)) { $err.Add("la página $($f.Name) no está en la lista de páginas del comprobador") }
    }
    $cabeceraRef = $null; $pieRef = $null
    foreach ($p in $PAGINAS.Keys) {
        if (-not $html.ContainsKey($p)) { continue }
        $h = $html[$p]
        if ($h -notmatch '<html lang="es">') { $err.Add("${p}: falta <html lang=""es"">") }
        $dp = [regex]::Match($h, '<body[^>]*\sdata-pagina="([^"]+)"')
        if (-not $dp.Success -or $dp.Groups[1].Value -cne $PAGINAS[$p]) { $err.Add("${p}: data-pagina debe ser «$($PAGINAS[$p])»") }
        if ($h -notmatch '<script src="js/idioma\.js"></script>') { $err.Add("${p}: falta js/idioma.js en <head>") }
        if ($h -notmatch 'href="css/estilo\.css(?:\?v=[a-f0-9]{12})?"') { $err.Add("${p}: falta css/estilo.css") }
        foreach ($b in @(@('CABECERA', 'la cabecera'), @('PIE', 'el pie'))) {
            $m = [regex]::Match($h, "(?s)<!-- $($b[0]):INICIO -->.*?<!-- $($b[0]):FIN -->")
            if (-not $m.Success) { $err.Add("${p}: falta $($b[1]) entre sus marcadores"); continue }
            if ($b[0] -eq 'CABECERA') {
                if ($null -eq $cabeceraRef) { $cabeceraRef = $m.Value; $refCab = $p }
                elseif ($m.Value -cne $cabeceraRef) { $err.Add("${p}: la cabecera no es idéntica a la de $refCab") }
            } else {
                if ($null -eq $pieRef) { $pieRef = $m.Value; $refPie = $p }
                elseif ($m.Value -cne $pieRef) { $err.Add("${p}: el pie no es idéntico al de $refPie") }
            }
        }
    }
    if ($cabeceraRef) {
        foreach ($x in $EN_CABECERA) { if (-not $cabeceraRef.Contains($x)) { $err.Add("a la cabecera le falta «$x»") } }
        foreach ($p in $PAGINAS.Keys) { if (-not $cabeceraRef.Contains("<a href=""$p"" data-pagina=""$($PAGINAS[$p])""")) { $err.Add("el menú no enlaza $p") } }
    }
    if ($pieRef) { foreach ($x in $EN_PIE) { if (-not $pieRef.Contains($x)) { $err.Add("al pie le falta «$x»") } } }

    # --- 2. textos ES/EN ----------------------------------------------
    $js = ''
    foreach ($f in Get-ChildItem -LiteralPath (Join-Path $sitio 'js') -Filter *.js) { $js += (Leer $f.FullName) + "`n" }
    $textos = @{}
    foreach ($nombre in @('comun') + @($PAGINAS.Values)) {
        foreach ($idioma in 'es', 'en') {
            $ruta = Join-Path $i18n "$nombre.$idioma.json"
            if (-not (Test-Path -LiteralPath $ruta)) { $err.Add("falta i18n/$nombre.$idioma.json"); $textos["$nombre.$idioma"] = [ordered]@{}; continue }
            try { $textos["$nombre.$idioma"] = LeerJson $ruta } catch { $err.Add("i18n/$nombre.$idioma.json no es JSON válido: $($_.Exception.Message)"); $textos["$nombre.$idioma"] = [ordered]@{} }
            foreach ($k in @($textos["$nombre.$idioma"].Keys)) {
                $v = $textos["$nombre.$idioma"][$k]
                if (-not ($v -is [string]) -or $v.Trim().Length -eq 0) { $err.Add("i18n/$nombre.${idioma}: «$k» está vacío o no es texto") }
            }
        }
        $es = $textos["$nombre.es"]; $en = $textos["$nombre.en"]
        foreach ($k in $es.Keys) {
            if (-not $en.Contains($k)) { $err.Add("i18n/${nombre}: «$k» no tiene traducción al inglés"); continue }
            $mEs = @([regex]::Matches([string]$es[$k], '\{\w+\}') | ForEach-Object { $_.Value } | Sort-Object -Unique) -join ','
            $mEn = @([regex]::Matches([string]$en[$k], '\{\w+\}') | ForEach-Object { $_.Value } | Sort-Object -Unique) -join ','
            if ($mEs -cne $mEn) { $err.Add("i18n/${nombre}: «$k» tiene marcadores distintos (ES: $mEs; EN: $mEn)") }
        }
        foreach ($k in $en.Keys) { if (-not $es.Contains($k)) { $err.Add("i18n/${nombre}: «$k» está en inglés pero no en español") } }
    }
    $usadas = @{}   # "pagina.clave" o "comun.clave"
    foreach ($p in $PAGINAS.Keys) {
        if (-not $html.ContainsKey($p)) { continue }
        $h = $html[$p]; $pag = $PAGINAS[$p]
        foreach ($e in (Etiquetas $h)) {
            foreach ($tipo in @('data-i18n', 'data-i18n-html') + @($ATRIBUTOS | ForEach-Object { "data-i18n-$_" })) {
                $clave = Atributo $e.attrs $tipo
                if ($null -eq $clave) { continue }
                if ($clave.StartsWith('comun.')) { $dic = $textos['comun.es']; $k = $clave.Substring(6); $usadas["comun.$k"] = $true }
                else { $dic = $textos["$pag.es"]; $k = $clave; $usadas["$pag.$k"] = $true }
                if (-not $dic.Contains($k)) { $err.Add("${p}: la clave «$clave» no está en los textos"); continue }
                $esperado = [string]$dic[$k]
                if ($tipo -eq 'data-i18n' -or $tipo -eq 'data-i18n-html') {
                    $cierre = $h.IndexOf("</$($e.tag)>", $e.fin)
                    if ($cierre -lt 0) { $err.Add("${p}: «$clave» sin cierre </$($e.tag)>"); continue }
                    $interior = $h.Substring($e.fin, $cierre - $e.fin)
                    if ($tipo -eq 'data-i18n') {
                        if ($interior.Contains('<')) { $err.Add("${p}: «$clave» tiene HTML; usa data-i18n-html"); continue }
                        $actual = Normal (Decodificar $interior)
                    } else { $actual = Normal $interior }
                } else {
                    $nombreAttr = $tipo.Substring(10)
                    $actual = Atributo $e.attrs $nombreAttr
                    if ($null -eq $actual) { $err.Add("${p}: «$clave» pide el atributo $nombreAttr, que no está"); continue }
                    $actual = Decodificar $actual
                }
                if ($actual -cne (Normal $esperado) -and $actual -cne $esperado) { $err.Add("${p}: el texto de «$clave» no coincide con i18n/$(if ($clave.StartsWith('comun.')) { 'comun' } else { $pag }).es.json") }
            }
        }
    }
    foreach ($m in [regex]::Matches($js, "\bt\(\s*'([^']+)'")) {
        $clave = $m.Groups[1].Value
        $hay = $false
        foreach ($n in @($PAGINAS.Values)) { if ($textos["$n.es"].Contains($clave)) { $hay = $true } }
        if ($clave.StartsWith('comun.') -and $textos['comun.es'].Contains($clave.Substring(6))) { $hay = $true }
        if (-not $hay) { $err.Add("js: t('$clave') no está en ningún texto") }
    }
    foreach ($nombre in @('comun') + @($PAGINAS.Values)) {
        foreach ($k in $textos["$nombre.es"].Keys) {
            if ($usadas.ContainsKey("$nombre.$k")) { continue }
            $literal = if ($nombre -eq 'comun') { "'comun.$k'" } else { "'$k'" }
            if (-not $js.Contains($literal)) { $err.Add("i18n/${nombre}: sobra la clave «$k» (no la usa ninguna página)") }
        }
    }

    # --- 3. enlaces y recursos de las páginas ------------------------
    $documentos = @{}
    $mdJs = Join-Path $sitio 'js/markdown.js'
    if (Test-Path -LiteralPath $mdJs) {
        foreach ($m in [regex]::Matches((Leer $mdJs), "(\w+): \{ es: '([^']+)', en: '([^']+)' \}")) {
            $documentos[$m.Groups[1].Value] = @($m.Groups[2].Value, $m.Groups[3].Value)
        }
    }
    if ($documentos.Count -eq 0) { $err.Add('js/markdown.js: no se encontró la lista DOCUMENTOS') }
    foreach ($p in $PAGINAS.Keys) {
        if (-not $html.ContainsKey($p)) { continue }
        $pag = $PAGINAS[$p]
        $fuentes = New-Object System.Collections.Generic.List[string]
        $fuentes.Add($html[$p])
        foreach ($idioma in 'es', 'en') {
            foreach ($n in 'comun', $pag) {
                foreach ($k in $textos["$n.$idioma"].Keys) {
                    $v = [string]$textos["$n.$idioma"][$k]
                    if ($k -like '*_href') { $fuentes.Add(" href=""$v""") } else { $fuentes.Add($v) }
                }
            }
        }
        $ids = @{}
        foreach ($m in [regex]::Matches($html[$p], '\sid="([^"]+)"')) { $ids[$m.Groups[1].Value] = $true }
        $vistos = @{}
        foreach ($fuente in $fuentes) {
            foreach ($m in [regex]::Matches($fuente, '\s(?:href|src)="([^"]*)"')) {
                $url = Decodificar $m.Groups[1].Value
                if ($vistos.ContainsKey($url)) { continue }
                $vistos[$url] = $true
                if ($url -eq '') { $err.Add("${p}: hay un enlace vacío"); continue }
                $propio = [regex]::Match($url, '^' + [regex]::Escape($REPO) + '/(?:blob|tree)/develop/([^?#]+)')
                if ($propio.Success) {
                    if (-not (Test-Path -LiteralPath (Unir $raiz ([Uri]::UnescapeDataString($propio.Groups[1].Value))))) { $err.Add("${p}: «$url» apunta a un archivo que no está en el repositorio") }
                    continue
                }
                if ($url -match '^https?://') { [void]$externos.Add($url); continue }
                if ($url -match '^(mailto|tel):') { continue }
                if ($url.StartsWith('#')) { if (-not $ids.ContainsKey($url.Substring(1))) { $err.Add("${p}: el ancla $url no existe en la página") }; continue }
                $camino = ($url -split '[?#]')[0]
                if (-not (Test-Path -LiteralPath (Unir $sitio $camino))) { $err.Add("${p}: enlace roto «$url»"); continue }
                $q = [regex]::Match($url, '^documentacion\.html\?doc=([^&#]+)')
                if ($q.Success -and -not $documentos.ContainsKey($q.Groups[1].Value)) { $err.Add("${p}: «$url» nombra un documento que no existe") }
            }
        }
    }

    # --- 4. documentos, fichas y scripts -----------------------------
    $mds = @($documentos.Values | ForEach-Object { $_ } | Sort-Object -Unique)
    foreach ($md in $mds) {
        $ruta = Unir $sitio $md
        if (-not (Test-Path -LiteralPath $ruta)) { $err.Add("Documentación: falta $md en el sitio"); continue }
        $texto = Leer $ruta
        $imagenes = @([regex]::Matches($texto, '!\[[^\]]*\]\(\s*<?([^)\s>]+)') | ForEach-Object { $_.Groups[1].Value })
        $imagenes += @([regex]::Matches($texto, '\s(?:src|srcset)="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
        foreach ($img in ($imagenes | Sort-Object -Unique)) {
            if ($img -match '^[a-z]+:') { continue }
            $destino = Resolver $md ($img -split '[?#]')[0]
            if (-not (Test-Path -LiteralPath (Unir $sitio $destino))) { $err.Add("Documentación: ${md} usa la imagen $img, que no está en el sitio") }
        }
        foreach ($m in [regex]::Matches($texto, '(?<!!)\[[^\]]*\]\(\s*<?([^)\s>]+)')) {
            $enlace = $m.Groups[1].Value
            if ($enlace -match '^([a-z]+:|#)') { continue }
            $destino = Resolver $md ($enlace -split '#')[0]
            if (-not (Test-Path -LiteralPath (Unir $raiz $destino))) { $err.Add("Documentación: ${md} enlaza $enlace, que no está en el repositorio") }
        }
    }
    for ($n = 1; $n -le $PARES; $n++) {
        $ficha = Join-Path $sitio "capsulas/par-$n/capsula.json"
        if (-not (Test-Path -LiteralPath $ficha)) { $err.Add("Videos: falta capsulas/par-$n/capsula.json"); continue }
        try { $datos = (Leer $ficha) | ConvertFrom-Json } catch { $err.Add("Videos: capsulas/par-$n/capsula.json no es JSON válido"); continue }
        foreach ($entrada in 'teoria', 'practica') {
            $p = $datos.PSObject.Properties[$entrada]
            if ($null -eq $p) { $err.Add("Videos: par-$n no tiene la entrada $entrada"); continue }
            $e = $p.Value
            if ([string]$e.estado -ne 'lista') { continue }
            if ([string]$e.video -notmatch '^https://') { $err.Add("Videos: par-$n/$entrada está en lista sin enlace https al video") }
            foreach ($l in 'es', 'en') {
                $nombre = [string]$e.subtitulos.$l
                $pista = Join-Path $sitio "capsulas/par-$n/$nombre"
                if (-not $nombre -or -not (Test-Path -LiteralPath $pista -PathType Leaf)) { $err.Add("Videos: par-$n/$entrada está en lista y falta la pista $l ($nombre)"); continue }
                if (-not (Leer $pista).TrimStart([char]0xFEFF).StartsWith('WEBVTT')) { $err.Add("Videos: la pista par-$n/$nombre no empieza por WEBVTT") }
            }
        }
    }
    # las URL fijas de los scripts; no las que se arman con ${…} ni un «https://» suelto
    foreach ($m in [regex]::Matches($js, "https://[^'""\s``)]+")) {
        $u = $m.Value.TrimEnd('/')
        if ($u.Contains('${') -or $u -notmatch '^https://[^/]+\.[^/]+') { continue }
        [void]$externos.Add($u)
    }

    # --- 5. enlaces externos (con -Red) ------------------------------
    $script:externos = $externos
    if ($conRed) {
        if ($PSVersionTable.PSVersion.Major -lt 6) { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 }
        foreach ($url in $externos) {
            $codigo = 0; $aviso = $null
            for ($intento = 1; $intento -le 3 -and $codigo -eq 0; $intento++) {
                foreach ($metodo in 'Head', 'Get') {
                    try {
                        $r = Invoke-WebRequest -Uri $url -Method $metodo -UseBasicParsing -MaximumRedirection 5 -TimeoutSec 30 -Headers @{ 'User-Agent' = 'Comprobar-Sitio' }
                        $codigo = [int]$r.StatusCode; break
                    } catch {
                        $resp = $_.Exception.Response
                        if ($null -ne $resp) { $codigo = [int]$resp.StatusCode; if ($codigo -eq 405 -and $metodo -eq 'Head') { $codigo = 0; continue }; break }
                        $aviso = $_.Exception.Message
                    }
                }
                if ($codigo -eq 0 -and $intento -lt 3) { Start-Sleep -Seconds 2 }
            }
            if ($codigo -ge 400) { $err.Add("enlace externo $url responde $codigo") }
            elseif ($codigo -eq 0) { Write-Host "  AVISO $url no respondió: $aviso" }
            else { Write-Host "  OK    $codigo $url" }
        }
    }
    return $err
}

function Informar([string]$titulo, $errores) {
    if ($errores.Count) { foreach ($e in $errores) { Write-Host "  FALLA $e" } }
    else { Write-Host "  OK    $titulo" }
}

$script:fallos = 0

if ($Autoprueba) {
    $tmp = Join-Path ([IO.Path]::GetTempPath()) ('sitio-' + [guid]::NewGuid().ToString('N'))
    $copia = Join-Path $tmp 'repo'
    New-Item -ItemType Directory -Force $copia | Out-Null
    Get-ChildItem -LiteralPath $Raiz -Force | Where-Object { $_.Name -notin '.git', '.worktrees', '_site', 'node_modules', 'parciales', 'imgs' } |
        ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $copia -Recurse -Force }
    # una ficha de muestra en «lista» (EF-37), que solo existe en la copia
    $muestra = @('capsulas/par-1/capsula.json', 'capsulas/par-1/muestra-teoria.es.vtt', 'capsulas/par-1/muestra-teoria.en.vtt')
    $fichaMuestra = '{ "par": 1, "tema": { "es": "Muestra", "en": "Sample" }, ' +
        '"teoria": { "tarjeta": "EF-40", "estado": "lista", "expositor": "Muestra", "titulo": { "es": "Muestra", "en": "Sample" }, ' +
        '"duracion_s": 6, "video": "https://example.org/muestra.webm", "subtitulos": { "es": "muestra-teoria.es.vtt", "en": "muestra-teoria.en.vtt" } }, ' +
        '"practica": { "tarjeta": "EF-40", "estado": "reserva", "expositor": "Muestra", "titulo": { "es": null, "en": null }, ' +
        '"duracion_s": null, "video": null, "subtitulos": { "es": "practica.es.vtt", "en": "practica.en.vtt" } } }'
    $vttEs = "WEBVTT`r`n`r`n1`r`n00:00:00.500 --> 00:00:05.500`r`nFrase de muestra.`r`n"
    $vttEn = "WEBVTT`r`n`r`n1`r`n00:00:00.500 --> 00:00:05.500`r`nSample sentence.`r`n"
    # nombre, archivo de la copia, texto que se busca, por qué se cambia, texto que debe salir
    $casos = @(
        @('copia sin cambios', $null, $null, $null, ''),
        @('falta una traducción', 'site/i18n/inicio.en.json', '"h1": "8-bit CPU and Main Memory Simulator",', '', '«h1» no tiene traducción al inglés'),
        @('clave solo en inglés', 'site/i18n/simulador.en.json', '"titulo":', '"extra": "Extra", "titulo":', 'está en inglés pero no en español'),
        @('texto vacío', 'site/i18n/videos.en.json', '"Pair {n}"', '""', 'está vacío'),
        @('marcador perdido', 'site/i18n/simulador.en.json', 'Latest release: {version}, published', 'Latest release, published', 'marcadores distintos'),
        @('clave inexistente', 'site/enlaces.html', 'data-i18n="repo"', 'data-i18n="repositorio"', '«repositorio» no está en los textos'),
        @('HTML distinto del español', 'site/videos.html', '>Videos</h1>', '>Vídeos</h1>', 'no coincide con i18n/videos.es.json'),
        @('enlace interno roto', 'site/index.html', 'href="documentacion.html" data-i18n="boton_documentacion"', 'href="documentation.html" data-i18n="boton_documentacion"', 'enlace roto «documentation.html»'),
        @('enlace roto en inglés', 'site/i18n/simulador.en.json', 'doc=manual', 'doc=manuel', 'nombra un documento que no existe'),
        @('imagen borrada', 'docs/img/instalacion-2-riesgo.png', $null, $null, 'instalacion-2-riesgo.png'),
        @('cabecera distinta', 'site/equipo.html', '<div><dt data-i18n="comun.semestre_t">Semestre</dt><dd>II-2026</dd></div>', '', 'la cabecera no es idéntica'),
        @('ancla inexistente', 'site/index.html', 'href="#contenido"', 'href="#principal"', 'el ancla #principal no existe'),
        @('enlace roto al repositorio', 'site/i18n/cuantica.en.json', 'docs/cuantica/TEORIA_EN.md', 'docs/cuantica/THEORY.md', 'apunta a un archivo que no está en el repositorio'),
        @('cápsula lista con sus pistas', $muestra, '*crear*', @($fichaMuestra, $vttEs, $vttEn), ''),
        @('cápsula lista sin pista EN', $muestra[0..1], '*crear*', @($fichaMuestra, $vttEs), 'falta la pista en'),
        @('imagen rota en el README', 'README_EN.md', '](docs/img/vista-cpu.png)', '](docs/img/vista-cpu2.png)', 'vista-cpu2.png')
    )
    Write-Host "Autoprueba en $tmp"
    try {
        foreach ($c in $casos) {
            $caso = Join-Path $tmp 'caso'
            if (Test-Path -LiteralPath $caso) { Remove-Item -LiteralPath $caso -Recurse -Force }
            Copy-Item -LiteralPath $copia -Destination $caso -Recurse -Force
            $cambiado = $true
            if ($c[2] -eq '*crear*') {
                for ($k = 0; $k -lt $c[1].Count; $k++) { Escribir (Unir $caso $c[1][$k]) $c[3][$k] }
            } elseif ($c[1]) {
                $ruta = Unir $caso $c[1]
                if ($null -eq $c[2]) { Remove-Item -LiteralPath $ruta -Force }
                else {
                    $antes = Leer $ruta
                    $despues = $antes.Replace($c[2], $c[3])
                    $cambiado = $despues -cne $antes
                    Escribir $ruta $despues
                }
            }
            if (-not $cambiado) { $script:fallos++; Write-Host ("  FALLA {0,-28} el cambio no encontró «{1}»" -f $c[0], $c[2]); continue }
            $sitio = MontarSitio $caso (Join-Path $tmp '_site')
            $err = ErroresSitio $caso $sitio $false
            $detalle = if ($err.Count) { $err -join ' | ' } else { 'sin errores' }
            $bien = if ($c[4]) { $err.Count -gt 0 -and ($detalle -like "*$($c[4])*") } else { $err.Count -eq 0 }
            if ($bien) { Write-Host ("  OK    {0,-28} {1}" -f $c[0], $detalle) }
            else { $script:fallos++; Write-Host ("  FALLA {0,-28} {1} (se esperaba {2})" -f $c[0], $detalle, $(if ($c[4]) { "un error con «$($c[4])»" } else { 'que pasara' })) }
        }
    } finally {
        Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
    Write-Host ("`nRESUMEN: {0} casos, {1} fallos" -f $casos.Count, $script:fallos)
    if ($script:fallos) { exit 1 }
    exit 0
}

$temporal = -not $Montar
if ($temporal) { $Montar = Join-Path ([IO.Path]::GetTempPath()) ('sitio-' + [guid]::NewGuid().ToString('N')) }
try {
    $sitio = MontarSitio $Raiz $Montar
    $n = @(Get-ChildItem -LiteralPath $sitio -Recurse -File).Count
    Write-Host "Sitio montado en $sitio ($n archivos)"
    $err = ErroresSitio $Raiz $sitio ([bool]$Red)
    $script:fallos = $err.Count
    Informar ("{0} páginas, textos ES/EN, enlaces y recursos" -f $PAGINAS.Count) $err
    Write-Host ("  {0} enlaces externos{1}" -f $script:externos.Count, $(if ($Red) { ', comprobados' } else { ' sin comprobar (usa -Red)' }))
} finally {
    if ($temporal) { Remove-Item -LiteralPath $Montar -Recurse -Force -ErrorAction SilentlyContinue }
}
Write-Host ("`nRESUMEN: {0} fallos" -f $script:fallos)
if ($script:fallos) { exit 1 }
exit 0
