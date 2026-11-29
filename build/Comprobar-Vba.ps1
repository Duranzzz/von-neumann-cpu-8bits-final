# =====================================================================
#  Comprobar-Vba.ps1 - revisa el código VBA sin abrir Excel (EF-17).
#
#  Lee los .bas y .cls.txt de vba/ y comprueba:
#    1. ASCII: VBA importa el texto en la página de códigos ANSI y pierde
#       los caracteres no ASCII; los textos con tildes pasan por T().
#    2. Option Explicit en cada archivo.
#    3. Declaraciones de módulo antes del primer procedimiento: VBA no
#       reconoce una Const que quede entre dos procedimientos y rompe la
#       compilación entera (regla de ModUtil).
#    4. Mayúsculas: VBA unifica en todo el proyecto cómo se escribe cada
#       identificador. Si vba/ lo escribe de dos maneras, el código del libro
#       deja de coincidir con vba/ (sección 9 de Verificar.ps1; T08 y T45).
#       No mira cadenas ni comentarios.
#  Es la parte de la sección 9 que no necesita Excel: la corre el CI en cada
#  push. -Carpeta permite revisar otra carpeta (por defecto ..\vba).
#  Sale con código 1 si algo falla.
# =====================================================================
param([string]$Carpeta = '')
$ErrorActionPreference = 'Stop'
if (-not $Carpeta) { $Carpeta = Join-Path (Split-Path -Parent $PSScriptRoot) 'vba' }
$archivos = @(Get-ChildItem -LiteralPath $Carpeta -File | Where-Object { $_.Name -match '\.(bas|cls\.txt)$' } | Sort-Object Name)
if ($archivos.Count -eq 0) { throw "No hay archivos .bas ni .cls.txt en $Carpeta" }

$script:fallos = 0
function Falla([string]$t) { $script:fallos++; Write-Host "  FALLA $t" }

$latin1 = [Text.Encoding]::GetEncoding(28591)
$reProc = '^(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+\w'
$reFinProc = '^End\s+(?:Sub|Function|Property)\b'
$reBloque = '^(?:(?:Public|Private)\s+)?(?:Type|Enum)\s+\w'
$reFinBloque = '^End\s+(?:Type|Enum)\b'
# minúsculas -> escritura -> @{ n = apariciones; lugares = las 3 primeras }
$formas = @{}
$totalLineas = 0

foreach ($a in $archivos) {
    $bytes = [IO.File]::ReadAllBytes($a.FullName)

    # 1. ASCII
    $linea = 1; $noAscii = New-Object System.Collections.Generic.List[int]
    foreach ($b in $bytes) {
        if ($b -eq 10) { $linea++ }
        elseif ($b -gt 127 -and -not $noAscii.Contains($linea)) { $noAscii.Add($linea) }
    }
    if ($noAscii.Count) { Falla ("{0}: caracteres no ASCII en las líneas {1}" -f $a.Name, (@($noAscii | Select-Object -First 10) -join ', ')) }

    $lineas = $latin1.GetString($bytes) -split "`r?`n"
    $totalLineas += $lineas.Count
    $enProc = $false; $enBloque = $false; $vistoProc = $false; $explicito = $false
    for ($i = 0; $i -lt $lineas.Count; $i++) {
        if ($lineas[$i] -match '^Attribute\s+VB_') { continue }
        # el código sin cadenas ni comentarios
        $c = [regex]::Replace($lineas[$i], '"(?:[^"]|"")*"', '""')
        $q = $c.IndexOf("'"); if ($q -ge 0) { $c = $c.Substring(0, $q) }
        $c = $c.Trim()
        if ($c -match '^Rem\b') { $c = '' }
        if (-not $c) { continue }

        # 2 y 3. Option Explicit y declaraciones de módulo
        if (-not $vistoProc -and $c -match '^Option\s+Explicit\b') { $explicito = $true }
        if ($enProc) {
            if ($c -match $reFinProc) { $enProc = $false }
        } elseif ($enBloque) {
            if ($c -match $reFinBloque) { $enBloque = $false }
        } elseif ($c -match $reProc) {
            $enProc = $true; $vistoProc = $true
        } else {
            if ($vistoProc) { Falla ("{0}:{1}: declaración de módulo después del primer procedimiento: {2}" -f $a.Name, ($i + 1), $c) }
            if ($c -match $reBloque) { $enBloque = $true }
        }

        # 4. identificadores (sin los números hexadecimales u octales &H.. &O..)
        $sinNumeros = [regex]::Replace($c, '&[HhOo][0-9A-Fa-f]+&?', ' ')
        foreach ($m in [regex]::Matches($sinNumeros, '[A-Za-z][A-Za-z0-9_]*')) {
            $w = $m.Value; $k = $w.ToLowerInvariant()
            # por dentro, sensible a mayúsculas: @{} no lo es
            if (-not $formas.ContainsKey($k)) { $formas[$k] = New-Object System.Collections.Hashtable ([StringComparer]::Ordinal) }
            if (-not $formas[$k].ContainsKey($w)) { $formas[$k][$w] = @{ n = 0; lugares = New-Object System.Collections.Generic.List[string] } }
            $e = $formas[$k][$w]; $e.n++
            if ($e.lugares.Count -lt 3) { $e.lugares.Add(("{0}:{1}" -f $a.Name, ($i + 1))) }
        }
    }
    if (-not $explicito) { Falla ("{0}: falta Option Explicit antes del primer procedimiento" -f $a.Name) }
}

# .PSBase: con una clave «count» o «keys» (identificadores de VBA), $h.Count y
# $h.Keys devolverían esa clave en vez del número de entradas o de las claves
foreach ($k in @($formas.PSBase.Keys | Sort-Object)) {
    if ($formas[$k].PSBase.Count -lt 2) { continue }
    $detalle = foreach ($w in @($formas[$k].PSBase.Keys | Sort-Object -CaseSensitive)) {
        "{0} ({1}: {2})" -f $w, $formas[$k][$w].n, ($formas[$k][$w].lugares -join ', ')
    }
    Falla ("mayúsculas distintas de «{0}»: {1}" -f $k, ($detalle -join ' · '))
}

Write-Host ("Archivos {0}, líneas {1}, identificadores distintos {2}; fallos: {3}" -f $archivos.Count, $totalLineas, $formas.PSBase.Count, $script:fallos)
if ($script:fallos -gt 0) { exit 1 }
