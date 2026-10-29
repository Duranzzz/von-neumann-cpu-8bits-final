# =====================================================================
#  Comprobar-Paleta.ps1 - comprueba la paleta del equipo sin abrir Excel.
#
#    1. Cada color sale del logo (assets/branding/team-logo.jpeg, 1600 x 1600): mediana
#       de los píxeles de una zona conocida, con hasta 10 de diferencia
#       por canal (el JPEG suaviza los trazos finos). La rejilla no es un
#       trazo del logo: es el fondo + 15h en cada canal.
#    2. Contraste WCAG 2.x de cada par texto/fondo que permiten las reglas
#       del README (sección 12): texto normal >= 4,5:1, grande >= 3:1.
#       Los pares prohibidos se listan con su valor, como referencia.
#  Sale con código 1 si algo falla.
# =====================================================================
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$Paleta = [ordered]@{
    fondo   = '#0E1B14'
    verde   = '#2DA865'
    ambar   = '#E1A744'
    crema   = '#EDEBDE'
    gris    = '#BCBEB1'
    rejilla = '#233029'
    blanco  = '#FFFFFF'     # fondo claro de la hoja y de los documentos
}

# zonas del logo: x0, x1, y0, y1 y qué píxeles cuentan
$Zonas = [ordered]@{
    fondo = @{ x = 0, 330;    y = 0, 1100;    filtro = { $true } }                              # margen izquierdo
    verde = @{ x = 548, 586;  y = 515, 553;   filtro = { $true } }                              # celda A4
    ambar = @{ x = 925, 1010; y = 360, 442;   filtro = { param($p) $p.R -gt 180 -and $p.B -lt 110 } }  # cursor
    crema = @{ x = 360, 1240; y = 1150, 1230; filtro = { param($p) $p.R + $p.G + $p.B -gt 600 } }      # «EN MI COMPU»
    gris  = @{ x = 560, 572;  y = 150, 190;   filtro = { $true } }                              # patilla superior
}

$script:fallos = 0
function Falla([string]$t) { $script:fallos++; Write-Host "  FALLA $t" }
function Canales([string]$hex) { return @(1, 3, 5 | ForEach-Object { [Convert]::ToInt32($hex.Substring($_, 2), 16) }) }
function Luminancia([string]$hex) {
    $l = @(Canales $hex | ForEach-Object { $c = $_ / 255.0; if ($c -le 0.03928) { $c / 12.92 } else { [Math]::Pow(($c + 0.055) / 1.055, 2.4) } })
    return 0.2126 * $l[0] + 0.7152 * $l[1] + 0.0722 * $l[2]
}
function Contraste([string]$a, [string]$b) {
    $x = Luminancia $a; $y = Luminancia $b
    return ([Math]::Max($x, $y) + 0.05) / ([Math]::Min($x, $y) + 0.05)
}
function Mediana($v) { $o = @($v | Sort-Object); return $o[[int][Math]::Floor($o.Count / 2)] }

# --- 1. colores del logo ---------------------------------------------------
Write-Host 'Colores del logo'
$img = [System.Drawing.Bitmap]::FromFile((Join-Path (Split-Path -Parent $PSScriptRoot) 'assets\branding\team-logo.jpeg'))
try {
    if ($img.Width -ne 1600 -or $img.Height -ne 1600) { Falla "el logo mide $($img.Width) x $($img.Height); las zonas suponen 1600 x 1600" }
    foreach ($nombre in $Zonas.Keys) {
        # zonas grandes: un píxel de cada 4; trazos finos (cursor, patilla): todos
        $z = $Zonas[$nombre]; $px = [System.Collections.Generic.List[object]]::new()
        $paso = if (($z.x[1] - $z.x[0]) * ($z.y[1] - $z.y[0]) -gt 20000) { 4 } else { 1 }
        for ($x = $z.x[0]; $x -le $z.x[1]; $x += $paso) {
            for ($y = $z.y[0]; $y -le $z.y[1]; $y += $paso) { $p = $img.GetPixel($x, $y); if (& $z.filtro $p) { $px.Add($p) } }
        }
        $medido = '#{0:X2}{1:X2}{2:X2}' -f (Mediana ($px | ForEach-Object R)), (Mediana ($px | ForEach-Object G)), (Mediana ($px | ForEach-Object B))
        $dif = 0; $a = Canales $Paleta[$nombre]; $b = Canales $medido
        for ($k = 0; $k -lt 3; $k++) { $dif = [Math]::Max($dif, [Math]::Abs($a[$k] - $b[$k])) }
        $txt = "{0,-7} {1}  logo {2}  diferencia {3}" -f $nombre, $Paleta[$nombre], $medido, $dif
        if ($dif -le 10) { Write-Host "  OK    $txt" } else { Falla $txt }
    }
} finally { $img.Dispose() }
$esperada = '#{0:X2}{1:X2}{2:X2}' -f @(Canales $Paleta.fondo | ForEach-Object { $_ + 0x15 })
if ($Paleta.rejilla -eq $esperada) { Write-Host "  OK    rejilla $($Paleta.rejilla)  = fondo + 15h" } else { Falla "rejilla $($Paleta.rejilla), esperada $esperada (fondo + 15h)" }

# --- 2. contraste ----------------------------------------------------------
#   texto / fondo / mínimo (4,5 texto normal, 3 texto grande, 0 = prohibido)
$Pares = @(
    @('crema', 'fondo', 4.5), @('gris', 'fondo', 4.5), @('verde', 'fondo', 4.5), @('ambar', 'fondo', 4.5),
    @('crema', 'rejilla', 4.5), @('gris', 'rejilla', 4.5), @('verde', 'rejilla', 4.5), @('ambar', 'rejilla', 4.5),
    @('fondo', 'blanco', 4.5), @('fondo', 'crema', 4.5),
    @('fondo', 'verde', 4.5), @('fondo', 'ambar', 4.5), @('fondo', 'gris', 4.5),
    @('verde', 'blanco', 3),
    @('verde', 'crema', 0), @('ambar', 'blanco', 0), @('ambar', 'crema', 0), @('gris', 'blanco', 0), @('gris', 'crema', 0),
    @('crema', 'verde', 0), @('blanco', 'verde', 0), @('crema', 'ambar', 0), @('rejilla', 'fondo', 0)
)
Write-Host "`nContraste (texto sobre fondo)"
foreach ($par in $Pares) {
    $r = Contraste $Paleta[$par[0]] $Paleta[$par[1]]
    $uso = switch ($par[2]) { 4.5 { 'texto normal' } 3 { 'solo texto grande' } default { 'prohibido como texto' } }
    $txt = "{0,-7} sobre {1,-7} {2,6:N2}:1  {3}" -f $par[0], $par[1], $r, $uso
    if ($par[2] -eq 0) { Write-Host "  --    $txt" }
    elseif ($r -ge $par[2]) { Write-Host "  OK    $txt" }
    else { Falla $txt }
}

Write-Host ("`nRESUMEN: {0} fallos" -f $script:fallos)
if ($script:fallos -gt 0) { exit 1 }
