# =====================================================================
#  Comprobar-Layout.ps1 - comprueba la geometría del mapa sin abrir Excel.
#
#  Lee Layout.ps1 y verifica:
#    1. ninguna forma ni panel de celdas se solapa con otro;
#    2. cada uno queda dentro de una zona (o de una unidad de la CPU);
#    3. zonas dentro del lienzo, sin solaparse, y alineadas a la rejilla,
#       igual que los paneles de celdas y las reservas de fuera de la CPU;
#    4. ningún cable ni guía atraviesa una región reservada, y todos sus
#       tramos son horizontales o verticales;
#    5. cada ruta se resuelve con aristas existentes y cada flujo nombra
#       puntos que existen;
#    6. los ramales del bus interno caben con sus dos puntas de flecha.
#  Sale con código 1 si algo falla. Úsalo antes de generar el libro.
# =====================================================================
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Layout.ps1"

function Rect($n, $x, $y, $w, $h) { [pscustomobject]@{ n = $n; x0 = [double]$x; y0 = [double]$y; x1 = [double]$x + $w; y1 = [double]$y + $h } }
# solape estricto: compartir un borde no cuenta
function Cruza($a, $b) { return ($a.x0 -lt $b.x1 - 0.5) -and ($b.x0 -lt $a.x1 - 0.5) -and ($a.y0 -lt $b.y1 - 0.5) -and ($b.y0 -lt $a.y1 - 0.5) }
function Dentro($a, $b) { return ($a.x0 -ge $b.x0) -and ($a.x1 -le $b.x1) -and ($a.y0 -ge $b.y0) -and ($a.y1 -le $b.y1) }
function Alineado($r) { return (($r.x0 % $GRID_X) -eq 0) -and (($r.y0 % $GRID_Y) -eq 0) -and (($r.x1 % $GRID_X) -eq 0) -and (($r.y1 % $GRID_Y) -eq 0) }

$script:fallos = 0
function Falla([string]$t) { $script:fallos++; Write-Host "  FALLA $t" }

# --- hojas: todo lo que se dibuja dentro de las zonas ------------------------
$hojas = @()
foreach ($c in $Cajas) { $hojas += Rect ("CAJA_" + $c.n) $c.x $c.y $c.w $c.h }
foreach ($r in $Reservas) { $hojas += Rect $r.n $r.x $r.y $r.w $r.h }
foreach ($p in $PanelesCeldas) { $rc = RectCeldas $p; $hojas += Rect $p.n $rc.x $rc.y $rc.w $rc.h }
$hojas += Rect 'FLAGS' $Flags.x $Flags.y $Flags.w $Flags.h
$hojas += Rect 'ALU' $Alu.x $Alu.y $Alu.w $Alu.h
foreach ($m in $Muxes) { $hojas += Rect $m.n ($m.cx - $m.mediaAbajo) $m.y0 (2 * $m.mediaAbajo) ($m.y1 - $m.y0) }
$hojas += Rect 'UNO' $CajaUno.x $CajaUno.y $CajaUno.w $CajaUno.h
$hojas += Rect 'OPCHIP' $ChipOperacion.x $ChipOperacion.y $ChipOperacion.w $ChipOperacion.h
$hojas += Rect 'PRIM' $PanelPrim.x $PanelPrim.y $PanelPrim.w $PanelPrim.h
$anchoMem = 0; foreach ($col in $MEM_TABLA.cols) { $anchoMem += $col.w }
$hojas += Rect 'MEM_TABLA' $MEM_TABLA.x ($MEM_TABLA.y - 14) $anchoMem (14 + $MEM_TABLA.filas * $MEM_TABLA.hFila)
foreach ($f in $Fases) { $hojas += Rect $f.n $f.x $FaseGeo.y $FaseGeo.w $FaseGeo.h }
$hojas += Rect 'DECOD' $PanelDecod.x $PanelDecod.y $PanelDecod.w $PanelDecod.h
$hojas += Rect 'LISTA' $ListaMicro.x $ListaTitulo.y $ListaMicro.w (($ListaMicro.y - $ListaTitulo.y) + ($ListaMicro.n - 1) * $ListaMicro.sep + $ListaMicro.h)
$hojas += Rect 'NARRA' $PanelNarracion.x $PanelNarracion.y $PanelNarracion.w $PanelNarracion.h
foreach ($e in $Etiquetas) { $hojas += Rect $e.n $e.x $e.y $e.w $e.h }
foreach ($e in $BusExterno.etiquetas) { $hojas += Rect $e.n $e.x $e.y $e.w $e.h }
foreach ($ln in $BusExterno.lineas) { $hojas += Rect $ln.n $ln.x $BusExterno.lineaGeo.y $BusExterno.lineaGeo.w $BusExterno.lineaGeo.h }
foreach ($tb in $Triestado) { $hojas += Rect $tb.n $tb.x $tb.y $(if ($tb.w) { $tb.w } else { $TriGeo.w }) $TriGeo.h }
$hojas += Rect $TriNota.n $TriNota.x $TriNota.y $TriNota.w $TriNota.h
$hojas += Rect $PanelControl.n $PanelControl.x $PanelControl.y $PanelControl.w $PanelControl.h
$hojas += Rect $LamparaFault.n $LamparaFault.x $LamparaFault.y $LamparaFault.w $LamparaFault.h   # EF-24

# 1. sin solapes
for ($i = 0; $i -lt $hojas.Count; $i++) {
    for ($j = $i + 1; $j -lt $hojas.Count; $j++) {
        if (Cruza $hojas[$i] $hojas[$j]) { Falla ("solape {0} / {1}" -f $hojas[$i].n, $hojas[$j].n) }
    }
}

# 2. cada hoja dentro de una unidad de la CPU o, si no, de una zona
$rectZonas = $Zonas | ForEach-Object { Rect $_.n $_.x $_.y $_.w $_.h }
$rectUnidades = $Paneles | ForEach-Object { Rect $_.n $_.x $_.y $_.w $_.h }
foreach ($h in $hojas) {
    $p = @($rectUnidades | Where-Object { Dentro $h $_ }) + @($rectZonas | Where-Object { Dentro $h $_ })
    if ($p.Count -eq 0) { Falla ("{0} fuera de toda zona" -f $h.n) }
}

# 3. zonas: lienzo, sin solapes y alineadas; unidades dentro de la CPU
$lienzo = Rect 'LIENZO' 0 0 $LAM_W $LAM_H
$cpu = $rectZonas | Where-Object { $_.n -eq 'PANEL_CPU' }
for ($i = 0; $i -lt $rectZonas.Count; $i++) {
    if (-not (Dentro $rectZonas[$i] $lienzo)) { Falla ("{0} fuera del lienzo" -f $rectZonas[$i].n) }
    if (-not (Alineado $rectZonas[$i])) { Falla ("{0} no está alineada a la rejilla" -f $rectZonas[$i].n) }
    for ($j = $i + 1; $j -lt $rectZonas.Count; $j++) { if (Cruza $rectZonas[$i] $rectZonas[$j]) { Falla ("zonas {0} / {1}" -f $rectZonas[$i].n, $rectZonas[$j].n) } }
}
foreach ($u in $rectUnidades) { if (-not (Dentro $u $cpu)) { Falla ("{0} fuera de la CPU" -f $u.n) } }
for ($i = 0; $i -lt $rectUnidades.Count; $i++) {
    for ($j = $i + 1; $j -lt $rectUnidades.Count; $j++) { if (Cruza $rectUnidades[$i] $rectUnidades[$j]) { Falla ("unidades {0} / {1}" -f $rectUnidades[$i].n, $rectUnidades[$j].n) } }
}
foreach ($p in $PanelesCeldas) { $rc = RectCeldas $p; if (-not (Alineado (Rect $p.n $rc.x $rc.y $rc.w $rc.h))) { Falla ("{0} no está alineado" -f $p.n) } }
foreach ($r in $Reservas) {
    $rr = Rect $r.n $r.x $r.y $r.w $r.h
    if (-not (Dentro $rr $cpu) -and -not (Alineado $rr)) { Falla ("{0} no está alineada a la rejilla" -f $r.n) }
}

# 4. cables y guías: tramos ortogonales, sin atravesar reservas ni títulos
#    (el ancho del título se estima: unas 6,6 unidades por carácter)
$obstaculos = @($Reservas | ForEach-Object { Rect $_.n $_.x $_.y $_.w $_.h })
$obstaculos += @($Triestado | ForEach-Object { Rect $_.n $_.x $_.y $(if ($_.w) { $_.w } else { $TriGeo.w }) $TriGeo.h })
$obstaculos += Rect $PanelControl.n $PanelControl.x $PanelControl.y $PanelControl.w $PanelControl.h
foreach ($z in @($Zonas) + @($Paneles)) {
    if (-not $z.titulo) { continue }
    $tx = if ($z.tx) { $z.tx } else { $z.x }
    $obstaculos += Rect ("TIT_" + $z.n) $tx ($z.y - 17) (6.6 * $z.titulo.Length) 14
}
$polis = @()
foreach ($e in $Aristas) { $polis += [pscustomobject]@{ n = $e.n; pts = (PuntosArista $e 1) } }
foreach ($g in $Guias) { $polis += [pscustomobject]@{ n = $g.n; pts = $g.pts } }
foreach ($c in $BusExterno.carriles) { $polis += [pscustomobject]@{ n = $c.n; pts = @(@($c.x0, $c.y), @($c.x1, $c.y)) } }
foreach ($pl in $polis) {
    for ($k = 0; $k -lt $pl.pts.Count - 1; $k++) {
        $a = $pl.pts[$k]; $b = $pl.pts[$k + 1]
        if ($a[0] -ne $b[0] -and $a[1] -ne $b[1]) { Falla ("{0}: tramo diagonal" -f $pl.n) }
        $seg = Rect 'seg' ([Math]::Min($a[0], $b[0])) ([Math]::Min($a[1], $b[1])) ([Math]::Abs($a[0] - $b[0])) ([Math]::Abs($a[1] - $b[1]))
        foreach ($r in $obstaculos) { if (Cruza $seg $r) { Falla ("{0} cruza {1}" -f $pl.n, $r.n) } }
    }
}

# 5. rutas y flujos
$rutas = TodasLasRutas
foreach ($id in $rutas.Keys) {
    $s = $rutas[$id]
    for ($k = 0; $k -lt $s.Count - 1; $k++) {
        if (-not (EsPasoInterno $s[$k] $s[$k + 1])) {
            try { [void](AristaEntre $s[$k] $s[$k + 1]) } catch { Falla "ruta ${id}: $($_.Exception.Message)" }
        }
    }
}
foreach ($fl in $Flujos) {
    foreach ($p in $fl.puntos) {
        if (-not $Nodos.Contains($p) -and -not $Conexiones.Contains($p)) { Falla ("flujo «{0}»: punto {1} inexistente" -f $fl.n, $p) }
    }
}

# 6. ramales del bus interno
foreach ($c in $EnBus.Keys) {
    $p = $Nodos[$EnBus[$c].p]; $j = $Nodos[$EnBus[$c].j]
    $largo = [Math]::Abs($p[1] - $j[1]) + [Math]::Abs($p[0] - $j[0])
    if ($largo -lt 40) { Falla ("ramal de {0} corto ({1})" -f $c, $largo) }
}

# 7. vista Demo (#145): sus botones, en la fila 0 sobre la Unidad de Control,
#    dentro del panel izquierdo, por encima de las zonas, a la derecha del
#    título CPU (300 pt de etiqueta = 375 de lámina) y sin solaparse
$izqDemo = $VistaDemo.izquierda
$filaDemo = Rect 'VISTA_DEMO_UC fila 0' ($izqDemo.c0 * $GRID_X) 0 (($izqDemo.c1 - $izqDemo.c0 + 1) * $GRID_X) $GRID_Y
$titCpu = $Zonas | Where-Object { $_.n -eq 'PANEL_CPU' }
$titCpu = Rect 'TIT_PANEL_CPU' $titCpu.x ($titCpu.y - 17) 375 14
$botDemo = @($VistaDemo.botones | ForEach-Object { Rect $_.n $_.x $VistaDemo.botonesY $_.w $VistaDemo.botonesH })
for ($i = 0; $i -lt $botDemo.Count; $i++) {
    if (-not (Dentro $botDemo[$i] $filaDemo)) { Falla ("{0} fuera de la fila 0 del panel izquierdo de la vista Demo" -f $botDemo[$i].n) }
    if (Cruza $botDemo[$i] $titCpu) { Falla ("{0} tapa el título CPU" -f $botDemo[$i].n) }
    for ($j = $i + 1; $j -lt $botDemo.Count; $j++) { if (Cruza $botDemo[$i] $botDemo[$j]) { Falla ("solape {0} / {1}" -f $botDemo[$i].n, $botDemo[$j].n) } }
}
$logDemo = $PanelesCeldas | Where-Object { $_.n -eq 'CELDAS_LOG' }
if ($VistaDemo.derecha.c0 -ne $logDemo.col -or $VistaDemo.derecha.c1 -ne $logDemo.col + $logDemo.cols - 1 -or $VistaDemo.derecha.f1 -lt $logDemo.fila + $logDemo.filas - 1) { Falla 'el panel derecho de la vista Demo no encuadra CELDAS_LOG' }
$ucDemo = $Paneles | Where-Object { $_.n -eq 'PANEL_UC' }
if ($ucDemo.x -lt $izqDemo.c0 * $GRID_X -or $ucDemo.x + $ucDemo.w -gt ($izqDemo.c1 + 1) * $GRID_X -or $ucDemo.y + $ucDemo.h -gt ($izqDemo.f1 + 1) * $GRID_Y) { Falla 'el panel izquierdo de la vista Demo no encuadra PANEL_UC' }

Write-Host ("Formas {0}, zonas {1}, reservas {2}, guías {3}, aristas {4}, rutas {5}, flujos {6}; fallos: {7}" -f $hojas.Count, $rectZonas.Count, $Reservas.Count, $Guias.Count, $Aristas.Count, $rutas.Count, $Flujos.Count, $script:fallos)
if ($script:fallos -gt 0) { exit 1 }
