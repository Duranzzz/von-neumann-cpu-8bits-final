# =====================================================================
#  Emitir-Svg.ps1 - vista previa del mapa sin abrir Excel.
#  Consume Layout.ps1 y escribe preview.svg + preview.html.
#  -Ruta ilumina una ruta de ejemplo (p.ej. 'MDR>AX') para ver el resaltado.
# =====================================================================
param(
    [string]$Salida = "$PSScriptRoot\preview.svg",
    [string]$Ruta = 'MDR>AX',
    [string]$Recorte = ''      # "x y w h" en coordenadas de lámina, para ampliar una zona
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Layout.ps1"

$sb = [System.Text.StringBuilder]::new()
function W($s) { [void]$sb.AppendLine($s) }
function Esc($s) { return ("$s" -replace '&', '&amp;' -replace '<', '&lt;' -replace '>', '&gt;') }
function PtsStr($pts) { return (($pts | ForEach-Object { "$($_[0]),$($_[1])" }) -join ' ') }

$vb = if ($Recorte) { $Recorte } else { "0 0 $LAM_W $LAM_H" }
W ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="{2}" width="{0}" height="{1}" font-family="Segoe UI, Arial, sans-serif">' -f $LAM_W, $LAM_H, $vb)
W ('<rect x="0" y="0" width="{0}" height="{1}" fill="#FFFFFF"/>' -f $LAM_W, $LAM_H)
W '<defs>'
foreach ($c in @(@('off', $PAL.BUS_OFF), @('on', $PAL.BUS_ON), @('ctl', $PAL.CTRL_OFF), @('neg', '404040'))) {
    W ('<marker id="m{0}" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="3.2" markerHeight="3.2" orient="auto-start-reverse"><path d="M0,0 L10,5 L0,10 z" fill="#{1}"/></marker>' -f $c[0], $c[1])
}
W '</defs>'

# zonas del mapa (en Excel, el fondo es relleno de celdas y el contorno una forma)
foreach ($z in $Zonas) {
    $grosor = if ($z.grosor) { $z.grosor } else { 1.25 }
    W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#{4}" stroke="#{5}" stroke-width="{6}"/>' -f $z.x, $z.y, $z.w, $z.h, $z.fill, $z.line, $grosor)
    $tx = if ($z.tx) { $z.tx } else { $z.x }
    if ($z.titulo) { W ('<text x="{0}" y="{1}" font-size="11" font-weight="bold" fill="#{2}">{3}</text>' -f $tx, ($z.y - 6), $z.tc, (Esc $z.titulo)) }
}

# paneles de celdas: en la vista previa, un recuadro con su nombre
$textoCeldas = @{ CELDAS_LOG = 'Micro-operation log (cells)'; CELDAS_MATRIZ = 'RAM matrix 16 × 16 (cells)'; CELDAS_INSPECTOR = 'Cell inspector (cells)'; CELDAS_EJEMPLO = 'Example selector · Load'; CELDAS_SWAP = 'Swap area 16 pages × 32 B (cells)' }
foreach ($pc in $PanelesCeldas) {
    $rc = RectCeldas $pc
    W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#FFFFFF" stroke="#1F3864" stroke-width="0.8"/>' -f $rc.x, $rc.y, $rc.w, $rc.h)
    W ('<text x="{0}" y="{1}" font-size="10" font-weight="bold" fill="#1F3864">{2}</text>' -f ($rc.x + 6), ($rc.y + 14), (Esc $textoCeldas[$pc.n]))
}

# unidades de la CPU
foreach ($p in $Paneles) {
    W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#{4}" stroke="#{5}" stroke-width="1.25"/>' -f $p.x, $p.y, $p.w, $p.h, $p.fill, $p.line)
    if ($p.titulo) { W ('<text x="{0}" y="{1}" font-size="11" font-weight="bold" fill="#{2}">{3}</text>' -f $p.x, ($p.y - 6), $p.tc, (Esc $p.titulo)) }
}

# regiones reservadas
foreach ($r in $Reservas) {
    W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" rx="4" fill="#FFFFFF" fill-opacity="0.65" stroke="#{4}" stroke-dasharray="4,3"/>' -f $r.x, $r.y, $r.w, $r.h, $PAL.RES_LINE)
    $tam = if ($r.tri) { 7 } else { 9 }
    W ('<text x="{0}" y="{1}" font-size="{4}" font-style="italic" text-anchor="middle" fill="#{2}">{3}</text>' -f ($r.x + $r.w / 2), ($r.y + $r.h / 2 + 3), $PAL.RES_TXT, (Esc $r.t), $tam)
}

# bus externo: carriles, nombres y nota
foreach ($c in $BusExterno.carriles) {
    W ('<line x1="{0}" y1="{2}" x2="{1}" y2="{2}" stroke="#{3}" stroke-width="1" stroke-dasharray="5,3" opacity="0.75"/>' -f $c.x0, $c.x1, $c.y, $c.color)
    if ($c.t) { W ('<text x="{0}" y="{1}" font-size="8" font-weight="bold" fill="#{2}">{3}</text>' -f $c.tx, ($c.y - 3), $c.color, (Esc $c.t)) }
}
$nt = $BusExterno.nota
W ('<text x="{0}" y="{1}" font-size="8" font-style="italic" text-anchor="end" fill="#{2}">{3}</text>' -f ($nt.x + $nt.w), ($nt.y + 9), $PAL.RES_TXT, (Esc $nt.t))

# guías de los flujos reservados y puntos de enganche sobre los carriles
foreach ($gd in $Guias) {
    $colorG = switch ($gd.tipo) { 'va' { $PAL.BUS_VA } 'dir' { $PAL.BUS_DIR } 'dat' { $PAL.BUS_DAT } 'ctrl' { $PAL.BUS_CTRL } default { '7F7F7F' } }
    $ms = if ($gd.punta -eq 'ambas') { ' marker-start="url(#mneg)"' } else { '' }
    W ('<polyline points="{0}" fill="none" stroke="#{1}" stroke-width="1.4" stroke-dasharray="5,3"{2} marker-end="url(#mneg)"/>' -f (PtsStr $gd.pts), $colorG, $ms)
}
foreach ($k in $Conexiones.Keys) {
    $pt = $Conexiones[$k]
    $carril = $BusExterno.carriles | Where-Object { $_.y -eq $pt[1] } | Select-Object -First 1
    if ($carril) { W ('<circle cx="{0}" cy="{1}" r="3" fill="#{2}"/>' -f $pt[0], $pt[1], $carril.color) }
}

# primitivas de memoria
$pr = $PanelPrim
W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" rx="5" fill="#FFFFFF" stroke="#{4}"/>' -f $pr.x, $pr.y, $pr.w, $pr.h, $PAL.MEM_LINE)
W ('<text x="{0}" y="{1}" font-size="9" font-weight="bold" fill="#8C4526">Primitivas de memoria</text><text x="{0}" y="{2}" font-size="8.5" fill="#404040">Read(address)  →  MemRead</text><text x="{0}" y="{3}" font-size="8.5" fill="#404040">Write(address, value)  →  MemWrite</text>' -f ($pr.x + 8), ($pr.y + 16), ($pr.y + 34), ($pr.y + 48))
W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" rx="4" fill="#F4F6FA" stroke="#BFBFBF"/>' -f ($pr.x + 8), ($pr.y + 64), ($pr.w - 16), ($pr.h - 72))

# cajas (debajo de las aristas: el parcial pide que las flechas queden encima)
foreach ($c in $Cajas) {
    W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#FFFFFF" stroke="#000" stroke-width="1.2"/>' -f $c.x, $c.y, $c.w, $c.h)
    if ($c.etiqueta) {
        if ($c.eta -eq 2) { W ('<text x="{0}" y="{1}" font-size="10.5" text-anchor="middle">{2}</text>' -f ($c.etx + $c.etw / 2), ($c.ety + 13), (Esc $c.etiqueta)) }
        elseif ($c.eta -eq 3) { W ('<text x="{0}" y="{1}" font-size="10.5" text-anchor="end">{2}</text>' -f ($c.etx + $c.etw), ($c.ety + 13), (Esc $c.etiqueta)) }
        else { W ('<text x="{0}" y="{1}" font-size="10.5">{2}</text>' -f $c.etx, ($c.ety + 13), (Esc $c.etiqueta)) }
    }
    if ($c.chip -gt 0) {
        $cw = [double]$c.chip; $chh = [Math]::Min(26.0, ([double]$c.h - 10))
        $cx = [double]$c.x + (([double]$c.w - $cw) / 2); $cy = [double]$c.y + (([double]$c.h - $chh) / 2)
        W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#{4}" stroke="#{5}"/>' -f $cx, $cy, $cw, $chh, $PAL.VAL_FILL, $PAL.VAL_LINE)
        $demo = switch ($c.n) { 'RELOJ' { 'T 0' } 'DEC' { 'ADD AX,imm' } 'IR' { '30 05' } 'AX' { '0Fh (15)' } 'BX' { '03h (3)' } default { '00' } }
        W ('<text x="{0}" y="{1}" font-size="10" font-weight="bold" text-anchor="middle" fill="#FFF">{2}</text>' -f ($cx + $cw / 2), ($cy + $chh / 2 + 3.5), (Esc $demo))
    }
}
$sec = $Cajas | Where-Object { $_.n -eq 'SEC' }
W ('<text x="{0}" y="{1}" font-size="15" font-weight="bold" text-anchor="middle" fill="#2F5597">EXECUTE</text>' -f ($sec.x + $sec.w / 2), ($sec.y + $sec.h / 2 + 5))
$u = $CajaUno
W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#FFF" stroke="#000"/><text x="{4}" y="{5}" font-size="11" font-weight="bold" text-anchor="middle">1</text>' -f $u.x, $u.y, $u.w, $u.h, ($u.x + $u.w / 2), ($u.y + 16))

# flags
$f = $Flags
W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#FFF" stroke="#000" stroke-width="1.2"/>' -f $f.x, $f.y, $f.w, $f.h)
W ('<text x="{0}" y="{1}" font-size="10.5">{2}</text>' -f $f.etx, ($f.ety + 13), (Esc $f.etiqueta))
for ($i = 0; $i -lt 4; $i++) {
    $cx = $f.cx0 + $i * ($f.cw + $f.gap)
    $on = ($i -eq 1)
    W ('<text x="{0}" y="{1}" font-size="8.5" text-anchor="middle" fill="#404040">{2}</text>' -f ($cx + $f.cw / 2), ($f.cy - 4), $f.celdas[$i])
    W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#{4}" stroke="#000"/>' -f $cx, $f.cy, $f.cw, $f.ch, $(if ($on) { $PAL.FLAG_ON } else { 'FFFFFF' }))
    W ('<text x="{0}" y="{1}" font-size="11" font-weight="bold" text-anchor="middle" fill="#{2}">{3}</text>' -f ($cx + $f.cw / 2), ($f.cy + 17), $(if ($on) { 'FFFFFF' } else { '000000' }), $(if ($on) { 1 } else { 0 }))
}

# ALU
$a = $Alu
W ('<polygon points="{0}" fill="#{1}" stroke="#000" stroke-width="1.2"/>' -f (PtsStr (PuntosAlu $a)), $PAL.UAL_FILL)
W ('<text x="{0}" y="{1}" font-size="10.5">{2}</text>' -f $a.etx, ($a.ety + 13), (Esc $a.etiqueta))
$acx = [double]$a.x + [double]$a.w / 2 - [double]$a.chipW / 2
W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#{4}" stroke="#{5}"/><text x="{6}" y="{7}" font-size="12" font-weight="bold" text-anchor="middle" fill="#FFF">+</text>' -f $acx, ($a.y + 26), $a.chipW, $a.chipH, $PAL.VAL_FILL, $PAL.VAL_LINE, ($acx + $a.chipW / 2), ($a.y + 45))

# selectores de operando y senal Operation
foreach ($m in $Muxes) {
    $pts = @(, @(($m.cx - $m.mediaAbajo), $m.y1)) + @(, @(($m.cx + $m.mediaAbajo), $m.y1)) + @(, @(($m.cx + $m.mediaArriba), $m.y0)) + @(, @(($m.cx - $m.mediaArriba), $m.y0))
    W ('<polygon points="{0}" fill="#FFFFFF" stroke="#000" stroke-width="1.2"/>' -f (PtsStr $pts))
    W ('<text x="{0}" y="{1}" font-size="8" font-weight="bold" font-family="Consolas, monospace" text-anchor="middle" fill="#404040">{2}</text>' -f $m.cx, (($m.y0 + $m.y1) / 2 + 3), $m.t)
}
$co = $ChipOperacion
W ('<text x="{0}" y="{1}" font-size="8.5">{2}</text>' -f $co.etx, ($co.ety + 11), $co.etiqueta)
W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#D9D9D9" stroke="#A6A6A6"/>' -f $co.x, $co.y, $co.w, $co.h)

# ventana de memoria
$mt = $MEM_TABLA
$x = $mt.x
foreach ($col in $mt.cols) {
    W ('<text x="{0}" y="{1}" font-size="8.5" text-anchor="middle" fill="#595959">{2}</text>' -f ($x + $col.w / 2), ($mt.y - 3), $col.titulo)
    for ($i = 1; $i -le $mt.filas; $i++) {
        $fy = FilaY $i
        $fill = if ($i -eq $mt.filaMar) { 'FFF2CC' } else { 'FFFFFF' }
        W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" fill="#{4}" stroke="#000"/>' -f $x, $fy, $col.w, $mt.hFila, $fill)
        $t = switch ($col.n) { 'D' { '{0:X2}h' -f (0x80 + $i - 4) } 'H' { '05' } 'B' { '00000101' } }
        W ('<text x="{0}" y="{1}" font-size="9.5" text-anchor="middle">{2}</text>' -f ($x + $col.w / 2), ($fy + $mt.hFila / 2 + 3.5), $t)
    }
    $x += $col.w
}

# panel izquierdo
foreach ($fz in $Fases) {
    $on = ($fz.t -eq 'EXECUTE')
    W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" rx="4" fill="#{4}" stroke="#7F7F7F"/>' -f $fz.x, $FaseGeo.y, $FaseGeo.w, $FaseGeo.h, $(if ($on) { $fz.color } else { $PAL.FASE_OFF }))
    W ('<text x="{0}" y="{1}" font-size="10" font-weight="bold" text-anchor="middle" fill="#{2}">{3}</text>' -f ($fz.x + $FaseGeo.w / 2), ($FaseGeo.y + 18), $(if ($on) { 'FFFFFF' } else { '7F7F7F' }), $fz.t)
}
$pd = $PanelDecod
W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" rx="4" fill="#FFF2CC" stroke="#BF8F00"/>' -f $pd.x, $pd.y, $pd.w, $pd.h)
W ('<text x="{0}" y="{1}" font-size="9" font-weight="bold" fill="#7F6000">Decodificador</text><text x="{0}" y="{2}" font-size="9.5" fill="#7F6000">Opcode 30h → ADD AX, imm8 · 2 bytes · inmediato</text>' -f ($pd.x + 8), ($pd.y + 15), ($pd.y + 33))
$lt = $ListaTitulo
W ('<text x="{0}" y="{1}" font-size="11.5" font-weight="bold" fill="#1F3864">Microprograma: ADD AX, 05h</text>' -f $lt.x, ($lt.y + 14))
$demo = @('F1  MAR ← PC', 'F2  MDR ← M[MAR]', 'F3  IR ← MDR', 'F4  ALU INC: Op1 = PC, Op2 = 1', 'F5  PC ← ALU', 'D1  Decodificar IR', 'D2  MAR ← PC', 'D3  MDR ← M[MAR]', 'D4  IR.op ← MDR', 'D5  ALU INC: Op1 = PC, Op2 = 1', 'D6  PC ← ALU', 'E1  TMP1 ← AX', 'E2  TMP2 ← IR.op', 'E3  ALU ADD: Op1 = TMP1, Op2 = TMP2', 'S1  AX ← ALU')
$lm = $ListaMicro
for ($i = 0; $i -lt $lm.n; $i++) {
    $py = $lm.y + $i * $lm.sep; $on = ($i -eq 13)
    W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" rx="3" fill="#{4}" stroke="#E0E0E0"/>' -f $lm.x, $py, $lm.w, $lm.h, $(if ($on) { $PAL.PASO_ON } else { 'FFFFFF' }))
    W ('<text x="{0}" y="{1}" font-size="9" fill="#{2}">{3}</text>' -f ($lm.x + 8), ($py + 10.5), $(if ($on) { 'FFFFFF' } else { '000000' }), (Esc $demo[$i]))
}
$pn = $PanelNarracion
W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" rx="5" fill="#{4}" stroke="#BFBFBF"/>' -f $pn.x, $pn.y, $pn.w, $pn.h, $PAL.PANEL_FILL)
W ('<text x="{0}" y="{1}" font-size="10" font-weight="bold" fill="#1F3864">Qué está pasando</text><text x="{0}" y="{2}" font-size="12" fill="#333">EXECUTE · La ALU suma REN1 + REN2 = 0Fh + 05h = 14h y actualiza los flags (ZF=0, CF=0, SF=0, OF=0).</text>' -f ($pn.x + 12), ($pn.y + 18), ($pn.y + 40))

foreach ($e in $Etiquetas) {
    W ('<text x="{0}" y="{1}" font-size="{2}" font-weight="{3}" fill="#{4}">{5}</text>' -f $e.x, ($e.y + 11), $e.size, $(if ($e.bold) { 'bold' } else { 'normal' }), $e.color, (Esc $e.t))
}
# micro-palabra (T14): flecha del Sequencer y panel con una caja por bit
W ('<polyline points="{0}" fill="none" stroke="#404040" stroke-width="1.2" marker-end="url(#mneg)"/>' -f (PtsStr $ControlFlecha.pts))
$pcw = $PanelControl
W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" rx="5" fill="#FFFFFF" stroke="#{4}"/>' -f $pcw.x, $pcw.y, $pcw.w, $pcw.h, $PAL.BUS_CTRL)
$cwBits = $ControlBits
for ($k = 0; $k -lt $ControlNombres.Count; $k++) {
    $bx = $cwBits.x + ($k % $cwBits.porFila) * ($cwBits.w + $cwBits.sepX); $by = $cwBits.y + [Math]::Floor($k / $cwBits.porFila) * ($cwBits.h + $cwBits.sepY)
    W ('<rect x="{0}" y="{1}" width="{2}" height="{3}" rx="2" fill="#F2F2F2" stroke="#BFBFBF"/>' -f $bx, $by, $cwBits.w, $cwBits.h)
    W ('<text x="{0}" y="{1}" font-size="6" text-anchor="middle" fill="#808080">{2}</text>' -f ($bx + $cwBits.w / 2), ($by + 10), $ControlNombres[$k])
    W ('<text x="{0}" y="{1}" font-size="8" font-weight="bold" text-anchor="middle" fill="#808080">0</text>' -f ($bx + $cwBits.w / 2), ($by + 20))
}
foreach ($e in $ControlTextos) {
    W ('<text x="{0}" y="{1}" font-size="{2}" font-weight="{3}" fill="#{4}">{5}</text>' -f $e.x, ($e.y + 10), $e.size, $(if ($e.bold) { 'bold' } else { 'normal' }), $e.color, (Esc $e.t))
}

# aristas en reposo (ENCIMA de las cajas y paneles)
$puntas = PuntasReposo
foreach ($e in $Aristas) {
    $col = switch ($e.tipo) { 'ctrl' { $PAL.CTRL_OFF } 'dir' { $PAL.BUS_DIR } default { $PAL.BUS_DAT } }
    $mk = if ($e.tipo -eq 'ctrl') { 'mctl' } else { 'moff' }
    $dash = if ($e.n -eq 'E_FLG_SEC' -or $e.n -eq 'E_OP_ALU') { ' stroke-dasharray="5,3"' } else { '' }
    $ms = if ($puntas[$e.n].ini) { " marker-start=`"url(#$mk)`"" } else { '' }
    $me = if ($puntas[$e.n].fin) { " marker-end=`"url(#$mk)`"" } else { '' }
    W ('<polyline points="{0}" fill="none" stroke="#{1}" stroke-width="3" stroke-linejoin="round"{2}{3}{4}/>' -f (PtsStr (PuntosArista $e 1)), $col, $dash, $ms, $me)
}

# ruta iluminada de ejemplo: encima de todo, mismo grosor, punta solo al final
if ($Ruta) {
    $rutas = TodasLasRutas
    $seq = $rutas[$Ruta]
    for ($k = 0; $k -lt $seq.Count - 1; $k++) {
        if (EsPasoInterno $seq[$k] $seq[$k + 1]) { continue }     # por dentro del selector
        $ae = AristaEntre $seq[$k] $seq[$k + 1]
        $me = if ($k -eq $seq.Count - 2) { ' marker-end="url(#mon)"' } else { '' }
        W ('<polyline points="{0}" fill="none" stroke="#{1}" stroke-width="3" stroke-linejoin="round"{2}/>' -f (PtsStr (PuntosArista $ae.e $ae.dir)), $PAL.BUS_ON, $me)
    }
    # dato viajero de ejemplo, a mitad de la ruta
    $pm = $Nodos[$seq[[int]($seq.Count / 2)]]
    W ('<rect x="{0}" y="{1}" width="54" height="22" rx="5" fill="#FFC000" stroke="#7F6000"/><text x="{2}" y="{3}" font-size="10" font-weight="bold" text-anchor="middle">0Fh</text>' -f ($pm[0] - 27), ($pm[1] - 11), $pm[0], ($pm[1] + 4))
}

W '</svg>'
$svg = $sb.ToString()
[IO.File]::WriteAllText($Salida, $svg, [Text.UTF8Encoding]::new($false))
$html = "<!DOCTYPE html><html lang=`"es`"><head><meta charset=`"utf-8`"><title>Vista previa</title><style>html,body{margin:0;background:#fff}svg{display:block;width:100vw;height:auto}</style></head><body>$svg</body></html>"
[IO.File]::WriteAllText((Join-Path (Split-Path $Salida) 'preview.html'), $html, [Text.UTF8Encoding]::new($false))
Write-Host "preview listo ($((TodasLasRutas).Count) rutas, $($Aristas.Count) aristas)"
