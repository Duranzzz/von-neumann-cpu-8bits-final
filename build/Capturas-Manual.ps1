# =====================================================================
#  Capturas-Manual.ps1 - regenera con un solo comando las capturas del
#  libro que ilustran los README y los manuales (EF-31), en docs\img:
#
#     powershell -ExecutionPolicy Bypass -File build\Capturas-Manual.ps1
#
#  Abre una copia del libro en un Excel propio, visible y minimizado como la
#  batería, sin «Animar datos» (las capturas son de estados quietos).
#  Prepara cada estado con las mismas macros que los botones (LOAD, STEP,
#  RUN, el catálogo, los formatos, la consola...). Exporta cada vista o
#  zona del mapa a PDF y la rasteriza con Pdf-A-Png.ps1, como Captura.ps1.
#  Recorta el margen blanco y comprueba el peso: si un PNG pasa de 250 KB,
#  lo rasteriza más estrecho. Las zonas salen de Layout.ps1: la casilla
#  (col, fila) del mapa es la celda (3 + fila, 6 + col) de la hoja
#  Simulador, y cada celda mide GRID_X × GRID_Y unidades de lámina.
#
#  Las capturas de la instalación (desbloquear el archivo y Habilitar
#  contenido, instalacion-*.png) no salen de aquí: se hacen a mano en
#  Windows, con una copia recién descargada.
#
#    -Libro   el libro (por defecto, SimuladorCPU8bits.xlsm de la raíz)
#    -Salida  la carpeta de las imágenes (por defecto, docs\img)
#    -Solo    solo estas capturas, por nombre: "vista-cpu,consola"
#  La copia del libro se borra al terminar: el libro de la raíz no cambia.
# =====================================================================
param(
    [string]$Libro = '',
    [string]$Salida = '',
    [string]$Solo = ''
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
. "$PSScriptRoot\Layout.ps1"
if (-not $Libro) { $Libro = $LibroPorDefecto }
if (-not $Salida) { $Salida = Join-Path $RaizProyecto 'docs\img' }
$PesoMaximo = 250KB
$COL0 = 6; $FIL0 = 3                          # F3 = esquina del mapa (Generar-Simulador.ps1)
$pedidas = @($Solo -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })

# recorte del margen blanco y unión de dos imágenes, con System.Drawing
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
public static class ImagenManual {
    // el rectángulo con todo lo que no es casi blanco, más un margen
    static Rectangle Contenido(Bitmap b, int margen) {
        Rectangle r = new Rectangle(0, 0, b.Width, b.Height);
        BitmapData d = b.LockBits(r, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        byte[] p = new byte[d.Stride * b.Height];
        Marshal.Copy(d.Scan0, p, 0, p.Length);
        b.UnlockBits(d);
        int x0 = b.Width, y0 = b.Height, x1 = -1, y1 = -1;
        for (int y = 0; y < b.Height; y++) {
            int fila = y * d.Stride;
            for (int x = 0; x < b.Width; x++) {
                int i = fila + x * 4;
                if (p[i] < 245 || p[i + 1] < 245 || p[i + 2] < 245) {
                    if (x < x0) x0 = x; if (x > x1) x1 = x;
                    if (y < y0) y0 = y; if (y > y1) y1 = y;
                }
            }
        }
        if (x1 < 0) return r;
        x0 = Math.Max(0, x0 - margen); y0 = Math.Max(0, y0 - margen);
        x1 = Math.Min(b.Width - 1, x1 + margen); y1 = Math.Min(b.Height - 1, y1 + margen);
        return new Rectangle(x0, y0, x1 - x0 + 1, y1 - y0 + 1);
    }
    public static string Recortar(string origen, string destino, int margen) {
        using (Bitmap b = new Bitmap(origen)) {
            Rectangle c = Contenido(b, margen);
            using (Bitmap r = b.Clone(c, PixelFormat.Format24bppRgb)) { r.Save(destino, ImageFormat.Png); }
            return c.Width + "x" + c.Height;
        }
    }
    // a la izquierda y a la derecha, alineadas arriba, con un hueco blanco
    public static string Unir(string izquierda, string derecha, string destino, int hueco) {
        using (Bitmap a = new Bitmap(izquierda))
        using (Bitmap b = new Bitmap(derecha)) {
            int w = a.Width + hueco + b.Width, h = Math.Max(a.Height, b.Height);
            using (Bitmap r = new Bitmap(w, h, PixelFormat.Format24bppRgb))
            using (Graphics g = Graphics.FromImage(r)) {
                g.Clear(Color.White);
                g.DrawImageUnscaled(a, 0, 0);
                g.DrawImageUnscaled(b, a.Width + hueco, 0);
                r.Save(destino, ImageFormat.Png);
            }
            return w + "x" + h;
        }
    }
}
'@

# --- rangos de la hoja ------------------------------------------------------
function RangoMapa([int]$c0, [int]$f0, [int]$c1, [int]$f1) { return , $ws.Range($ws.Cells($FIL0 + $f0, $COL0 + $c0), $ws.Cells($FIL0 + $f1, $COL0 + $c1)) }
# una zona de Layout.ps1, con la fila de su título (encima de la zona)
function RangoZona([string]$n) {
    $z = @($Zonas + $Paneles | Where-Object { $_.n -eq $n })[0]
    if (-not $z) { throw "No existe la zona $n en Layout.ps1" }
    $f0 = [Math]::Max(0, [Math]::Floor($z.y / $GRID_Y) - 1)
    return , (RangoMapa ([Math]::Floor($z.x / $GRID_X)) $f0 ([Math]::Ceiling(($z.x + $z.w) / $GRID_X) - 1) ([Math]::Ceiling(($z.y + $z.h) / $GRID_Y) - 1))
}
function RangoPanel([string]$n) {
    $p = @($PanelesCeldas | Where-Object { $_.n -eq $n })[0]
    if (-not $p) { throw "No existe el panel de celdas $n en Layout.ps1" }
    return , (RangoMapa $p.col $p.fila ($p.col + $p.cols - 1) ($p.fila + $p.filas - 1))
}
# el editor y el panel del catálogo, que está a su derecha (CRUD)
function RangoCrud {
    $ed = $ws.Range('EDITOR_TODO')
    $cat = RangoPanel 'CELDAS_CATALOGO'
    $f0 = $ws.Shapes.Item('LBL_TITULO').TopLeftCell.Row              # el título, Power y los mandos
    $f1 = [Math]::Max($cat.Row + $cat.Rows.Count, $ed.Row + 16)
    return , $ws.Range($ws.Cells($f0, 2), $ws.Cells($f1, $cat.Column + $cat.Columns.Count - 1))
}

# --- exportación ----------------------------------------------------------
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('capturas_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $tmp | Out-Null
New-Item -ItemType Directory -Force $Salida | Out-Null
$hechas = New-Object System.Collections.Generic.List[string]

function Quiere([string]$nombre) { return ($pedidas.Count -eq 0) -or ($pedidas -contains $nombre) }

# el rango a un PNG de $ancho píxeles de página, recortado
function Rasterizar($rango, [string]$base, [int]$ancho) {
    $hoja = $rango.Worksheet
    $ps = $hoja.PageSetup
    $ps.PrintArea = $rango.Address()
    $ps.Orientation = 2; $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = 1
    $ps.LeftMargin = 10; $ps.RightMargin = 10; $ps.TopMargin = 10; $ps.BottomMargin = 10
    $ps.HeaderMargin = 0; $ps.FooterMargin = 0
    $pdf = Join-Path $tmp "$base.pdf"
    if (Test-Path $pdf) { Remove-Item $pdf -Force }
    $hoja.ExportAsFixedFormat(0, $pdf)
    $dir = Join-Path $tmp "png_$base"
    if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
    & "$PSScriptRoot\Pdf-A-Png.ps1" -Pdf $pdf -OutDir $dir -Ancho $ancho 6>$null | Out-Null
    $png = Join-Path $tmp "$base.png"
    [void][ImagenManual]::Recortar((Join-Path $dir 'p01.png'), $png, 8)
    Remove-Item $dir -Recurse -Force; Remove-Item $pdf -Force
    return $png
}

# una captura: rasteriza (o une dos rangos) y estrecha hasta que quepa en 250 KB
function Captar([string]$nombre, $rango, [int]$ancho = 2000, $rangoDerecho = $null) {
    if (-not (Quiere $nombre)) { return }
    $destino = Join-Path $Salida "$nombre.png"
    for ($w = $ancho; $w -ge 600; $w = [int]($w * 0.88)) {
        $a = Rasterizar $rango "$nombre-a" $w
        if ($rangoDerecho) {
            $b = Rasterizar $rangoDerecho "$nombre-b" $w
            $medida = [ImagenManual]::Unir($a, $b, $destino, 24)
        } else {
            Copy-Item $a $destino -Force
            Add-Type -AssemblyName System.Drawing
            $im = [Drawing.Image]::FromFile($destino); $medida = '{0}x{1}' -f $im.Width, $im.Height; $im.Dispose()
        }
        if ((Get-Item $destino).Length -le $PesoMaximo) { break }
    }
    $kb = (Get-Item $destino).Length / 1KB
    if ($kb * 1KB -gt $PesoMaximo) { throw "$nombre.png pesa $([int]$kb) KB incluso a 600 px" }
    $hechas.Add($nombre)
    Write-Host ("  {0,-20} {1,10}  {2,4:N0} KB  (página de {3} px)" -f "$nombre.png", $medida, $kb, $w)
}

# --- los estados y sus capturas ---------------------------------------------
if (@(Get-Process EXCEL -ErrorAction SilentlyContinue).Count) { Write-Host 'Aviso: ya hay un Excel abierto; se usa uno propio aparte.' }
$copia = Join-Path $tmp 'libro.xlsm'
Copy-Item $Libro $copia -Force
$ctx = Nuevo-ExcelPropio -Visible
$xl = $ctx.App
$xl.WindowState = -4140    # minimizado
$reloj = [Diagnostics.Stopwatch]::StartNew()
try {
    Write-Host ("Libro {0} ({1:N0} bytes), Excel {2}" -f (Split-Path -Leaf $Libro), (Get-Item $Libro).Length, $xl.Version)
    $wb = $xl.Workbooks.Open($copia)
    $ws = $wb.Worksheets.Item('Simulador'); $cpu = $wb.Worksheets.Item('_CPU'); $swp = $wb.Worksheets.Item('_Swap')
    Set-Valor $cpu.Range('B24') $false            # sin «Animar datos»
    Set-Valor $cpu.Range('B23') 10                # velocidad máxima

    # 1. el ejemplo 1 a mitad de camino: el mapa, la CPU, la vista Demo, los
    #    mandos con el editor y el catálogo
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Test_Correr', 23)
    Captar 'vista-todo' $ws.Range('IMPRESION') 2400
    Captar 'vista-cpu' $ws.Range('VISTA_CPU') 2200
    Captar 'vista-demo' $ws.Range('VISTA_DEMO_UC') 1400 $ws.Range('VISTA_DEMO_LOG')
    Captar 'crud-catalogo' (RangoCrud) 1800

    # 2. la matriz en sus cuatro formatos, con código y datos (el producto
    #    ya guardado) y la vista Disco
    [void]$xl.Run('Test_Correr', 120)
    foreach ($f in @(@('Hex', 'memoria-hex'), @('Bin', 'memoria-bin'), @('Dec', 'memoria-dec'), @('Mnem', 'memoria-mnem'))) {
        if (Quiere $f[1]) { [void]$xl.Run('Btn_Formato' + $f[0]); Captar $f[1] $ws.Range('VISTA_MEMORIA') 1800 }
    }
    [void]$xl.Run('Btn_FormatoHex')
    Captar 'vista-disco' $ws.Range('VISTA_DISCO') 1800

    # 3. Reloj (Clock) con el programa 4: tras el octavo fallo, la manecilla
    #    dio una vuelta borrando R y sacó la página 0
    if (Quiere 'clock-politica') {
        [void]$xl.Run('CatalogoCargar', 'Programa 4 · Presión del swap (16 páginas)')
        [void]$xl.Run('MmuFijarPolitica', 'Clock')
        for ($k = 0; $k -lt 400 -and [int]$swp.Range('I4').Value2 -lt 8; $k++) { [void]$xl.Run('Test_Correr', 1) }
        Captar 'clock-politica' (RangoZona 'ZONA_MMU') 1600
        [void]$xl.Run('MmuFijarPolitica', 'FIFO')
    }

    # 4. las cachés con el programa 6, hasta HLT
    if (Quiere 'caches') {
        [void]$xl.Run('CatalogoCargar', 'Programa 6 · Recorridos de la caché (L1/L2/RAM)')
        [void]$xl.Run('Test_Correr', 20000)
        Captar 'caches' (RangoZona 'ZONA_CACHE') 1400
    }

    # 5. E/S: el programa 2 con «HOLA CPU» en la cola y unas órdenes de la consola
    [void]$xl.Run('CatalogoCargar', 'Programa 2 · Eco del teclado en el LCD')
    [void]$xl.Run('TecladoEscribir', 'HOLA CPU')
    [void]$xl.Run('Test_Correr', 20000)
    foreach ($orden in 'ESTADO', 'REG', 'MEM 80h 4', 'PAGINAS') { [void]$xl.Run('ConsolaEjecutar', $orden) }
    Captar 'consola' (RangoPanel 'CELDAS_CONSOLA') 1400
    Captar 'vista-es' $ws.Range('VISTA_ES') 2000

    # 6. FAULT: un programa sin HLT llega a su DB; la lámpara, el log y la celda
    [void]$xl.Run('Test_Programa', 'MOV AX, 1|DB 7', 0)
    [void]$xl.Run('Test_Correr', 100)
    Captar 'fault-lampara' $ws.Range('VISTA_CPU') 2200
    Captar 'fault-celda' (RangoPanel 'CELDAS_MATRIZ') 1400
    [void]$xl.Run('Btn_Reset')

    # 7. el ciclo CRUD del catálogo: New, el editor con un programa propio y
    #    su nombre, Save y Delete con la pregunta Confirm / Cancel
    # (un ejemplo recién cargado deja el editor sin cambios: New no pregunta)
    $ed = $ws.Range('EDITOR_COD')
    [void]$xl.Run('CatalogoCargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Btn_CatNuevo')
    Captar 'crud-nuevo' (RangoCrud) 1800
    $lineas = @('; Mi programa: AX = 5 + 3', '        MOV AX, 5', '        ADD AX, 3', '        STORE [80h], AX', '        HLT')
    for ($k = 0; $k -lt $lineas.Count; $k++) { Set-Valor $ed.Cells($k + 1, 1) ("'" + $lineas[$k]) }
    Set-Valor $ws.Range('CATALOGO_NOMBRE') 'Mi programa'
    [void]$xl.Run('Btn_CatGuardar')
    Captar 'crud-guardar' (RangoCrud) 1800
    Set-Valor $ws.Range('EJEMPLO_SEL') 'Mi programa'
    [void]$xl.Run('Btn_CatBorrar')
    Captar 'crud-borrar' (RangoCrud) 1800
    [void]$xl.Run('Btn_CatCancelar')

    $wb.Close($false)
} finally {
    Cerrar-ExcelPropio $ctx
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
Write-Host ("{0} capturas en {1} ({2:N0} s)" -f $hechas.Count, $Salida, $reloj.Elapsed.TotalSeconds)
if ($pedidas.Count -gt 0) {
    $faltan = @($pedidas | Where-Object { $hechas -notcontains $_ })
    if ($faltan) { throw "No existen estas capturas: $($faltan -join ', ')" }
}
