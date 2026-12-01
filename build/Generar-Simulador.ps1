# =====================================================================
#  Generar-Simulador.ps1
#  Construye SimuladorCPU8bits.xlsm desde cero:
#    - hoja Simulador: controles, editor ASM, diagrama, matriz 16x16,
#      inspector y log;
#    - hojas Log y Teoria;
#    - hojas ocultas de estado y datos;
#    - módulos VBA de ..\vba\ y código de la hoja.
#
#  Requiere Excel y "Confiar en el acceso al modelo de objetos de VBA".
#  Este archivo se guarda en UTF-8 CON BOM (PowerShell 5.1 lo necesita
#  para leer bien los acentos).
# =====================================================================
param(
    [string]$Salida = ''
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
. "$PSScriptRoot\Layout.ps1"
if (-not $Salida) { $Salida = $LibroPorDefecto }

$S = 0.80        # escala del diagrama (lámina -> hoja)
$FS = 0.92       # escala de las fuentes del diagrama

# ---------------------------------------------------------------------
#  Helpers de dibujo
# ---------------------------------------------------------------------
function Hex2Rgb([string]$hex) {
    return [int]([Convert]::ToInt32($hex.Substring(0, 2), 16) + [Convert]::ToInt32($hex.Substring(2, 2), 16) * 256 + [Convert]::ToInt32($hex.Substring(4, 2), 16) * 65536)
}
function PX([double]$x) { return $script:DX + $S * $x }
function PY([double]$y) { return $script:DY + $S * $y }
function PL([double]$l) { return $S * $l }

function Set-Texto($sh, [string]$t, [double]$size, [bool]$bold, [string]$color, [int]$align = 2, [bool]$wrap = $false, [int]$anchor = 3, [string]$fuente = 'Segoe UI') {
    $tf = $sh.TextFrame2
    $tf.AutoSize = 0
    $tf.WordWrap = $(if ($wrap) { -1 } else { 0 })
    $tf.VerticalAnchor = $anchor
    $tf.MarginLeft = 2; $tf.MarginRight = 2; $tf.MarginTop = 0; $tf.MarginBottom = 0
    $tr = $tf.TextRange
    $tr.Text = $t
    $tr.Font.Name = $fuente
    $tr.Font.Size = $size
    $tr.Font.Bold = $(if ($bold) { -1 } else { 0 })
    $tr.Font.Fill.ForeColor.RGB = (Hex2Rgb $color)
    $tr.ParagraphFormat.Alignment = $align
}

function Nueva-Caja($ws, [string]$n, [double]$x, [double]$y, [double]$w, [double]$h, [string]$fill, [string]$line, [double]$grosor = 1, [int]$tipo = 1) {
    $sh = $ws.Shapes.AddShape($tipo, $x, $y, $w, $h)
    $sh.Name = $n
    if ($fill) { $sh.Fill.ForeColor.RGB = (Hex2Rgb $fill) } else { $sh.Fill.Visible = 0 }
    if ($line) { $sh.Line.ForeColor.RGB = (Hex2Rgb $line); $sh.Line.Weight = $grosor } else { $sh.Line.Visible = 0 }
    $sh.Shadow.Visible = 0
    return $sh
}

function Nueva-Etiqueta($ws, [string]$n, [double]$x, [double]$y, [double]$w, [double]$h, [string]$t, [double]$size, [bool]$bold, [string]$color, [int]$align = 1, [bool]$wrap = $false, [int]$anchor = 3) {
    $sh = $ws.Shapes.AddTextbox(1, $x, $y, $w, $h)
    $sh.Name = $n
    $sh.Fill.Visible = 0; $sh.Line.Visible = 0
    Set-Texto $sh $t $size $bold $color $align $wrap $anchor
    return $sh
}

function Nuevo-Boton($ws, [string]$n, [double]$x, [double]$y, [double]$w, [double]$h, [string]$t, [string]$macro, [string]$color) {
    $sh = Nueva-Caja $ws $n $x $y $w $h $color '404040' 0.75 5
    Set-Texto $sh $t 10.5 $true 'FFFFFF' 2
    $sh.OnAction = $macro
    return $sh
}

# Polilínea abierta (en coordenadas de lámina) convertida a la hoja
function Nueva-Polilinea($ws, [string]$n, $pts) {
    $ff = $ws.Shapes.BuildFreeform(0, (PX $pts[0][0]), (PY $pts[0][1]))
    for ($i = 1; $i -lt $pts.Count; $i++) { $ff.AddNodes(0, 0, (PX $pts[$i][0]), (PY $pts[$i][1])) }
    $sh = $ff.ConvertToShape()
    $sh.Name = $n
    $sh.Fill.Visible = 0
    $sh.Shadow.Visible = 0
    return $sh
}

# Ancho de columna en puntos (ColumnWidth va en caracteres: se ajusta iterando)
#  OJO: [Math]::Min(255, 0.7) elige la sobrecarga Min(int,int) porque 255
#  es entero y REDONDEA 0.7 a 1. Todos los literales van como [double].
function Set-AnchoPts($ws, [string]$col, [double]$pts) {
    $c = $ws.Columns($col)
    $c.ColumnWidth = [double]([Math]::Max([double]0.5, $pts / 5.3))
    for ($k = 0; $k -lt 3; $k++) {
        $w = [double]$c.Width
        if ($w -gt 0) {
            $nuevo = [double]$c.ColumnWidth * $pts / $w
            $c.ColumnWidth = [double]([Math]::Min([double]255, [Math]::Max([double]0.3, $nuevo)))
        }
    }
}

# Quita el aviso "numero almacenado como texto" (triangulito verde).
# OJO: Range.Errors solo es valido sobre una celda, hay que recorrerlas.
function Ocultar-AvisoTexto($ws, [string]$rango) {
    foreach ($c in $ws.Range($rango).Cells) {
        try { $c.Errors.Item(3).Ignore = $true } catch { }
    }
}

# ---------------------------------------------------------------------
#  Programas de ejemplo
# ---------------------------------------------------------------------
$Ejemplos = [ordered]@{
    '1. Multiplicación por sumas sucesivas' = @(
        '; PROD = NUM1 x NUM2 (sumas sucesivas)'
        '; bucle + salto condicional'
        '        MOV AX, 0      ; producto = 0'
        '        STORE [PROD], AX'
        'bucle:  LOAD BX, [NUM2] ; faltan'
        '        CMP BX, 0      ; ZF=1 si es 0'
        '        JZ fin'
        '        DEC BX'
        '        STORE [NUM2], BX'
        '        LOAD AX, [PROD]'
        '        LOAD BX, [NUM1]'
        '        ADD AX, BX     ; += NUM1'
        '        STORE [PROD], AX'
        '        JMP bucle'
        'fin:    HLT'
        ''
        '        ORG 80h        ; datos'
        'NUM1:   DB 5'
        'NUM2:   DB 3'
        'PROD:   DB 0'
    )
    '2. c = a + b (diapositiva C++ y ASM)' = @(
        '; int a=5; int b=3; int c=a+b;'
        '        LOAD AX, [A]   ; mov eax,[a]'
        '        LOAD BX, [B]   ; mov ebx,[b]'
        '        ADD AX, BX     ; add eax,ebx'
        '        STORE [C], AX  ; mov [c],eax'
        '        HLT'
        ''
        '        ORG 80h'
        'A:      DB 5'
        'B:      DB 3'
        'C:      DB 0'
    )
    '3. Mayor de dos números (CMP + JC)' = @(
        '; MAYOR = max(NUM1, NUM2)'
        '        LOAD AX, [NUM1]'
        '        LOAD BX, [NUM2]'
        '        CMP AX, BX     ; CF=1 si AX<BX'
        '        JC segundo'
        '        STORE [MAYOR], AX'
        '        JMP fin'
        'segundo: STORE [MAYOR], BX'
        'fin:    HLT'
        ''
        '        ORG 80h'
        'NUM1:   DB 23'
        'NUM2:   DB 42'
        'MAYOR:  DB 0'
    )
    # T57: los ejemplos 4 (cuenta regresiva, DEC + JNZ) y 5 (Fibonacci, ADD
    # + JC) salieron del catálogo: los programas 1 y 2 hacen lo mismo. Su
    # código sigue en v2.1.0 y en el historial.
    # EF-22: el nuevo ejemplo 4 recorre un arreglo con [BX]. Calculado a
    # mano: 3 + 7 + 12 + 20 + 9 = 51 (33h); al salir del bucle BX = 85h, que
    # es SUMA, así que STORE [BX], AX deja M[085h] = 51
    '4. Suma de un arreglo con [BX]' = @(
        '; SUMA = suma de los 5 bytes de ARR, con [BX]'
        '; BX = puntero, CX = elementos que faltan, AX = suma'
        '        MOV AX, 0      ; suma = 0'
        '        MOV BX, ARR    ; BX apunta al primero (80h)'
        '        MOV CX, 5      ; 5 elementos'
        'bucle:  LOAD DX, [BX]  ; DX = M[BX] (indirecto)'
        '        ADD AX, DX     ; suma += elemento'
        '        INC BX         ; siguiente elemento'
        '        DEC CX'
        '        JNZ bucle'
        '        STORE [BX], AX ; BX = 85h = SUMA'
        '        HLT'
        ''
        '        ORG 80h'
        'ARR:    DB 3, 7, 12, 20, 9'
        'SUMA:   DB 0'
    )
    # programas 1 y 2 del catálogo (enunciado 3.2, T29); los resultados
    # esperados van en sus comentarios. EF-21: el programa 1 es el
    # «aritmético con bucles decrecientes usando CX y saltos JNZ» del Final
    # (§2.6): CX cuenta hacia atrás con DEC CX + JNZ
    'Programa 1 · A x B con CX y DX (desborde)' = @(
        '; PROD = A x B por sumas sucesivas. AX = A, BX = B,'
        '; CX = vueltas que faltan (baja con DEC CX + JNZ),'
        '; DX = producto. Si una suma pasa de 255: DESB = 1,'
        '; PROD = resto mod 256 y CF = 1. B = 0: sin bucle'
        '; Entrada 1 (A=12, B=10): PROD = 120, DESB = 0, CF = 0'
        '; Entrada 2 (A=30, B=10): 9a suma = 270, PROD = 14,'
        ';   DESB = 1, CF = 1, CX = 2 (vueltas que faltaban)'
        '        LOAD AX, [A]   ; AX = A'
        '        LOAD BX, [B]   ; BX = B'
        '        MOV CX, BX     ; CX = vueltas que faltan'
        '        MOV DX, 0      ; DX = producto'
        '        CMP CX, 0      ; B = 0: no hay vueltas'
        '        JZ fin'
        'bucle:  ADD DX, AX     ; CF=1 si pasa de 255'
        '        JC desborde'
        '        DEC CX         ; ZF=1 al llegar a 0; CF igual'
        '        JNZ bucle      ; quedan vueltas'
        '        JMP fin'
        'desborde: MOV AX, 1    ; MOV no toca los flags'
        '        STORE [DESB], AX'
        'fin:    STORE [PROD], DX'
        '        HLT'
        ''
        '        ORG 80h'
        'A:      DB 12'
        'B:      DB 10'
        'PROD:   DB 0'
        'DESB:   DB 0'
    )
    'Programa 2 · Eco del teclado en el LCD' = @(
        '; Lee CANT teclas de la cola (E0h-E7h, 8 B) y las'
        '; repite en el LCD 8x1. IN da 00h con la cola vacía'
        '; y no toca los flags: CMP + JZ siguen esperando.'
        '; 8 teclas: el LCD las muestra y el cursor vuelve a'
        '; E8h. Con CANT = 9 la novena se teclea cuando la'
        '; cola tiene sitio y va a la posición 0 del LCD.'
        '        LOAD CX, [CANT] ; CX = teclas por leer'
        'espera: IN AX, [KBD]   ; 00h si la cola está vacía'
        '        CMP AX, 0'
        '        JZ espera      ; vacía: seguir esperando'
        '        OUT [LCD], AX  ; eco en el LCD'
        '        DEC CX         ; ZF=1 al terminar'
        '        JNZ espera'
        '        HLT'
        ''
        '        ORG 80h'
        'CANT:   DB 8'
    )
    # programa 3 del catálogo (enunciado 3.2, T30): fallos de página y caché
    # con FIFO y LRU; la traza esperada está en el README (programa 3)
    'Programa 3 · Fallos de página y caché (FIFO/LRU)' = @(
        '; Dos vueltas por 8 páginas virtuales (código en la 0 y'
        '; datos en 1-6 y 8) con solo 7 marcos: hay sustituciones.'
        '; FIFO echa el código; LRU lo guarda (Clock: 16/9/1).'
        '; Esperado tras LOAD (README, programa 3):'
        '; FIFO: 17 fallos, 10 expulsiones, 1 write-back'
        ';       L1I 33/8, L1D 2/14, L2 0/22 (aciertos/fallos)'
        '; LRU:  15 fallos, 8 expulsiones, 1 write-back'
        ';       L1I 35/6, L1D 2/14, L2 0/20'
        '        MOV CX, 2      ; dos vueltas'
        'vuelta: LOAD AX, [P1]  ; página 1'
        '        LOAD BX, [P1B] ; misma línea: L1D acierta'
        '        LOAD AX, [P2]  ; página 2'
        '        LOAD AX, [P3]  ; página 3'
        '        STORE [P4], BX ; página 4: queda sucia (D = 1)'
        '        LOAD AX, [P5]  ; página 5'
        '        LOAD AX, [P6]  ; página 6: los 7 marcos llenos'
        '        LOAD AX, [P8]  ; página 8: hay que sustituir'
        '        DEC CX'
        '        JNZ vuelta'
        '        HLT'
        ''
        '        ORG 020h'
        'P1:     DB 11h'
        'P1B:    DB 22h'
        '        ORG 040h'
        'P2:     DB 33h'
        '        ORG 060h'
        'P3:     DB 44h'
        '        ORG 080h'
        'P4:     DB 0'
        '        ORG 0A0h'
        'P5:     DB 55h'
        '        ORG 0C0h'
        'P6:     DB 66h'
        '        ORG 100h'
        'P8:     DB 77h'
    )
    # presión del swap (T54): las 16 páginas del swap usadas, con 7 marcos;
    # la traza esperada, calculada a mano, está en el README (programa 4)
    'Programa 4 · Presión del swap (16 páginas)' = @(
        '; Escribe un byte en cada página 2-15 (el código ocupa'
        '; la 0 y la 1): 16 páginas para solo 7 marcos.'
        '; La página k recibe k·11h (2 -> 22h ... 15 -> FFh).'
        '; Las sucias que salen vuelven al swap (write-back);'
        '; 12-15 siguen en RAM hasta RESET. Esperado tras LOAD:'
        '; FIFO: 20 fallos, 13 expulsiones, 10 write-back'
        '; LRU 18/11/10 y Clock 19/12/10 (igual orden)'
        '; BX = 22h (la página 2 vuelve del swap), CX = 88h'
        '        MOV AX, 22h'
        '        STORE [040h], AX  ; página 2'
        '        MOV AX, 33h'
        '        STORE [060h], AX  ; página 3'
        '        MOV AX, 44h'
        '        STORE [080h], AX  ; página 4'
        '        MOV AX, 55h'
        '        STORE [0A0h], AX  ; página 5'
        '        MOV AX, 66h'
        '        STORE [0C0h], AX  ; página 6'
        '        MOV AX, 77h'
        '        STORE [0E0h], AX  ; página 7: los 7 marcos llenos'
        '        MOV AX, 88h'
        '        STORE [100h], AX  ; página 8: hay que sustituir'
        '        MOV AX, 99h'
        '        STORE [120h], AX  ; página 9'
        '        MOV AX, 0AAh'
        '        STORE [140h], AX  ; página 10'
        '        MOV AX, 0BBh'
        '        STORE [160h], AX  ; página 11'
        '        MOV AX, 0CCh'
        '        STORE [180h], AX  ; página 12'
        '        MOV AX, 0DDh'
        '        STORE [1A0h], AX  ; página 13'
        '        MOV AX, 0EEh'
        '        STORE [1C0h], AX  ; página 14'
        '        MOV AX, 0FFh'
        '        STORE [1E0h], AX  ; página 15: la última del swap'
        '        LOAD BX, [040h]   ; página 2 otra vez: vuelve del swap'
        '        LOAD CX, [100h]   ; página 8 otra vez'
        '        HLT'
    )
    # recorrido de una tecla hasta el swap (T55): la presión de T54 con un
    # byte que entra por IN; la traza esperada, calculada a mano, está en el
    # README (programa 5)
    'Programa 5 · Del teclado al swap (write-back)' = @(
        '; Tras LOAD teclea una tecla y pulsa RUN: IN la saca de'
        '; la cola (E0h-E7h) y STORE la deja en la página 2.'
        '; Cambia la RAM, no el swap: la página queda sucia'
        '; (D = 1). Con los 7 marcos llenos la página sale y su'
        '; write-back lleva la tecla al swap; LOAD CX la trae.'
        '; Esperado tras LOAD (README, programa 5):'
        '; FIFO: 10 fallos, 3 expulsiones, 2 write-back'
        '; LRU:   9 fallos, 2 expulsiones, 2 write-back'
        '; AX = CX = la tecla, BX = 33h, swap 040h = la tecla'
        'espera: IN AX, [KBD]   ; 00h si la cola está vacía'
        '        CMP AX, 0'
        '        JZ espera      ; vacía: seguir esperando'
        '        STORE [040h], AX  ; página 2: la tecla, solo en RAM'
        '        MOV BX, 33h'
        '        STORE [060h], BX  ; página 3'
        '        STORE [080h], BX  ; página 4'
        '        STORE [0A0h], BX  ; página 5'
        '        STORE [0C0h], BX  ; página 6'
        '        STORE [0E0h], BX  ; página 7: los 7 marcos llenos'
        '        STORE [100h], BX  ; página 8: hay que sustituir'
        '        LOAD CX, [040h]   ; página 2: vuelve del swap'
        '        HLT'
    )
    # recorridos reales de la caché (T56): una traza finita con los casos
    # alcanzables con L1I/L1D de 1 línea y L2 de 4; la secuencia esperada,
    # razonada a mano, está en el README (programa 6)
    'Programa 6 · Recorridos de la caché (L1/L2/RAM)' = @(
        '; Dos vueltas por A, B y C y después dos líneas nuevas'
        '; de código. Se ven el llenado desde la RAM, aciertos'
        '; en L1, la L2 reutilizada (L1 MISS, L2 HIT), el'
        '; write-through, la escritura sin write-allocate, la'
        '; expulsión LRU de L2 y la inclusión: la búsqueda de'
        '; 018h saca la línea de C de L2 y también de L1D.'
        '; Esperado tras LOAD (README, programa 6):'
        '; L1I 31/6, L1D 4/8, L2 8/8, RAM 7 líneas y 5 bytes'
        '; AX = BX = DX = 33h, CX = 2, B = D = 33h'
        'vuelta: LOAD AX, [A]   ; RAM -> L2 -> L1D; luego L2 HIT'
        '        LOAD BX, [B]   ; misma línea: L1D HIT'
        '        STORE [B], AX  ; write-through: L1D, L2 y RAM'
        '        LOAD DX, [C]   ; otra línea: L1D pasa a C'
        '        STORE [B], DX  ; L1D MISS, L2 HIT: L2 y RAM'
        '        INC CX'
        '        CMP CX, 2'
        '        JNZ vuelta     ; 2a vuelta: L1 MISS, L2 HIT'
        '        STORE [D], DX  ; L2 MISS: solo la RAM'
        '        JMP fin        ; salta a otra línea de código'
        '        ORG 018h'
        'fin:    LOAD AX, [C]   ; 018h saca a C de L2 y de L1D'
        '        HLT'
        ''
        '        ORG 040h       ; página 2'
        'A:      DB 11h'
        'B:      DB 22h'
        '        ORG 048h'
        'C:      DB 33h'
        '        ORG 050h'
        'D:      DB 0'
    )
    # demostración de todos los componentes (T57): una pasada corta por el
    # teclado, el LCD, la ALU y sus flags, la MMU, las cachés y el swap; la
    # guía, la matriz de cobertura y lo esperado, calculado a mano, están en
    # el README (programa 7)
    'Programa 7 · Demostración de todos los componentes' = @(
        '; Tras LOAD teclea dos teclas (por ejemplo AB) y pulsa'
        '; RUN. IN las lee de la cola y OUT las repite en el LCD;'
        '; la ALU suma (flags SF y OF, luego ZF y CF). STORE y'
        '; LOAD pasan por la MMU (fallo de página) y las cachés;'
        '; la 2a tecla queda en la RAM (página sucia, Byte trace).'
        '; Tras HLT, RESET la devuelve al swap (write-back).'
        '; Esperado con AB (README, programa 7): AX = 41h,'
        '; BX = 42h, CX = 83h, DX = 0, ZF = CF = 1, LCD AB;'
        '; L1I 16/3, L1D 1/2, L2 1/5; T = 22, 2 fallos'
        'espera: IN AX, [KBD]   ; 00h si la cola está vacía'
        '        CMP AX, 0'
        '        JZ espera      ; vacía: seguir esperando'
        '        OUT [LCD], AX  ; eco de la 1a tecla'
        '        IN BX, [KBD]   ; la 2a tecla (la sigue el Byte trace)'
        '        OUT [LCD], BX'
        '        MOV CX, AX'
        '        ADD CX, BX     ; 41h + 42h = 83h: SF = 1, OF = 1'
        '        STORE [SUMA], CX  ; página 2: fallo; solo RAM'
        '        LOAD DX, [SUMA]   ; RAM -> L2 -> L1D'
        '        STORE [TECLA], BX ; L1D HIT: write-through'
        '        ADD DX, 7Dh    ; 83h + 7Dh = 00h: ZF = 1, CF = 1'
        '        HLT'
        ''
        '        ORG 040h       ; página 2'
        'SUMA:   DB 0'
        'TECLA:  DB 0'
    )
}

# =====================================================================
#  CONSTRUCCIÓN
# =====================================================================
if (Test-Path $Salida) { Remove-Item $Salida -Force }
$ctx = Nuevo-ExcelPropio
$xl = $ctx.App
$xl.ScreenUpdating = $false
try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Simulador'
    foreach ($n in @('Log', 'Teoria', 'C++ (subconjunto)', '_CPU', '_RAM', '_Swap', '_Micro', '_Rutas', '_Aristas', '_Ejemplos', '_ES', '_Cache', '_Consola', '_EjemplosC')) {
        $nueva = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count))
        $nueva.Name = $n
    }

    # =============================================================
    #  REJILLA DE LA HOJA SIMULADOR
    #  Hoja plana: nada queda inmovilizado. A:E lleva los mandos y el
    #  editor; desde F empieza la rejilla uniforme del mapa (GRID_X x GRID_Y
    #  unidades de lámina = 24 x 16 pt por celda). La fila 1 es la banda de
    #  identidad (T31) y la 2 un margen, así mandos, editor y mapa empiezan
    #  a la misma altura, debajo de la banda.
    # =============================================================
    $ws.Cells.Font.Name = 'Segoe UI'
    $ws.Cells.Font.Size = 9
    $ws.Cells.Interior.Color = (Hex2Rgb 'FFFFFF')
    $anchos = [ordered]@{ A = 6; B = 44; C = 210; D = 62; E = 8 }
    foreach ($k in $anchos.Keys) { Set-AnchoPts $ws $k $anchos[$k] }
    $NCOL = [int]($LAM_W / $GRID_X); $NFIL = [int]($LAM_H / $GRID_Y)
    $COL0 = 6; $FIL0 = 3                       # F3 = esquina del mapa
    $COLN = $COL0 + $NCOL - 1; $FILN = $FIL0 + $NFIL - 1
    Set-AnchoPts $ws 'F' ($S * $GRID_X)
    $ws.Range($ws.Columns($COL0 + 1), $ws.Columns($COLN)).ColumnWidth = $ws.Columns($COL0).ColumnWidth
    # [double]: el enlace COM de PowerShell falla («Specified cast is not
    # valid») si RowHeight recibe un entero y luego un decimal
    $ws.Rows(1).RowHeight = [double]$Cabecera.alto
    $ws.Rows(2).RowHeight = [double]3
    $ws.Range("$($FIL0):$($FILN + 4)").RowHeight = $S * $GRID_Y
    # banda de identidad (T31): el fondo del logo a lo ancho de toda la hoja
    $banda = $ws.Range($ws.Cells(1, 1), $ws.Cells(1, $COLN))
    $banda.Interior.Color = (Hex2Rgb $PAL.EQ_FONDO)
    $bb = $banda.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb $PAL.EQ_VERDE)
    # bloque de mandos: filas 3-10 de A:E, sobre el editor
    $FILA_MANDOS = 3; $FILA_MANDOS_FIN = 10
    $ws.Range("A$($FILA_MANDOS):E$($FILA_MANDOS_FIN)").Interior.Color = (Hex2Rgb 'F3F5F9')
    $bb = $ws.Range("A$($FILA_MANDOS_FIN):E$($FILA_MANDOS_FIN)").Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb 'D3DAE6')

    $script:DX = [double]$ws.Columns($COL0).Left
    $script:DY = [double]$ws.Rows($FIL0).Top
    # celda y rango en coordenadas de la rejilla del mapa. OJO: la coma
    # impide que PowerShell desenrolle el Range en sus celdas al devolverlo.
    function Celda([int]$col, [int]$fila) { return , $ws.Cells($FIL0 + $fila, $COL0 + $col) }
    function RangoMapa([int]$c0, [int]$f0, [int]$c1, [int]$f1) { return , $ws.Range((Celda $c0 $f0), (Celda $c1 $f1)) }

    # =============================================================
    #  EDITOR DE ENSAMBLADOR (celdas B:D, bajo los mandos)
    # =============================================================
    $FILA_EDIT = $FILA_MANDOS_FIN + 1   # título; cabecera en $FILA_EDIT + 1 y 40 líneas debajo
    $e0 = $FILA_EDIT + 2; $e1 = $e0 + 39
    $r = $ws.Range("B$($FILA_EDIT):D$($FILA_EDIT)"); $r.Merge(); $r.Value2 = 'Programa en ensamblador'
    $r.Font.Size = 11.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '1F3864')
    $ws.Range("B$($FILA_EDIT + 1)").Value2 = 'Dir'; $ws.Range("C$($FILA_EDIT + 1)").Value2 = 'Código'; $ws.Range("D$($FILA_EDIT + 1)").Value2 = 'Bytes'
    $h = $ws.Range("B$($FILA_EDIT + 1):D$($FILA_EDIT + 1)"); $h.Font.Bold = $true; $h.Interior.Color = (Hex2Rgb '1F3864'); $h.Font.Color = (Hex2Rgb 'FFFFFF')
    $ed = $ws.Range("B$($e0):D$($e1)")
    $ed.Font.Name = 'Consolas'; $ed.Font.Size = 9
    $ed.Borders.LineStyle = 1; $ed.Borders.Color = (Hex2Rgb 'D9D9D9')
    $ws.Range("B$($e0):B$($e1)").Font.Color = (Hex2Rgb '7F7F7F'); $ws.Range("B$($e0):B$($e1)").HorizontalAlignment = -4108
    $ws.Range("D$($e0):D$($e1)").Font.Color = (Hex2Rgb '2F5597')
    $ws.Range("C$($e0):C$($e1)").Interior.Color = (Hex2Rgb 'FFFFFF')
    # sin esto, una linea larga desborda sobre Bytes y sobre el diagrama
    $ws.Range("C$($e0):C$($e1)").ShrinkToFit = $true
    $ws.Range("B$($e0):B$($e1)").Interior.Color = (Hex2Rgb 'F7F7F7')
    $ws.Range("D$($e0):D$($e1)").Interior.Color = (Hex2Rgb 'F7F7F7')
    $es = $ws.Range("B$($e1 + 1):D$($e1 + 2)"); $es.Merge(); $es.WrapText = $true; $es.VerticalAlignment = -4160
    $es.Font.Size = 9; $es.Font.Color = (Hex2Rgb '1F3864')
    $fa = $ws.Rows($e1 + 3)
    [void](Nueva-Etiqueta $ws 'LBL_AYUDA' 4 ([double]$fa.Top + 2) 322 44 'STEP = 1 micro-operación (1 ciclo de reloj) · STEP INSTR = 1 instrucción · RUN usa la velocidad del deslizador; sin "Animar datos" va mucho más rápido. Los botones de vista recorren el mapa.' 8 $false '595959' 1 $true 1)

    Ocultar-AvisoTexto $ws "B$($e0):B$($e1)"
    Ocultar-AvisoTexto $ws "D$($e0):D$($e1)"
    # Los nombres de rango se crean OCULTOS (3er argumento = $false): con el
    # zoom por debajo del 40 % Excel dibuja en azul el nombre de cada rango
    # visible encima de sus celdas. Ocultos siguen funcionando igual en VBA,
    # formulas y validaciones.
    foreach ($par in @(@('EDITOR_DIR', "B$($e0):B$($e1)"), @('EDITOR_COD', "C$($e0):C$($e1)"), @('EDITOR_HEX', "D$($e0):D$($e1)"),
            @('EDITOR_TODO', "B$($e0):D$($e1)"), @('ESTADO', "B$($e1 + 1)"))) {
        [void]$wb.Names.Add($par[0], "='Simulador'!" + ($ws.Range($par[1]).Address()), $false)
    }

    # =============================================================
    #  FONDO DE LAS ZONAS DEL MAPA (relleno de celdas: las formas van
    #  encima y los paneles de celdas lo sustituyen donde están)
    # =============================================================
    foreach ($z in $Zonas) {
        $rz = RangoMapa ($z.x / $GRID_X) ($z.y / $GRID_Y) (($z.x + $z.w) / $GRID_X - 1) (($z.y + $z.h) / $GRID_Y - 1)
        $rz.Interior.Color = (Hex2Rgb $z.fill)
    }

    # =============================================================
    #  PANELES DE CELDAS DEL MAPA (posiciones en Layout.ps1)
    # =============================================================
    $pc = @{}
    foreach ($p in $PanelesCeldas) { $pc[$p.n] = $p }

    # --- programa elegido del catálogo (EJEMPLO_SEL), en el disco ---
    $p = $pc['CELDAS_EJEMPLO']
    $r = RangoMapa $p.col $p.fila ($p.col + 1) $p.fila; $r.Merge(); $r.Value2 = 'Program:'; $r.Font.Bold = $true
    $sel = RangoMapa ($p.col + 2) $p.fila ($p.col + 13) $p.fila; $sel.Merge()
    $sel.Interior.Color = (Hex2Rgb 'FFF2CC'); $sel.Borders.LineStyle = 1; $sel.ShrinkToFit = $true
    [void]$wb.Names.Add('EJEMPLO_SEL', "='Simulador'!" + $sel.Cells(1, 1).Address(), $false)
    $rb = RangoMapa ($p.col + 14) $p.fila ($p.col + $p.cols - 1) $p.fila
    [void](Nuevo-Boton $ws 'BTN_EJEMPLO' ([double]$rb.Left + 2) ([double]$rb.Top + 1) ([double]$rb.Width - 4) ([double]$rb.Height - 2) 'Load' 'Btn_Ejemplo' '1F3864')
    $ws.Shapes.Item('BTN_EJEMPLO').TextFrame2.TextRange.Font.Size = 8.5

    # --- catálogo de programas (T28), bajo el programa elegido: título,
    #     cabecera, 7 filas de la lista (# | programa | líneas | origen),
    #     New / Open / Delete / Verify / Load / Assemble & Run, Save as con
    #     su nombre y Restore examples, el resultado y la pregunta del
    #     editor CRUD (EF-19) con Confirm y Cancel, ocultos mientras no hay
    #     nada que confirmar. ModCatalogo pinta la lista y resalta el elegido ---
    $p = $pc['CELDAS_CATALOGO']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 17) $f0; $r.Merge(); $r.Value2 = 'Program catalog'
    $r.Font.Bold = $true; $r.Font.Size = 10.5; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb '1F3864')
    [void]$wb.Names.Add('CATALOGO_TITULO', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    $columnasCat = @(@(0, 0, '#'), @(1, 12, 'Program'), @(13, 14, 'Lines'), @(15, 17, 'Origin'))
    for ($k = 1; $k -le 8; $k++) {
        foreach ($cc in $columnasCat) {
            $m = RangoMapa ($c0 + $cc[0]) ($f0 + $k) ($c0 + $cc[1]) ($f0 + $k)
            if ($cc[1] -gt $cc[0]) { $m.Merge() }
            if ($k -eq 1) { $m.Value2 = $cc[2] }
            if ($cc[2] -ne 'Program') { $m.HorizontalAlignment = -4108 }
        }
    }
    $h = RangoMapa $c0 ($f0 + 1) ($c0 + 17) ($f0 + 1); $h.Font.Bold = $true; $h.Interior.Color = (Hex2Rgb '1F3864'); $h.Font.Color = (Hex2Rgb 'FFFFFF')
    $lista = RangoMapa $c0 ($f0 + 2) ($c0 + 17) ($f0 + 8)
    $lista.Font.Size = 8.5; $lista.ShrinkToFit = $true
    $lista.Borders.Item(12).LineStyle = 1; $lista.Borders.Item(12).Color = (Hex2Rgb 'D9D9D9')
    [void]$wb.Names.Add('CATALOGO_LISTA', "='Simulador'!" + $lista.Address(), $false)
    # botones: nombre, rótulo, macro, color, fila del panel, primera y última columna
    $botonesCat = @(
        @('BTN_CAT_NUEVO', 'New', 'Btn_CatNuevo', '44546A', 9, 0, 2), @('BTN_CAT_ABRIR', 'Open', 'Btn_CatAbrir', '44546A', 9, 3, 5),
        @('BTN_CAT_BORRAR', 'Delete', 'Btn_CatBorrar', 'C00000', 9, 6, 8), @('BTN_CAT_VERIFICAR', 'Verify', 'Btn_CatVerificar', '2E75B6', 9, 9, 11),
        @('BTN_CAT_CARGAR', 'Load', 'Btn_CatCargar', '1F3864', 9, 12, 14), @('BTN_CAT_EJECUTAR', 'Assemble & Run', 'Btn_CatEnsamblarCorrer', '375623', 9, 15, 17),
        @('BTN_CAT_GUARDAR', 'Save', 'Btn_CatGuardar', '548235', 10, 11, 13), @('BTN_CAT_RESTAURAR', 'Restore examples', 'Btn_CatRestaurar', '595959', 10, 14, 17),
        @('BTN_CAT_CONFIRMAR', 'Confirm', 'Btn_CatConfirmar', 'C00000', 12, 12, 14), @('BTN_CAT_CANCELAR', 'Cancel', 'Btn_CatCancelar', '595959', 12, 15, 17))
    foreach ($bc in $botonesCat) {
        $rb = RangoMapa ($c0 + $bc[5]) ($f0 + $bc[4]) ($c0 + $bc[6]) ($f0 + $bc[4])
        $sh = Nuevo-Boton $ws $bc[0] ([double]$rb.Left + 2) ([double]$rb.Top + 1) ([double]$rb.Width - 4) ([double]$rb.Height - 2) $bc[1] $bc[2] $bc[3]
        $sh.TextFrame2.TextRange.Font.Size = 8.5
    }
    $r = RangoMapa $c0 ($f0 + 10) ($c0 + 2) ($f0 + 10); $r.Merge(); $r.Value2 = 'Save as:'; $r.Font.Bold = $true
    $r = RangoMapa ($c0 + 3) ($f0 + 10) ($c0 + 10) ($f0 + 10); $r.Merge()
    $r.Interior.Color = (Hex2Rgb 'FFF2CC'); $r.Borders.LineStyle = 1; $r.ShrinkToFit = $true
    [void]$wb.Names.Add('CATALOGO_NOMBRE', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    $r = RangoMapa $c0 ($f0 + 11) ($c0 + 17) ($f0 + 11); $r.Merge(); $r.Font.Size = 8; $r.ShrinkToFit = $true
    $r.Value2 = 'New empties the editor · Open copies a program to it · Save keeps it (asks before replacing) · Delete asks first · Restore examples brings back the originals'
    $r.Font.Color = (Hex2Rgb '595959')
    [void]$wb.Names.Add('CATALOGO_AVISO', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    # la pregunta del editor CRUD (EF-19): ModCatalogo la escribe y muestra
    # Confirm y Cancel; vacía, con sus dos botones ocultos
    $r = RangoMapa $c0 ($f0 + 12) ($c0 + 11) ($f0 + 12); $r.Merge(); $r.Font.Size = 8.5; $r.ShrinkToFit = $true
    $r.IndentLevel = 1
    [void]$wb.Names.Add('CATALOGO_PREGUNTA', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    foreach ($n in 'BTN_CAT_CONFIRMAR', 'BTN_CAT_CANCELAR') { $ws.Shapes.Item($n).Visible = 0 }

    # --- matriz de memoria 16 x 16, en la zona de la RAM: 8 marcos de 32 B ---
    #   columna c0 = rótulos de fila, c0+1..c0+16 = bytes, c0+17 = marco y
    #   página residente (dos celdas combinadas por marco, MEM_MARCOS). Los
    #   bordes entre marcos y el tinte de cada uno los pinta MemPintar.
    $p = $pc['CELDAS_MATRIZ']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 16) $f0; $r.Merge(); $r.Value2 = 'Main Memory (RAM) · 8 frames × 32 B (00h–FFh)'
    $r.Font.Size = 11.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '1F3864')
    for ($k = 0; $k -lt 16; $k++) {
        (Celda ($c0 + 1 + $k) ($f0 + 1)).Value2 = ('{0:X}' -f $k)
        (Celda $c0 ($f0 + 2 + $k)).Value2 = "'" + ('{0:X}0' -f $k)
    }
    # cabecera, rótulos de fila y bytes centrados en las dos direcciones
    # (T33); los rótulos «00»-«90» son texto con cifras: sin el triangulito
    $cab = RangoMapa $c0 ($f0 + 1) ($c0 + 16) ($f0 + 1)
    $cab.Font.Bold = $true; $cab.HorizontalAlignment = -4108; $cab.VerticalAlignment = -4108
    $cab.Interior.Color = (Hex2Rgb '1F3864'); $cab.Font.Color = (Hex2Rgb 'FFFFFF')
    $rot = RangoMapa $c0 ($f0 + 2) $c0 ($f0 + 17)
    $rot.Font.Bold = $true; $rot.HorizontalAlignment = -4108; $rot.VerticalAlignment = -4108
    $rot.Interior.Color = (Hex2Rgb '1F3864'); $rot.Font.Color = (Hex2Rgb 'FFFFFF')
    Ocultar-AvisoTexto $ws $rot.Address()
    $g = RangoMapa ($c0 + 1) ($f0 + 2) ($c0 + 16) ($f0 + 17)
    $g.Font.Name = 'Consolas'; $g.Font.Size = 9.5; $g.HorizontalAlignment = -4108; $g.VerticalAlignment = -4108; $g.Interior.Color = (Hex2Rgb 'FFFFFF')
    Ocultar-AvisoTexto $ws $g.Address()
    [void]$wb.Names.Add('MEM_GRID', "='Simulador'!" + $g.Address(), $false)
    # leyenda (mismos colores que MemPintar): el origen de cada byte (EF-13),
    # lo libre con el tinte de su marco, el marco 7 de E/S y el último acceso.
    # Cada rótulo ocupa las celdas vacías que siguen a su muestra
    foreach ($l in @(@(1, '9DC3E6', 'opcode'), @(4, 'BDD7EE', 'operand'), @(7, 'A9D08E', 'data'), @(9, 'EEF3FA', 'free'),
                     @(11, 'EEF6E9', 'I/O'), @(13, 'FFE699', 'read'), @(15, 'F8CBAD', 'written'))) {
        $sw = Celda ($c0 + $l[0]) ($f0 + 18); $sw.Interior.Color = (Hex2Rgb $l[1]); $sw.Borders.LineStyle = 1
        $tx = Celda ($c0 + $l[0] + 1) ($f0 + 18); $tx.Value2 = $l[2]; $tx.Font.Size = 8.5
    }
    (Celda ($c0 + 17) ($f0 + 1)).Value2 = 'M'
    for ($q = 0; $q -lt 8; $q++) {
        $m = RangoMapa ($c0 + 17) ($f0 + 2 + 2 * $q) ($c0 + 17) ($f0 + 3 + 2 * $q); $m.Merge()
        $m.WrapText = $true; $m.HorizontalAlignment = -4108; $m.VerticalAlignment = -4108
        $m.Font.Size = 7.5; $m.Font.Bold = $true; $m.Font.Color = (Hex2Rgb '404040')
    }
    $cab2 = Celda ($c0 + 17) ($f0 + 1); $cab2.Font.Bold = $true; $cab2.HorizontalAlignment = -4108
    $cab2.Interior.Color = (Hex2Rgb '1F3864'); $cab2.Font.Color = (Hex2Rgb 'FFFFFF')
    [void]$wb.Names.Add('MEM_MARCOS', "='Simulador'!" + (RangoMapa ($c0 + 17) ($f0 + 2) ($c0 + 17) ($f0 + 17)).Address(), $false)
    # la nota, en las dos filas bajo la leyenda y a lo ancho de la matriz: en
    # una sola celda se salía hasta la zona de las cachés
    $nota = RangoMapa $c0 ($f0 + 19) ($c0 + 17) ($f0 + 20); $nota.Merge(); $nota.WrapText = $true; $nota.VerticalAlignment = -4160
    $nota.Value2 = 'Borde azul grueso = celda a la que apunta el PC. Puedes escribir un byte en cualquier celda (hex, #123 decimal, 00101010b binario). Los botones del inspector cambian el formato de toda la matriz.'
    $nota.Font.Size = 8; $nota.Font.Italic = $true; $nota.Font.Color = (Hex2Rgb '595959')

    # --- inspector, bajo la matriz. Los rótulos de los cuatro formatos son
    #     botones (T32) que pasan toda la matriz a ese formato; el elegido,
    #     en oscuro (MemFormatoBotones). Hexadecimal al empezar ---
    $p = $pc['CELDAS_INSPECTOR']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 16) $f0; $r.Merge(); $r.Value2 = 'Inspector de celda  ·  selecciona una celda de la matriz'
    $r.Font.Bold = $true; $r.Font.Size = 10.5; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb '1F3864')
    $filasInsp = @(@(1, 'Dirección', 'INSP_DIR', ''), @(2, 'Hexadecimal', 'INSP_HEX', 'Hex'), @(3, 'Binario', 'INSP_BIN', 'Bin'),
        @(4, 'Decimal', 'INSP_DEC', 'Dec'), @(5, 'Mnemónico', 'INSP_MNEM', 'Mnem'))
    foreach ($fi in $filasInsp) {
        $e = RangoMapa $c0 ($f0 + $fi[0]) ($c0 + 3) ($f0 + $fi[0]); $e.Merge(); $e.Font.Bold = $true
        if ($fi[3]) {
            $sh = Nuevo-Boton $ws "BTN_FMT_$($fi[3].ToUpper())" ([double]$e.Left + 2) ([double]$e.Top + 1) ([double]$e.Width - 4) ([double]$e.Height - 2) $fi[1] "Btn_Formato$($fi[3])" $(if ($fi[3] -eq 'Hex') { '1F3864' } else { 'DCE3EF' })
            $sh.TextFrame2.TextRange.Font.Size = 8
            if ($fi[3] -ne 'Hex') { $sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = (Hex2Rgb '1F3864') }
        } else { $e.Value2 = $fi[1] }
        $v = RangoMapa ($c0 + 4) ($f0 + $fi[0]) ($c0 + 16) ($f0 + $fi[0]); $v.Merge(); $v.Font.Name = 'Consolas'; $v.Font.Size = 9.5
        $v.Interior.Color = (Hex2Rgb 'FAFAFA'); $v.Borders.LineStyle = 1; $v.Borders.Color = (Hex2Rgb 'D9D9D9')
        [void]$wb.Names.Add($fi[2], "='Simulador'!" + $v.Cells(1, 1).Address(), $false)
    }

    # --- teclado (T25), en la zona de E/S: lo escrito en KBD_ENTRADA entra en
    #     la cola de E0h-E7h. Columnas c0+2..c0+9 = los 8 bytes (carácter,
    #     hexadecimal y punteros, KBD_BYTES); c0+10..c0+12 = cuenta y estado.
    #     ModES pinta los valores ---
    $p = $pc['CELDAS_KBD']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 12) $f0; $r.Merge(); $r.Value2 = 'Keyboard · 8-byte queue in RAM (E0h–E7h)'
    $r.Font.Size = 10.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '3F6B2A')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '3F6B2A')
    $r = RangoMapa $c0 ($f0 + 1) ($c0 + 2) ($f0 + 1); $r.Merge(); $r.Value2 = 'Type:'; $r.Font.Bold = $true
    $ent = RangoMapa ($c0 + 3) ($f0 + 1) ($c0 + 9) ($f0 + 1); $ent.Merge()
    $ent.NumberFormat = '@'; $ent.Font.Name = 'Consolas'
    $ent.Interior.Color = (Hex2Rgb 'FFF2CC'); $ent.Borders.LineStyle = 1; $ent.Borders.Color = (Hex2Rgb 'BF8F00')
    [void]$wb.Names.Add('KBD_ENTRADA', "='Simulador'!" + $ent.Cells(1, 1).Address(), $false)
    $r = RangoMapa ($c0 + 10) ($f0 + 1) ($c0 + 12) ($f0 + 1); $r.Merge(); $r.Value2 = 'then Enter'
    $r.Font.Size = 8; $r.Font.Italic = $true; $r.Font.Color = (Hex2Rgb '595959')
    $r = RangoMapa $c0 ($f0 + 2) ($c0 + 1) ($f0 + 2); $r.Merge(); $r.Value2 = 'Addr'
    for ($k = 0; $k -lt 8; $k++) { (Celda ($c0 + 2 + $k) ($f0 + 2)).Value2 = ('E{0}h' -f $k) }
    $r = RangoMapa ($c0 + 10) ($f0 + 2) ($c0 + 12) ($f0 + 2); $r.Merge(); $r.Value2 = 'In queue'
    $cab = RangoMapa $c0 ($f0 + 2) ($c0 + 12) ($f0 + 2)
    $cab.Font.Bold = $true; $cab.Font.Size = 8.5; $cab.HorizontalAlignment = -4108
    $cab.Interior.Color = (Hex2Rgb '3F6B2A'); $cab.Font.Color = (Hex2Rgb 'FFFFFF')
    foreach ($fi in @(@(3, 'Char'), @(4, 'Hex'), @(5, 'Ptr'))) {
        $r = RangoMapa $c0 ($f0 + $fi[0]) ($c0 + 1) ($f0 + $fi[0]); $r.Merge(); $r.Value2 = $fi[1]
        $r.Font.Bold = $true; $r.Font.Size = 8.5
    }
    $g = RangoMapa ($c0 + 2) ($f0 + 3) ($c0 + 9) ($f0 + 5)
    $g.Font.Name = 'Consolas'; $g.Font.Size = 9; $g.HorizontalAlignment = -4108; $g.Interior.Color = (Hex2Rgb 'FFFFFF')
    $g.Borders.LineStyle = 1; $g.Borders.Color = (Hex2Rgb 'A9D18E')
    (RangoMapa ($c0 + 2) ($f0 + 5) ($c0 + 9) ($f0 + 5)).Font.Bold = $true
    Ocultar-AvisoTexto $ws $g.Address()
    [void]$wb.Names.Add('KBD_BYTES', "='Simulador'!" + $g.Address(), $false)
    $r = RangoMapa ($c0 + 10) ($f0 + 3) ($c0 + 12) ($f0 + 4); $r.Merge()
    $r.Font.Size = 13; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '3F6B2A')
    $r.HorizontalAlignment = -4108; $r.VerticalAlignment = -4108
    [void]$wb.Names.Add('KBD_N', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    $r = RangoMapa ($c0 + 10) ($f0 + 5) ($c0 + 12) ($f0 + 5); $r.Merge()
    $r.Font.Size = 8.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb 'C00000'); $r.HorizontalAlignment = -4108
    [void]$wb.Names.Add('KBD_ESTADO', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    foreach ($fi in @(@(6, 'KBD_PUNTEROS'), @(7, 'KBD_BUFFER'), @(8, 'KBD_AVISO'))) {
        $r = RangoMapa $c0 ($f0 + $fi[0]) ($c0 + 12) ($f0 + $fi[0]); $r.Merge(); $r.Font.Size = 8.5
        [void]$wb.Names.Add($fi[1], "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    }
    (Celda $c0 ($f0 + 8)).Font.Bold = $true
    $r = RangoMapa $c0 ($f0 + 9) ($c0 + 12) ($f0 + 9); $r.Merge()
    $r.Value2 = 'Printable ASCII only (20h–7Eh) · full queue rejects the key · LOAD/RESET empty it'
    $r.Font.Size = 7.5; $r.Font.Italic = $true; $r.Font.Color = (Hex2Rgb '595959')

    # --- LCD 8×1 (T26), bajo el teclado: la pantalla muestra el búfer de
    #     video E8h-EFh. Columnas c0+2..c0+9 = las 8 posiciones (pantalla en
    #     LCD_PANTALLA; hexadecimal y cursor en LCD_BYTES); c0+10..c0+12 =
    #     latch Ld_LCD y cursor. ModES pinta los valores ---
    $p = $pc['CELDAS_LCD']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 12) $f0; $r.Merge(); $r.Value2 = 'LCD 8×1 · video buffer in RAM (E8h–EFh)'
    $r.Font.Size = 10.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '3F6B2A')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '3F6B2A')
    $r = RangoMapa $c0 ($f0 + 1) ($c0 + 1) ($f0 + 2); $r.Merge(); $r.Value2 = 'Screen'; $r.Font.Bold = $true; $r.VerticalAlignment = -4108
    for ($k = 0; $k -lt 8; $k++) { [void](RangoMapa ($c0 + 2 + $k) ($f0 + 1) ($c0 + 2 + $k) ($f0 + 2)).Merge() }
    $pantallaLcd = RangoMapa ($c0 + 2) ($f0 + 1) ($c0 + 9) ($f0 + 2)
    $pantallaLcd.Font.Name = 'Consolas'; $pantallaLcd.Font.Size = 18; $pantallaLcd.Font.Bold = $true; $pantallaLcd.Font.Color = (Hex2Rgb '1E2D12')
    $pantallaLcd.HorizontalAlignment = -4108; $pantallaLcd.VerticalAlignment = -4108
    $pantallaLcd.Interior.Color = (Hex2Rgb 'B8CC8A'); $pantallaLcd.Borders.LineStyle = 1; $pantallaLcd.Borders.Color = (Hex2Rgb 'A3B878')
    foreach ($ib in 7, 8, 9, 10) { $bb = $pantallaLcd.Borders.Item($ib); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '2F3B23') }
    [void]$wb.Names.Add('LCD_PANTALLA', "='Simulador'!" + $pantallaLcd.Address(), $false)
    $r = RangoMapa ($c0 + 10) ($f0 + 1) ($c0 + 12) ($f0 + 2); $r.Merge(); $r.WrapText = $true
    $r.Font.Size = 8.5; $r.Font.Bold = $true; $r.HorizontalAlignment = -4108; $r.VerticalAlignment = -4108
    $r.Borders.LineStyle = 1; $r.Borders.Color = (Hex2Rgb 'A9D18E')
    [void]$wb.Names.Add('LCD_LD', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    $r = RangoMapa $c0 ($f0 + 3) ($c0 + 1) ($f0 + 3); $r.Merge(); $r.Value2 = 'Addr'
    for ($k = 0; $k -lt 8; $k++) { (Celda ($c0 + 2 + $k) ($f0 + 3)).Value2 = ('E{0:X}h' -f (8 + $k)) }
    $r = RangoMapa ($c0 + 10) ($f0 + 3) ($c0 + 12) ($f0 + 3); $r.Merge(); $r.Value2 = 'Cursor'
    $cab = RangoMapa $c0 ($f0 + 3) ($c0 + 12) ($f0 + 3)
    $cab.Font.Bold = $true; $cab.Font.Size = 8.5; $cab.HorizontalAlignment = -4108
    $cab.Interior.Color = (Hex2Rgb '3F6B2A'); $cab.Font.Color = (Hex2Rgb 'FFFFFF')
    foreach ($fi in @(@(4, 'Hex'), @(5, 'Cur'))) {
        $r = RangoMapa $c0 ($f0 + $fi[0]) ($c0 + 1) ($f0 + $fi[0]); $r.Merge(); $r.Value2 = $fi[1]
        $r.Font.Bold = $true; $r.Font.Size = 8.5
    }
    $g = RangoMapa ($c0 + 2) ($f0 + 4) ($c0 + 9) ($f0 + 5)
    $g.Font.Name = 'Consolas'; $g.Font.Size = 9; $g.HorizontalAlignment = -4108; $g.Interior.Color = (Hex2Rgb 'FFFFFF')
    $g.Borders.LineStyle = 1; $g.Borders.Color = (Hex2Rgb 'A9D18E')
    (RangoMapa ($c0 + 2) ($f0 + 5) ($c0 + 9) ($f0 + 5)).Font.Color = (Hex2Rgb 'ED7D31')
    Ocultar-AvisoTexto $ws $g.Address()
    [void]$wb.Names.Add('LCD_BYTES', "='Simulador'!" + $g.Address(), $false)
    $r = RangoMapa ($c0 + 10) ($f0 + 4) ($c0 + 12) ($f0 + 5); $r.Merge()
    $r.Font.Name = 'Consolas'; $r.Font.Size = 13; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '3F6B2A')
    $r.HorizontalAlignment = -4108; $r.VerticalAlignment = -4108
    [void]$wb.Names.Add('LCD_CURSOR', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    foreach ($fi in @(@(6, 'LCD_LATCH'), @(7, 'LCD_ULTIMO'))) {
        $r = RangoMapa $c0 ($f0 + $fi[0]) ($c0 + 12) ($f0 + $fi[0]); $r.Merge(); $r.Font.Size = 8.5; $r.ShrinkToFit = $true
        [void]$wb.Names.Add($fi[1], "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    }
    foreach ($fi in @(@(8, 'OUT [LCD] (#27) latches one byte at the cursor, which wraps after EFh'),
            @(9, 'Not printable shows ▒ · 00h is a blank position · LOAD/RESET clear it'))) {
        $r = RangoMapa $c0 ($f0 + $fi[0]) ($c0 + 12) ($f0 + $fi[0]); $r.Merge(); $r.Value2 = $fi[1]
        $r.Font.Size = 7.5; $r.Font.Italic = $true; $r.Font.Color = (Hex2Rgb '595959')
    }

    # --- consola del sistema (T44), junto al teclado y el LCD: título, 19
    #     líneas (CONSOLA_SALIDA, las últimas del historial de _Consola),
    #     la entrada tras «>» (CONSOLA_ENTRADA) con Send, y una pista.
    #     Fondo negro y Consolas; ModConsola pinta cada línea con su color ---
    $p = $pc['CELDAS_CONSOLA']; $c0 = $p.col; $f0 = $p.fila; $c1 = $c0 + $p.cols - 1
    $r = RangoMapa $c0 $f0 $c1 ($f0 + $p.filas - 1)
    $r.Interior.Color = (Hex2Rgb '0C0C0C'); $r.Font.Name = 'Consolas'; $r.Font.Size = 8.5; $r.Font.Color = (Hex2Rgb 'D0D0D0')
    $r = RangoMapa $c0 $f0 $c1 $f0; $r.Merge(); $r.Value2 = 'System console · AYUDA / HELP lists the commands'
    $r.Interior.Color = (Hex2Rgb '262626'); $r.Font.Color = (Hex2Rgb 'FFFFFF'); $r.Font.Bold = $true; $r.Font.Name = 'Segoe UI'; $r.Font.Size = 9.5
    for ($k = 1; $k -le 19; $k++) {
        $m = RangoMapa $c0 ($f0 + $k) $c1 ($f0 + $k); $m.Merge(); $m.HorizontalAlignment = -4131; $m.ShrinkToFit = $true
    }
    $r = RangoMapa $c0 ($f0 + 1) $c1 ($f0 + 19)
    [void]$wb.Names.Add('CONSOLA_SALIDA', "='Simulador'!" + $r.Address(), $false)
    $r = Celda $c0 ($f0 + 20); $r.Value2 = '>'; $r.Font.Color = (Hex2Rgb '4EC94E'); $r.Font.Bold = $true; $r.HorizontalAlignment = -4152
    $r = RangoMapa ($c0 + 1) ($f0 + 20) ($c1 - 3) ($f0 + 20); $r.Merge()
    $r.Interior.Color = (Hex2Rgb '1A1A1A'); $r.Font.Color = (Hex2Rgb '4EC94E'); $r.ShrinkToFit = $true
    $r.Borders.LineStyle = 1; $r.Borders.Color = (Hex2Rgb '4EC94E')
    [void]$wb.Names.Add('CONSOLA_ENTRADA', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    $rb = RangoMapa ($c1 - 2) ($f0 + 20) $c1 ($f0 + 20)
    $sh = Nuevo-Boton $ws 'BTN_CONSOLA_ENVIAR' ([double]$rb.Left + 2) ([double]$rb.Top + 1) ([double]$rb.Width - 4) ([double]$rb.Height - 2) 'Send' 'Btn_ConsolaEnviar' '2DA865'
    $sh.TextFrame2.TextRange.Font.Size = 8.5
    $r = RangoMapa $c0 ($f0 + 21) $c1 ($f0 + 21); $r.Merge(); $r.ShrinkToFit = $true; $r.Font.Size = 7.5; $r.Font.Color = (Hex2Rgb '9E9E9E')
    $r.Value2 = 'Enter or Send runs the command · green ok · cyan info · amber warning · red error'
    $hc = $wb.Worksheets.Item('_Consola')
    Set-Valor $hc.Range('A1') 'texto'; Set-Valor $hc.Range('B1') 'tipo'; $hc.Range('D1').Value2 = 0

    # --- teclado en pantalla (T51), bajo el LCD y la consola: título con su
    #     pista y las 43 teclas de Layout (TecladoPantalla), centradas en las
    #     filas de debajo (TECLADO_PANEL = el panel entero). Cada tecla es la
    #     forma KEY_<nombre> con la macro Btn_Tecla (ModES); se colocan sobre
    #     las celdas, como los botones del catálogo. Los rótulos de Caps y
    #     Shift los pinta TecladoRotular al terminar ---
    $p = $pc['CELDAS_TECLADO']; $c0 = $p.col; $f0 = $p.fila; $c1 = $c0 + $p.cols - 1; $tp = $TecladoPantalla
    $r = RangoMapa $c0 $f0 ($c1 - 12) $f0; $r.Merge(); $r.Value2 = $tp.titulo
    $r.Font.Size = 10.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '3F6B2A')
    $r = RangoMapa ($c1 - 11) $f0 $c1 $f0; $r.Merge(); $r.Value2 = $tp.pista; $r.HorizontalAlignment = -4152
    $r.Font.Size = 7.5; $r.Font.Italic = $true; $r.Font.Color = (Hex2Rgb '595959'); $r.ShrinkToFit = $true
    $bb = (RangoMapa $c0 $f0 $c1 $f0).Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '3F6B2A')
    [void]$wb.Names.Add('TECLADO_PANEL', "='Simulador'!" + (RangoMapa $c0 $f0 $c1 ($f0 + $p.filas - 1)).Address(), $false)
    $zt = RangoMapa $c0 ($f0 + 1) $c1 ($f0 + $p.filas - 1)
    $u = [double]$tp.u; $hueco = $u - $tp.ancho
    # cada tecla con su x y su ancho en u y su fila; Espacio, centrado bajo
    # todas las demás
    $teclasPantalla = @()
    for ($i = 0; $i -lt $tp.filas.Count; $i++) {
        $xt = [double]$tp.filas[$i].x0
        foreach ($tk in $tp.filas[$i].teclas) {
            if ($tk -is [string]) { $tk = @{ n = $tk; t = $tk } }
            $wt = if ($tk.w) { [double]$tk.w } else { 1.0 }
            $teclasPantalla += @{ n = $tk.n; t = $tk.t; x = $xt; w = $wt; fila = $i }
            $xt += $wt
        }
    }
    $extension = ($teclasPantalla | ForEach-Object { $_.x + $_.w } | Measure-Object -Maximum).Maximum
    $teclasPantalla += @{ n = 'SPACE'; t = 'Space'; x = ($extension - $tp.espacio) / 2; w = [double]$tp.espacio; fila = $tp.filas.Count }
    $x0 = [double]$zt.Left + ([double]$zt.Width - ($extension * $u - $hueco)) / 2
    $y0 = [double]$zt.Top + ([double]$zt.Height - ($tp.filas.Count * $tp.paso + $tp.alto)) / 2
    foreach ($tk in $teclasPantalla) {
        $sh = Nueva-Caja $ws ('KEY_' + $tk.n) ($x0 + $tk.x * $u) ($y0 + $tk.fila * $tp.paso) ($tk.w * $u - $hueco) $tp.alto 'FFFFFF' '7F9F6A' 0.75 5
        Set-Texto $sh $tk.t 11 $true '1E2D12' 2
        $sh.OnAction = 'Btn_Tecla'
    }

    # --- cachés (T24), en su zona: L1I, L1D y L2 como tablas TAG | DATA.
    #     Fila 0: nombre, indicador HIT/MISS (CACHE_<nivel>_IND) y contadores
    #     (CACHE_<nivel>_CTA); fila 1: cabecera; después las líneas
    #     (CACHE_<nivel>_LIN: V, Tag, Line, +0..+7 y LRU; a su derecha, en L2,
    #     el último uso) y la nota del último acceso (CACHE_<nivel>_NOTA). L2
    #     añade el tráfico con la RAM (CACHE_RAM) y una leyenda. ModCache
    #     pinta los valores ---
    $titulosCache = @('V', 'Tag', 'Line', '+0', '+1', '+2', '+3', '+4', '+5', '+6', '+7', 'LRU')
    foreach ($cn in @(@('CELDAS_L1I', 'L1I', 'L1I · instruction cache · 1 line × 8 B', 1),
            @('CELDAS_L1D', 'L1D', 'L1D · data cache · 1 line × 8 B', 1),
            @('CELDAS_L2', 'L2', 'L2 · unified · 4 lines × 8 B · fully associative, LRU', 4))) {
        $p = $pc[$cn[0]]; $c0 = $p.col; $f0 = $p.fila; $nl = $cn[3]
        $r = RangoMapa $c0 $f0 ($c0 + 7) $f0; $r.Merge(); $r.Value2 = $cn[2]
        $r.Font.Size = 9.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '7F6000'); $r.ShrinkToFit = $true
        $r = RangoMapa ($c0 + 8) $f0 ($c0 + 9) $f0; $r.Merge(); $r.HorizontalAlignment = -4108
        $r.Font.Bold = $true; $r.Font.Size = 8.5; $r.Borders.LineStyle = 1; $r.Borders.Color = (Hex2Rgb 'BFBFBF')
        [void]$wb.Names.Add("CACHE_$($cn[1])_IND", "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
        $r = RangoMapa ($c0 + 10) $f0 ($c0 + 13) $f0; $r.Merge(); $r.HorizontalAlignment = -4152
        $r.Font.Size = 8; $r.Font.Color = (Hex2Rgb '595959'); $r.ShrinkToFit = $true
        [void]$wb.Names.Add("CACHE_$($cn[1])_CTA", "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
        $bb = (RangoMapa $c0 $f0 ($c0 + 13) $f0).Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '7F6000')
        for ($k = 0; $k -lt 12; $k++) { (Celda ($c0 + $k) ($f0 + 1)).Value2 = $titulosCache[$k] }
        $r = RangoMapa ($c0 + 12) ($f0 + 1) ($c0 + 13) ($f0 + 1); $r.Merge(); if ($nl -gt 1) { $r.Value2 = 'Last use' }
        $cab = RangoMapa $c0 ($f0 + 1) ($c0 + 13) ($f0 + 1)
        $cab.Font.Bold = $true; $cab.Font.Size = 8; $cab.HorizontalAlignment = -4108
        $cab.Interior.Color = (Hex2Rgb '7F6000'); $cab.Font.Color = (Hex2Rgb 'FFFFFF')
        $lin = RangoMapa $c0 ($f0 + 2) ($c0 + 11) ($f0 + 1 + $nl)
        $lin.Font.Name = 'Consolas'; $lin.Font.Size = 9; $lin.HorizontalAlignment = -4108
        $lin.Interior.Color = (Hex2Rgb 'FFFFFF'); $lin.Borders.LineStyle = 1; $lin.Borders.Color = (Hex2Rgb 'E6C35C')
        Ocultar-AvisoTexto $ws $lin.Address()
        [void]$wb.Names.Add("CACHE_$($cn[1])_LIN", "='Simulador'!" + $lin.Address(), $false)
        for ($q = 0; $q -lt $nl; $q++) {
            $u = RangoMapa ($c0 + 12) ($f0 + 2 + $q) ($c0 + 13) ($f0 + 2 + $q); $u.Merge()
            $u.Font.Name = 'Consolas'; $u.Font.Size = 8; $u.Font.Color = (Hex2Rgb '7F7F7F'); $u.HorizontalAlignment = -4108
        }
        $r = RangoMapa $c0 ($f0 + 2 + $nl) ($c0 + 13) ($f0 + 2 + $nl); $r.Merge()
        $r.Font.Name = 'Consolas'; $r.Font.Size = 8; $r.ShrinkToFit = $true
        [void]$wb.Names.Add("CACHE_$($cn[1])_NOTA", "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    }
    $p = $pc['CELDAS_L2']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 ($f0 + 7) ($c0 + 13) ($f0 + 7); $r.Merge(); $r.Font.Size = 8; $r.ShrinkToFit = $true
    [void]$wb.Names.Add('CACHE_RAM', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    $r = RangoMapa $c0 ($f0 + 8) ($c0 + 13) ($f0 + 9); $r.Merge(); $r.WrapText = $true; $r.VerticalAlignment = -4160
    $r.Value2 = 'HIT green · MISS red · «-» level not used · V valid · Tag = PA \ 8 · LRU 1 = most recent, 4 = next victim · a line travels RAM → L2 → L1 (8 B) · write-through, no write-allocate · I/O frame E0h–FFh not cached'
    $r.Font.Size = 7.5; $r.Font.Italic = $true; $r.Font.Color = (Hex2Rgb '595959')

    # --- recorridos de la caché (T56), bajo L2: los cuatro últimos sucesos
    #     (accesos e invalidaciones, el más reciente arriba: CACHE_RUTA) y el
    #     detalle del último acceso (CACHE_RUTA_DETALLE). ModCache los pinta ---
    $p = $pc['CELDAS_CACHE_RUTA']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 13) $f0; $r.Merge(); $r.Value2 = 'Cache path · each access as it really happened (newest first)'
    $r.Font.Size = 9.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '7F6000'); $r.ShrinkToFit = $true
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '7F6000')
    for ($k = 1; $k -le 4; $k++) {
        $m = RangoMapa $c0 ($f0 + $k) ($c0 + 13) ($f0 + $k); $m.Merge()
        $m.Font.Name = 'Consolas'; $m.Font.Size = 8; $m.ShrinkToFit = $true
        $m.Interior.Color = (Hex2Rgb 'FFFFFF'); $m.Borders.Item(9).LineStyle = 1; $m.Borders.Item(9).Color = (Hex2Rgb 'E6C35C')
        if ($k -gt 1) { $m.Font.Color = (Hex2Rgb '595959') } else { $m.Font.Bold = $true }
    }
    [void]$wb.Names.Add('CACHE_RUTA', "='Simulador'!" + (RangoMapa $c0 ($f0 + 1) ($c0 + 13) ($f0 + 4)).Address(), $false)
    $r = RangoMapa $c0 ($f0 + 5) ($c0 + 13) ($f0 + 5); $r.Merge()
    $r.Font.Size = 8; $r.Font.Italic = $true; $r.Font.Color = (Hex2Rgb '7F6000'); $r.ShrinkToFit = $true
    [void]$wb.Names.Add('CACHE_RUTA_DETALLE', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)

    # --- área de swap, en el disco: 16 páginas × 32 B, dos filas por página ---
    #   columna c0 = dirección virtual de la fila, c0+1..c0+16 = bytes,
    #   c0+17 = página y marco de RAM (dos celdas combinadas por página).
    #   Las páginas 0-7 (000h-0FFh) y 8-15 (100h-1FFh, A8 = 1) llevan tinte distinto.
    $p = $pc['CELDAS_SWAP']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 17) $f0; $r.Merge(); $r.Value2 = 'Swap area (disk) · 16 pages × 32 B · virtual 000h–1FFh'
    $r.Font.Size = 10.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '1F3864')
    (Celda $c0 ($f0 + 1)).Value2 = 'VA'
    for ($k = 0; $k -lt 16; $k++) { (Celda ($c0 + 1 + $k) ($f0 + 1)).Value2 = ('{0:X}' -f $k) }
    (Celda ($c0 + 17) ($f0 + 1)).Value2 = 'RAM'
    for ($k = 0; $k -lt 32; $k++) { (Celda $c0 ($f0 + 2 + $k)).Value2 = "'" + ('{0:X3}' -f ($k * 16)) }
    $cab = RangoMapa $c0 ($f0 + 1) ($c0 + 17) ($f0 + 1)
    $cab.Font.Bold = $true; $cab.HorizontalAlignment = -4108; $cab.Font.Size = 8.5
    $cab.Interior.Color = (Hex2Rgb '44546A'); $cab.Font.Color = (Hex2Rgb 'FFFFFF')
    $rot = RangoMapa $c0 ($f0 + 2) $c0 ($f0 + 33)
    $rot.Font.Name = 'Consolas'; $rot.Font.Size = 8; $rot.Font.Bold = $true; $rot.HorizontalAlignment = -4108
    $rot.Interior.Color = (Hex2Rgb '44546A'); $rot.Font.Color = (Hex2Rgb 'FFFFFF')
    Ocultar-AvisoTexto $ws $rot.Address()
    $g = RangoMapa ($c0 + 1) ($f0 + 2) ($c0 + 16) ($f0 + 33)
    $g.Font.Name = 'Consolas'; $g.Font.Size = 9; $g.HorizontalAlignment = -4108
    $g.Borders.LineStyle = 1; $g.Borders.Color = (Hex2Rgb 'D9D9D9')
    (RangoMapa ($c0 + 1) ($f0 + 2) ($c0 + 16) ($f0 + 17)).Interior.Color = (Hex2Rgb 'F4F8FD')
    (RangoMapa ($c0 + 1) ($f0 + 18) ($c0 + 16) ($f0 + 33)).Interior.Color = (Hex2Rgb 'F3F9F0')
    $res = RangoMapa ($c0 + 17) ($f0 + 2) ($c0 + 17) ($f0 + 33)
    for ($q = 0; $q -lt 16; $q++) {
        $m = RangoMapa ($c0 + 17) ($f0 + 2 + 2 * $q) ($c0 + 17) ($f0 + 3 + 2 * $q); $m.Merge()
        $m.WrapText = $true; $m.HorizontalAlignment = -4108; $m.VerticalAlignment = -4108
        $m.Font.Size = 7.5; $m.Font.Bold = $true; $m.Font.Color = (Hex2Rgb '404040')
        # borde entre páginas; más grueso entre la 7 y la 8 (000h-0FFh / 100h-1FFh)
        $bb = (RangoMapa $c0 ($f0 + 3 + 2 * $q) ($c0 + 17) ($f0 + 3 + 2 * $q)).Borders.Item(9)
        $bb.LineStyle = 1; $bb.Color = (Hex2Rgb '7F8FA6'); $bb.Weight = $(if ($q -eq 7) { -4138 } else { 2 })
    }
    [void]$wb.Names.Add('SWAP_GRID', "='Simulador'!" + $g.Address(), $false)
    [void]$wb.Names.Add('SWAP_RES', "='Simulador'!" + $res.Address(), $false)

    # --- tabla de marcos (T18), en la zona de la MMU: una fila por página ---
    #   columnas: 0 VPN | 1-2 VA | 3 P | 4 PFN | 5 D | 6 R | 7-8 FIFO | 9-11 LRU
    #   (TABLA_FILAS, 16 filas × 12 columnas; los valores los pinta ModVirtual)
    $p = $pc['CELDAS_TABLA']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 11) $f0; $r.Merge(); $r.Value2 = 'Frame table · 16 pages'
    $r.Font.Size = 10.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '1F6377')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '1F6377')
    $colsTabla = @(@(0, 0, 'VPN'), @(1, 2, 'VA'), @(3, 3, 'P'), @(4, 4, 'PFN'), @(5, 5, 'D'), @(6, 6, 'R'), @(7, 8, 'FIFO'), @(9, 11, 'LRU'))
    foreach ($ct in $colsTabla) {
        $h = RangoMapa ($c0 + $ct[0]) ($f0 + 1) ($c0 + $ct[1]) ($f0 + 1); if ($ct[1] -gt $ct[0]) { $h.Merge() }; $h.Value2 = $ct[2]
        for ($q = 0; $q -lt 16; $q++) {
            $cl = RangoMapa ($c0 + $ct[0]) ($f0 + 2 + $q) ($c0 + $ct[1]) ($f0 + 2 + $q); if ($ct[1] -gt $ct[0]) { $cl.Merge() }
        }
    }
    $cab = RangoMapa $c0 ($f0 + 1) ($c0 + 11) ($f0 + 1)
    $cab.Font.Bold = $true; $cab.Font.Size = 8.5; $cab.HorizontalAlignment = -4108
    $cab.Interior.Color = (Hex2Rgb '1F6377'); $cab.Font.Color = (Hex2Rgb 'FFFFFF')
    $tf = RangoMapa $c0 ($f0 + 2) ($c0 + 11) ($f0 + 17)
    $tf.Font.Name = 'Consolas'; $tf.Font.Size = 9; $tf.HorizontalAlignment = -4108
    $tf.Interior.Color = (Hex2Rgb 'FFFFFF'); $tf.Borders.LineStyle = 1; $tf.Borders.Color = (Hex2Rgb 'C9D8DD')
    for ($q = 0; $q -lt 16; $q++) {
        (Celda $c0 ($f0 + 2 + $q)).Value2 = [double]$q
        (Celda ($c0 + 1) ($f0 + 2 + $q)).Value2 = "'" + ('{0:X3}h' -f ($q * 32))
    }
    $bb = (RangoMapa $c0 ($f0 + 9) ($c0 + 11) ($f0 + 9)).Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '1F6377')
    $nt = RangoMapa $c0 ($f0 + 18) ($c0 + 11) ($f0 + 18); $nt.Merge()
    $nt.Value2 = 'P presente · D modificada · R referenciada · FIFO orden de carga · LRU último uso (ciclo T)'
    $nt.Font.Size = 7.5; $nt.Font.Italic = $true; $nt.Font.Color = (Hex2Rgb '595959'); $nt.ShrinkToFit = $true
    [void]$wb.Names.Add('TABLA_FILAS', "='Simulador'!" + $tf.Address(), $false)

    # --- MMU (T19), bajo la tabla de marcos: la traducción del último acceso ---
    #   fila 0 título y cuenta (MMU_CUENTA) | 1 cabecera | 2-3 VA, VPN, offset,
    #   PFN y PA en hexadecimal y en binario (MMU_CAMPOS, 2 × 12; cada campo
    #   ocupa las columnas 0-2, 3-4, 5-6, 7-8 y 9-11) | 4 cálculo (MMU_CALC) |
    #   5 aviso (MMU_AVISO). Los valores y colores los pinta ModVirtual
    $p = $pc['CELDAS_MMU']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 6) $f0; $r.Merge(); $r.Value2 = 'MMU · VA → PA'
    $r.Font.Size = 10.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '1F6377')
    $r = RangoMapa ($c0 + 7) $f0 ($c0 + 11) $f0; $r.Merge(); $r.HorizontalAlignment = -4152
    $r.Font.Size = 8; $r.Font.Color = (Hex2Rgb '595959'); $r.ShrinkToFit = $true
    [void]$wb.Names.Add('MMU_CUENTA', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    $bb = (RangoMapa $c0 $f0 ($c0 + 11) $f0).Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '1F6377')
    foreach ($cm in @(@(0, 2, 'VA'), @(3, 4, 'VPN'), @(5, 6, 'offset'), @(7, 8, 'PFN'), @(9, 11, 'PA'))) {
        for ($q = 1; $q -le 3; $q++) { [void](RangoMapa ($c0 + $cm[0]) ($f0 + $q) ($c0 + $cm[1]) ($f0 + $q)).Merge() }
        (Celda ($c0 + $cm[0]) ($f0 + 1)).Value2 = $cm[2]
    }
    $cab = RangoMapa $c0 ($f0 + 1) ($c0 + 11) ($f0 + 1)
    $cab.Font.Bold = $true; $cab.Font.Size = 8.5; $cab.HorizontalAlignment = -4108
    $cab.Interior.Color = (Hex2Rgb '1F6377'); $cab.Font.Color = (Hex2Rgb 'FFFFFF')
    $mc = RangoMapa $c0 ($f0 + 2) ($c0 + 11) ($f0 + 3)
    $mc.Font.Name = 'Consolas'; $mc.HorizontalAlignment = -4108; $mc.Interior.Color = (Hex2Rgb 'FFFFFF')
    $mc.Borders.LineStyle = 1; $mc.Borders.Color = (Hex2Rgb 'C9D8DD')
    $r = RangoMapa $c0 ($f0 + 2) ($c0 + 11) ($f0 + 2); $r.Font.Size = 10; $r.Font.Bold = $true
    (RangoMapa $c0 ($f0 + 3) ($c0 + 11) ($f0 + 3)).Font.Size = 8
    Ocultar-AvisoTexto $ws $mc.Address()
    [void]$wb.Names.Add('MMU_CAMPOS', "='Simulador'!" + $mc.Address(), $false)
    foreach ($fi in @(@(4, 'MMU_CALC'), @(5, 'MMU_AVISO'))) {
        $r = RangoMapa $c0 ($f0 + $fi[0]) ($c0 + 11) ($f0 + $fi[0]); $r.Merge(); $r.Font.Size = 8; $r.ShrinkToFit = $true
        [void]$wb.Names.Add($fi[1], "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    }

    # --- fallos de página (T20), bajo el panel MMU: la política de reemplazo
    #     (MMU_POLITICA, FIFO, LRU o Clock, EF-23) y la cuenta de expulsiones y
    #     write-back, con la manecilla del Reloj
    #     (MMU_REEMPLAZOS, la pinta ModVirtual) ---
    $p = $pc['CELDAS_POLITICA']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 1) $f0; $r.Merge(); $r.Value2 = 'Policy'; $r.Font.Bold = $true; $r.Font.Size = 8.5
    $r = RangoMapa ($c0 + 2) $f0 ($c0 + 3) $f0; $r.Merge()
    $r.Font.Name = 'Consolas'; $r.Font.Bold = $true; $r.HorizontalAlignment = -4108
    $r.Interior.Color = (Hex2Rgb 'FFF2CC'); $r.Borders.LineStyle = 1; $r.Borders.Color = (Hex2Rgb 'BF8F00')
    $vp = $r.Validation; $vp.Delete(); $vp.Add(3, 1, 1, 'FIFO,LRU,Clock')
    Set-Valor $r.Cells(1, 1) 'FIFO'
    [void]$wb.Names.Add('MMU_POLITICA', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    $r = RangoMapa ($c0 + 4) $f0 ($c0 + $p.cols - 1) $f0; $r.Merge()
    $r.Font.Size = 8; $r.Font.Color = (Hex2Rgb '595959'); $r.ShrinkToFit = $true
    [void]$wb.Names.Add('MMU_REEMPLAZOS', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)

    # --- recorrido de un byte (T55), bajo el disco: la tecla que lee IN,
    #     etapa por etapa, hasta el swap. Columnas: 0 # | 1-7 etapa | 8-13
    #     dónde | 14-15 byte | 16-17 estado (RASTRO_ETAPAS, 8 filas); debajo,
    #     quién lo tiene, RAM frente a swap y el último paso. ModRecorrido
    #     pinta los valores ---
    $p = $pc['CELDAS_RASTRO']; $c0 = $p.col; $f0 = $p.fila
    $r = RangoMapa $c0 $f0 ($c0 + 11) $f0; $r.Merge(); $r.Value2 = 'Byte trace · the key read by IN'
    $r.Font.Bold = $true; $r.Font.Size = 10.5; $r.Font.Color = (Hex2Rgb '1F3864')
    $r = RangoMapa ($c0 + 12) $f0 ($c0 + 17) $f0; $r.Merge()
    $r.Font.Name = 'Consolas'; $r.Font.Bold = $true; $r.HorizontalAlignment = -4108
    $r.Interior.Color = (Hex2Rgb 'FFFFFF'); $r.Borders.LineStyle = 1; $r.Borders.Color = (Hex2Rgb 'B8C4D9')
    [void]$wb.Names.Add('RASTRO_BYTE', "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    $bb = (RangoMapa $c0 $f0 ($c0 + 17) $f0).Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb '1F3864')
    $columnasRastro = @(@(0, 0, '#'), @(1, 7, 'Stage'), @(8, 13, 'Where'), @(14, 15, 'Byte'), @(16, 17, 'State'))
    $etapasRastro = @('Keyboard queue (E0h–E7h)', 'IN: En_KBD → data bus → MDR', 'CPU register', 'STORE: MDR → MMU (VA → PA)',
        'L1D write-through → RAM cell', 'Dirty page (D = 1), swap still old', 'Dirty page evicted → write-back', 'Page-in again → read back')
    for ($k = 1; $k -le 9; $k++) {
        foreach ($cc in $columnasRastro) {
            $m = RangoMapa ($c0 + $cc[0]) ($f0 + $k) ($c0 + $cc[1]) ($f0 + $k)
            if ($cc[1] -gt $cc[0]) { $m.Merge() }
            if ($k -eq 1) { $m.Value2 = $cc[2] }
            elseif ($cc[0] -eq 0) { $m.Value2 = [double]($k - 1) }
            elseif ($cc[0] -eq 1) { $m.Value2 = $etapasRastro[$k - 2] }
            if ($cc[0] -ne 1) { $m.HorizontalAlignment = -4108 }
        }
    }
    $h = RangoMapa $c0 ($f0 + 1) ($c0 + 17) ($f0 + 1); $h.Font.Bold = $true; $h.Font.Size = 8.5; $h.Interior.Color = (Hex2Rgb '1F3864'); $h.Font.Color = (Hex2Rgb 'FFFFFF')
    $g = RangoMapa $c0 ($f0 + 2) ($c0 + 17) ($f0 + 9)
    $g.Font.Size = 8.5; $g.ShrinkToFit = $true; $g.Interior.Color = (Hex2Rgb 'FFFFFF'); $g.Font.Color = (Hex2Rgb '7F7F7F')
    $g.Borders.Item(12).LineStyle = 1; $g.Borders.Item(12).Color = (Hex2Rgb 'D9D9D9')
    (RangoMapa ($c0 + 14) ($f0 + 2) ($c0 + 15) ($f0 + 9)).Font.Name = 'Consolas'
    [void]$wb.Names.Add('RASTRO_ETAPAS', "='Simulador'!" + $g.Address(), $false)
    foreach ($fi in @(@(10, 'Held by', 'RASTRO_DUENOS'), @(11, 'RAM / swap', 'RASTRO_COMPARA'), @(12, 'Now', 'RASTRO_AHORA'))) {
        $r = RangoMapa $c0 ($f0 + $fi[0]) ($c0 + 2) ($f0 + $fi[0]); $r.Merge(); $r.Value2 = $fi[1]; $r.Font.Bold = $true; $r.Font.Size = 8.5
        $r = RangoMapa ($c0 + 3) ($f0 + $fi[0]) ($c0 + 17) ($f0 + $fi[0]); $r.Merge(); $r.Font.Size = 8.5; $r.ShrinkToFit = $true
        [void]$wb.Names.Add($fi[2], "='Simulador'!" + $r.Cells(1, 1).Address(), $false)
    }
    (Celda ($c0 + 3) ($f0 + 11)).Font.Name = 'Consolas'
    $r = RangoMapa $c0 ($f0 + 13) ($c0 + 17) ($f0 + 13); $r.Merge()
    $r.Value2 = 'STORE changes RAM only: the swap keeps the old byte until the dirty page is evicted (or RESET/Power write it back)'
    $r.Font.Size = 7.5; $r.Font.Italic = $true; $r.Font.Color = (Hex2Rgb '595959'); $r.ShrinkToFit = $true

    # --- log de micro-operaciones, junto a la CPU (fórmulas sobre la hoja
    #     Log: lo más reciente arriba) ---
    $p = $pc['CELDAS_LOG']; $c0 = $p.col; $f0 = $p.fila
    # título corto (T33): el largo se cortaba con el zoom de la demo
    $r = RangoMapa $c0 $f0 ($c0 + $p.cols - 1) $f0; $r.Merge(); $r.Value2 = 'Log de micro-operaciones · lo último arriba · todo en la hoja Log'
    $r.Font.Bold = $true; $r.Font.Size = 10.5; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb '1F3864')
    for ($k = 1; $k -le $p.filas - 1; $k++) {
        $m = RangoMapa $c0 ($f0 + $k) ($c0 + $p.cols - 1) ($f0 + $k); $m.Merge()
        $m.Formula = ('=IF(COUNTA(Log!$A:$A)-{0}>1,INDEX(Log!$S:$S,COUNTA(Log!$A:$A)-{0}),"")' -f ($k - 1))
        $m.Font.Name = 'Consolas'; $m.Font.Size = 8.5
        if ($k -eq 1) { $m.Font.Bold = $true; $m.Interior.Color = (Hex2Rgb 'FFF2CC') }
        else { $m.Font.Color = (Hex2Rgb '404040') }
    }

    # =============================================================
    #  MANDOS (arriba a la izquierda, sobre el editor; se desplazan con la
    #  hoja como todo lo demás)
    # =============================================================
    $y0 = [double]$ws.Rows($FILA_MANDOS).Top
    [void](Nueva-Etiqueta $ws 'LBL_TITULO' 4 ($y0 + 2) 228 22 'Simulador de CPU · 8 bits' 14 $true '1F3864' 1)
    [void](Nueva-Etiqueta $ws 'LBL_SUBTITULO' 4 ($y0 + 22) 228 21 'Von Neumann · ISA x86 simplificada · ciclo Fetch → Decode → Execute → Store' 7 $false '595959' 1 $true 1)
    # banda de identidad (T31): el logo entero, sin recortar ni deformar,
    # sobre su propio fondo, y el nombre, los integrantes y el proyecto
    $lg0 = $Cabecera.logo
    $logo = $ws.Shapes.AddPicture((Join-Path $RaizProyecto $lg0.archivo), 0, -1, $lg0.x, $lg0.y, $lg0.lado, $lg0.lado)
    $logo.Name = $lg0.n
    $logo.LockAspectRatio = -1
    $logo.AlternativeText = 'Logo de «En mi compu sí le daba»: un chip de 8 × 8 celdas con una marca de verificación verde'
    foreach ($e in $Cabecera.textos) {
        [void](Nueva-Etiqueta $ws $e.n $e.x $e.y $e.w $e.h $e.t $e.size $e.bold $e.color 1 $false 3)
    }
    $bx = 4
    $botones = @(
        @('BTN_LOAD', 'LOAD', 'Btn_Load', '1F3864', 44),
        @('BTN_STEP', 'STEP', 'Btn_Step', '2E75B6', 40),
        @('BTN_INSTR', 'STEP INSTR', 'Btn_StepInstr', '2E75B6', 62),
        @('BTN_RUN', 'RUN ▶', 'Btn_Run', '548235', 44),
        @('BTN_PAUSE', 'PAUSE ‖', 'Btn_Pause', 'BF8F00', 54),
        @('BTN_RESET', '↺ RESET', 'Btn_Reset', 'C00000', 56)
    )
    foreach ($b in $botones) {
        $sh = Nuevo-Boton $ws $b[0] $bx ($y0 + 44) $b[4] 22 $b[1] $b[2] $b[3]
        $sh.TextFrame2.TextRange.Font.Size = 8.5
        $bx += $b[4] + 4
    }
    # Power (T53), junto al título: verde encendido, gris apagado; el libro
    # se abre encendido y ModInterfaz (PowerPintar) lo repinta al cambiar
    $sh = Nuevo-Boton $ws 'BTN_POWER' 240 ($y0 + 6) 86 30 'Power: ON' 'Btn_Power' '548235'
    $sh.TextFrame2.TextRange.Font.Size = 10
    [void](Nueva-Etiqueta $ws 'LBL_VELOC' 4 ($y0 + 68) 86 16 'Velocidad 10/10' 8.5 $true '1F3864' 1)
    $sb = $ws.Shapes.AddFormControl(8, 92, ($y0 + 70), 110, 14)        # xlScrollBar
    $sb.Name = 'CTL_VELOC'
    $sb.ControlFormat.Min = 1; $sb.ControlFormat.Max = 10
    $sb.ControlFormat.SmallChange = 1; $sb.ControlFormat.LargeChange = 1
    $sb.ControlFormat.LinkedCell = "'_CPU'!`$B`$23"
    $sb.OnAction = 'Btn_Velocidad'
    $cb = $ws.Shapes.AddFormControl(1, 210, ($y0 + 66), 116, 18)        # xlCheckBox
    $cb.Name = 'CTL_ANIMAR'
    $cb.ControlFormat.LinkedCell = "'_CPU'!`$B`$24"
    $cb.OLEFormat.Object.Caption = 'Animar datos'
    $kpi = Nueva-Etiqueta $ws 'LBL_CONTADOR' 4 ($y0 + 90) 322 17 'Instrucciones: 0    Ciclos T: 0' 10 $true '1F3864' 1
    $kpi.Fill.Visible = -1; $kpi.Fill.ForeColor.RGB = (Hex2Rgb 'E3EAF6'); $kpi.TextFrame2.MarginLeft = 6; $kpi.TextFrame2.VerticalAnchor = 3
    # vistas del mapa (ModVista) y seguimiento de la acción
    # (#145: con Demo son seis; un poco más estrechos para que «Seguir la
    # acción» siga cabiendo en la fila)
    $bx = 4
    foreach ($v in @($Vistas) + @($VistaDemo)) {
        $ancho = 10 + 5.5 * $v.t.Length
        $sh = Nuevo-Boton $ws ('BTN_' + $v.n) $bx ($y0 + 110) $ancho 16 $v.t $v.macro '44546A'
        $sh.TextFrame2.TextRange.Font.Size = 8
        $bx += $ancho + 4
    }
    $cs = $ws.Shapes.AddFormControl(1, $bx + 2, ($y0 + 108), 326 - $bx - 2, 18)   # xlCheckBox
    $cs.Name = 'CTL_SEGUIR'
    $cs.OLEFormat.Object.Caption = 'Seguir la acción'

    # =============================================================
    #  MAPA (orden = capas: lo último queda encima)
    # =============================================================
    # --- zonas: contorno y título (el fondo es relleno de celdas) ---
    foreach ($z in $Zonas) {
        $grosor = if ($z.grosor) { [double]$z.grosor } else { 1 }
        [void](Nueva-Caja $ws $z.n (PX $z.x) (PY $z.y) (PL $z.w) (PL $z.h) '' $z.line $grosor)
        $tx = if ($z.tx) { $z.tx } else { $z.x }
        if ($z.titulo) { [void](Nueva-Etiqueta $ws ("TIT_" + $z.n) (PX $tx) (PY ($z.y - 17)) 300 14 $z.titulo (10.5 * $FS) $true $z.tc 1) }
    }
    # --- unidades de la CPU ---
    foreach ($p in $Paneles) {
        [void](Nueva-Caja $ws $p.n (PX $p.x) (PY $p.y) (PL $p.w) (PL $p.h) $p.fill $p.line 1)
        if ($p.titulo) { [void](Nueva-Etiqueta $ws ("TIT_" + $p.n) (PX $p.x) (PY ($p.y - 17)) 240 14 $p.titulo (10.5 * $FS) $true $p.tc 1) }
    }
    # --- mandos de la vista Demo (#145), sobre la Unidad de Control ---
    foreach ($b in $VistaDemo.botones) {
        $sh = Nuevo-Boton $ws $b.n (PX $b.x) (PY $VistaDemo.botonesY) (PL $b.w) (PL $VistaDemo.botonesH) $b.t $b.macro $b.color
        $sh.TextFrame2.TextRange.Font.Size = 8
    }

    # --- regiones reservadas: recuadro discontinuo con su bloque y su tarea ---
    foreach ($r in $Reservas) {
        $sh = Nueva-Caja $ws $r.n (PX $r.x) (PY $r.y) (PL $r.w) (PL $r.h) 'FFFFFF' $PAL.RES_LINE 0.75 5
        $sh.Line.DashStyle = 4
        $sh.Fill.Transparency = 0.35
        Set-Texto $sh $r.t (8 * $FS) $false $PAL.RES_TXT 2 $true 3
        $sh.TextFrame2.TextRange.Font.Italic = -1
    }

    # --- bus externo: carriles con su nombre y la nota de la reserva ---
    foreach ($c in $BusExterno.carriles) {
        $sh = Nueva-Polilinea $ws $c.n @(@($c.x0, $c.y), @($c.x1, $c.y))
        $sh.Line.ForeColor.RGB = (Hex2Rgb $c.color); $sh.Line.Weight = 1; $sh.Line.DashStyle = 4
        $sh.Line.Transparency = 0.25
        if ($c.t) { [void](Nueva-Etiqueta $ws ('LBL_' + $c.n) (PX $c.tx) (PY ($c.y - 12)) (PL 360) (PL 11) $c.t (7.5 * $FS) $true $c.color 1) }
    }
    $nt = $BusExterno.nota
    $sh = Nueva-Etiqueta $ws 'LBL_BUSX_NOTA' (PX $nt.x) (PY $nt.y) (PL $nt.w) (PL 11) $nt.t (7.5 * $FS) $false $PAL.RES_TXT 3
    $sh.TextFrame2.TextRange.Font.Italic = -1
    # etiquetas de valor (T12): en reposo, gris; ModBus las pinta en cada ciclo de bus
    foreach ($tg in $BusExterno.etiquetas) {
        $sh = Nueva-Caja $ws $tg.n (PX $tg.x) (PY $tg.y) (PL $tg.w) (PL $tg.h) 'F2F2F2' $tg.color 0.75 5
        Set-Texto $sh $tg.t (7 * $FS) $true '7F7F7F' 2
    }
    # líneas del bus de control (EF-11): todas en reposo («RD 0»); ModBus
    # enciende la de cada ciclo de bus, CLK y RST
    $lgCtl = $BusExterno.lineaGeo
    foreach ($ln in $BusExterno.lineas) {
        $sh = Nueva-Caja $ws $ln.n (PX $ln.x) (PY $lgCtl.y) (PL $lgCtl.w) (PL $lgCtl.h) 'F2F2F2' $PAL.BUS_CTRL 0.75 5
        Set-Texto $sh ($ln.t + ' 0') (6.5 * $FS) $true '7F7F7F' 2 $false 3 'Consolas'
    }
    # buffers tri-estado (T13): todos en «Z»; ModBus los pinta en cada micro-operación
    foreach ($tb in $Triestado) {
        $anchoTri = if ($tb.w) { $tb.w } else { $TriGeo.w }
        $sh = Nueva-Caja $ws $tb.n (PX $tb.x) (PY $tb.y) (PL $anchoTri) (PL $TriGeo.h) 'F2F2F2' '7F7F7F' 0.5 5
        Set-Texto $sh 'Z' (6.5 * $FS) $true '7F7F7F' 2 $false 3 'Consolas'
    }
    $tn = $TriNota
    [void](Nueva-Etiqueta $ws $tn.n (PX $tn.x) (PY $tn.y) (PL $tn.w) (PL $tn.h) $tn.t (7.5 * $FS) $false '595959' 1 $true 1)

    # --- guías: caminos reservados de los flujos que aún no se animan ---
    foreach ($gd in $Guias) {
        $colorG = switch ($gd.tipo) { 'va' { $PAL.BUS_VA } 'dir' { $PAL.BUS_DIR } 'dat' { $PAL.BUS_DAT } 'ctrl' { $PAL.BUS_CTRL } default { '7F7F7F' } }
        $sh = Nueva-Polilinea $ws $gd.n $gd.pts
        $sh.Line.ForeColor.RGB = (Hex2Rgb $colorG); $sh.Line.Weight = 1.25; $sh.Line.DashStyle = 4
        $sh.Line.EndArrowheadStyle = 3; $sh.Line.EndArrowheadLength = 1; $sh.Line.EndArrowheadWidth = 1
        if ($gd.punta -eq 'ambas') { $sh.Line.BeginArrowheadStyle = 3; $sh.Line.BeginArrowheadLength = 1; $sh.Line.BeginArrowheadWidth = 1 }
    }
    # puntos de enganche: los puntos de conexión que caen sobre un carril
    foreach ($k in $Conexiones.Keys) {
        $pt = $Conexiones[$k]
        $carril = $BusExterno.carriles | Where-Object { $_.y -eq $pt[1] } | Select-Object -First 1
        if (-not $carril) { continue }
        $sh = Nueva-Caja $ws ('DOT_' + $k) ((PX $pt[0]) - 2.5) ((PY $pt[1]) - 2.5) 5 5 $carril.color $carril.color 0.5 9
    }

    # --- panel izquierdo: fases, decodificador, microprograma ---
    foreach ($fz in $Fases) {
        $sh = Nueva-Caja $ws $fz.n (PX $fz.x) (PY $FaseGeo.y) (PL $FaseGeo.w) (PL $FaseGeo.h) $PAL.FASE_OFF '7F7F7F' 0.75 5
        Set-Texto $sh $fz.t (9.5 * $FS) $true '7F7F7F' 2
    }
    $pd = $PanelDecod
    [void](Nueva-Caja $ws $pd.n (PX $pd.x) (PY $pd.y) (PL $pd.w) (PL $pd.h) 'FFF2CC' 'BF8F00' 0.75 5)
    [void](Nueva-Etiqueta $ws 'DECOD_TIT' (PX ($pd.x + 5)) (PY ($pd.y + 2)) (PL 200) 12 'Decoder' (8.5 * $FS) $true '7F6000' 1)
    [void](Nueva-Etiqueta $ws 'DECOD_TXT' (PX ($pd.x + 5)) (PY ($pd.y + 16)) (PL ($pd.w - 10)) (PL 32) '' (8.5 * $FS) $false '7F6000' 1 $true 1)
    $lt = $ListaTitulo
    [void](Nueva-Etiqueta $ws $lt.n (PX $lt.x) (PY $lt.y) (PL $lt.w) (PL $lt.h) 'Microprogram' (10.5 * $FS) $true '1F3864' 1)
    $lm = $ListaMicro
    for ($i = 1; $i -le $lm.n; $i++) {
        $py = $lm.y + ($i - 1) * $lm.sep
        $sh = Nueva-Caja $ws ('MICROP_' + $i.ToString('00')) (PX $lm.x) (PY $py) (PL $lm.w) (PL $lm.h) 'FFFFFF' 'E0E0E0' 0.5 5
        Set-Texto $sh '' (9 * $FS) $false '000000' 1 $false 3 'Consolas'
        $sh.Visible = 0
    }
    $pn = $PanelNarracion
    [void](Nueva-Caja $ws $pn.n (PX $pn.x) (PY $pn.y) (PL $pn.w) (PL $pn.h) $PAL.PANEL_FILL 'BFBFBF' 0.75 5)
    [void](Nueva-Etiqueta $ws 'NARRA_TIT' (PX ($pn.x + 8)) (PY ($pn.y + 3)) (PL 200) 12 'Qué está pasando' (9 * $FS) $true '1F3864' 1)
    [void](Nueva-Etiqueta $ws 'NARRA_TXT' (PX ($pn.x + 8)) (PY ($pn.y + 18)) (PL ($pn.w - 16)) (PL ($pn.h - 24)) '' (11 * $FS) $false '262626' 1 $true 1)

    # --- primitivas de memoria: Read(address) y Write(address, value) ---
    $pr = $PanelPrim
    [void](Nueva-Caja $ws $pr.n (PX $pr.x) (PY $pr.y) (PL $pr.w) (PL $pr.h) 'FFFFFF' $PAL.MEM_LINE 0.75 5)
    [void](Nueva-Etiqueta $ws 'PRIM_TIT' (PX ($pr.x + 6)) (PY ($pr.y + 5)) (PL ($pr.w - 12)) (PL 14) 'Primitivas de memoria' (8.5 * $FS) $true '8C4526' 1)
    [void](Nueva-Etiqueta $ws 'PRIM_TXT' (PX ($pr.x + 6)) (PY ($pr.y + 23)) (PL ($pr.w - 12)) (PL 40) ("Read(address)  →  MemRead" + [char]13 + "Write(address, value)  →  MemWrite") (8 * $FS) $false '404040' 1 $true 1)
    $ult = Nueva-Caja $ws 'PRIM_ULT' (PX ($pr.x + 8)) (PY ($pr.y + 64)) (PL ($pr.w - 16)) (PL ($pr.h - 72)) 'F4F6FA' 'BFBFBF' 0.75 5
    Set-Texto $ult '–' (10 * $FS) $true '1F3864' 2 $false 3 'Consolas'

    # --- ventana de memoria ---
    $mt = $MEM_TABLA
    $x = $mt.x
    foreach ($col in $mt.cols) {
        [void](Nueva-Etiqueta $ws ("MEMW_T" + $col.n) (PX $x) (PY ($mt.y - 14)) (PL $col.w) 11 $col.titulo (8 * $FS) $false '595959' 2)
        for ($i = 1; $i -le $mt.filas; $i++) {
            $fill = if ($i -eq $mt.filaMar) { 'FFF2CC' } else { 'FFFFFF' }
            $sh = Nueva-Caja $ws ("MEMW_" + $col.n + $i) (PX $x) (PY (FilaY $i)) (PL $col.w) (PL $mt.hFila) $fill '000000' 0.75
            Set-Texto $sh '' (9 * $FS) ($i -eq $mt.filaMar) '000000' 2 $false 3 'Consolas'
        }
        $x += $col.w
    }

    # --- registros ---
    foreach ($c in $Cajas) {
        [void](Nueva-Caja $ws ("CAJA_" + $c.n) (PX $c.x) (PY $c.y) (PL $c.w) (PL $c.h) $PAL.CAJA_FILL $PAL.CAJA_LINE 1)
        if ($c.etiqueta) {
            $etw = if ($c.etw) { [double]$c.etw } else { 170 }
            $eta = if ($c.eta) { [int]$c.eta } else { 1 }
            [void](Nueva-Etiqueta $ws ("ETQ_" + $c.n) (PX $c.etx) (PY $c.ety) (PL $etw) (PL 16) $c.etiqueta (9.5 * $FS) $false '000000' $eta)
        }
        if ($c.chip -gt 0) {
            $cw = [double]$c.chip; $chh = [Math]::Min(26.0, ([double]$c.h - 10))
            $cx = [double]$c.x + (([double]$c.w - $cw) / 2); $cy = [double]$c.y + (([double]$c.h - $chh) / 2)
            $chip = Nueva-Caja $ws ("VAL_" + $c.n) (PX $cx) (PY $cy) (PL $cw) (PL $chh) $PAL.VAL_FILL $PAL.VAL_LINE 0.75
            Set-Texto $chip '00h' (9.5 * $FS) $true 'FFFFFF' 2 $false 3 'Consolas'
        }
    }
    $sec = $Cajas | Where-Object { $_.n -eq 'SEC' }
    [void](Nueva-Etiqueta $ws 'SEC_TXT' (PX $sec.x) (PY ($sec.y + 30)) (PL $sec.w) (PL 30) 'READY' (14 * $FS) $true '2F5597' 2)
    $u = $CajaUno
    $sh = Nueva-Caja $ws $u.n (PX $u.x) (PY $u.y) (PL $u.w) (PL $u.h) 'FFFFFF' '000000' 0.75
    Set-Texto $sh '1' (10 * $FS) $true '000000' 2

    # --- flags ---
    $fl = $Flags
    [void](Nueva-Caja $ws ("CAJA_" + $fl.n) (PX $fl.x) (PY $fl.y) (PL $fl.w) (PL $fl.h) 'FFFFFF' '000000' 1)
    [void](Nueva-Etiqueta $ws 'ETQ_FLG' (PX $fl.etx) (PY $fl.ety) (PL 170) (PL 16) $fl.etiqueta (9.5 * $FS) $false '000000' 1)
    for ($i = 0; $i -lt 4; $i++) {
        $cx = $fl.cx0 + $i * ($fl.cw + $fl.gap)
        [void](Nueva-Etiqueta $ws ("CAP_" + $fl.celdas[$i]) (PX $cx) (PY ($fl.cy - 15)) (PL $fl.cw) (PL 13) $fl.celdas[$i] (8 * $FS) $true '404040' 2)
        $sh = Nueva-Caja $ws ("FLAG_" + $fl.celdas[$i]) (PX $cx) (PY $fl.cy) (PL $fl.cw) (PL $fl.ch) 'FFFFFF' '000000' 0.75
        Set-Texto $sh '0' (10 * $FS) $true '000000' 2 $false 3 'Consolas'
    }

    # --- ALU ---
    $a = $Alu
    $pa = PuntosAlu $a
    $ff = $ws.Shapes.BuildFreeform(0, (PX $pa[0][0]), (PY $pa[0][1]))
    for ($i = 1; $i -lt $pa.Count; $i++) { $ff.AddNodes(0, 0, (PX $pa[$i][0]), (PY $pa[$i][1])) }
    $ff.AddNodes(0, 0, (PX $pa[0][0]), (PY $pa[0][1]))
    $alu = $ff.ConvertToShape()
    $alu.Name = 'CAJA_COP'
    $alu.Fill.ForeColor.RGB = (Hex2Rgb $PAL.UAL_FILL); $alu.Line.ForeColor.RGB = (Hex2Rgb '000000'); $alu.Line.Weight = 1
    [void](Nueva-Etiqueta $ws 'ETQ_COP' (PX $a.etx) (PY $a.ety) (PL 120) (PL 16) $a.etiqueta (9.5 * $FS) $false '000000' 1)
    $acx = [double]$a.x + [double]$a.w / 2 - [double]$a.chipW / 2
    $chipAlu = Nueva-Caja $ws 'VAL_COP' (PX $acx) (PY ($a.y + 26)) (PL $a.chipW) (PL $a.chipH) $PAL.VAL_FILL $PAL.VAL_LINE 0.75
    Set-Texto $chipAlu '' (11 * $FS) $true 'FFFFFF' 2

    # --- selectores de operando (multiplexores): la base recibe las entradas ---
    foreach ($m in $Muxes) {
        $ff = $ws.Shapes.BuildFreeform(0, (PX ($m.cx - $m.mediaAbajo)), (PY $m.y1))
        $ff.AddNodes(0, 0, (PX ($m.cx + $m.mediaAbajo)), (PY $m.y1))
        $ff.AddNodes(0, 0, (PX ($m.cx + $m.mediaArriba)), (PY $m.y0))
        $ff.AddNodes(0, 0, (PX ($m.cx - $m.mediaArriba)), (PY $m.y0))
        $ff.AddNodes(0, 0, (PX ($m.cx - $m.mediaAbajo)), (PY $m.y1))
        $mx = $ff.ConvertToShape()
        $mx.Name = 'CAJA_' + $m.n
        $mx.Fill.ForeColor.RGB = (Hex2Rgb 'FFFFFF'); $mx.Line.ForeColor.RGB = (Hex2Rgb '000000'); $mx.Line.Weight = 1
        # el texto va en una etiqueta encima: Excel no centra bien el texto de una forma libre
        $tx = Nueva-Etiqueta $ws ('TXT_' + $m.n) (PX ($m.cx - $m.mediaAbajo)) (PY ($m.y0 + 1)) (PL (2 * $m.mediaAbajo)) (PL ($m.y1 - $m.y0 - 2)) $m.t (7.5 * $FS) $true '404040' 2 $false 3
        $tx.TextFrame2.TextRange.Font.Name = 'Consolas'
    }
    # --- senal Operation del Sequencer a la ALU ---
    $co = $ChipOperacion
    [void](Nueva-Etiqueta $ws 'ETQ_ALUOP' (PX $co.etx) (PY $co.ety) (PL 60) (PL 14) $co.etiqueta (8 * $FS) $false '000000' 1)
    $chipOp = Nueva-Caja $ws $co.n (PX $co.x) (PY $co.y) (PL $co.w) (PL $co.h) 'D9D9D9' 'A6A6A6' 0.75
    Set-Texto $chipOp '–' (8.5 * $FS) $true 'FFFFFF' 2 $false 3 'Consolas'

    # --- etiquetas y abanico de micro-órdenes ---
    foreach ($e in $Etiquetas) {
        [void](Nueva-Etiqueta $ws $e.n (PX $e.x) (PY $e.y) (PL $e.w) (PL $e.h) $e.t ($e.size * $FS) $e.bold $e.color 1 $true 1)
    }
    # --- micro-palabra (T14): panel bajo el Sequencer, todo a 0; ModControl
    # pinta cada bit en cada micro-operación ---
    $sh = Nueva-Polilinea $ws $ControlFlecha.n $ControlFlecha.pts
    $sh.Line.ForeColor.RGB = (Hex2Rgb '404040'); $sh.Line.Weight = 1
    $sh.Line.EndArrowheadStyle = 3; $sh.Line.EndArrowheadLength = 1; $sh.Line.EndArrowheadWidth = 1
    $pcw = $PanelControl
    $sh = Nueva-Caja $ws $pcw.n (PX $pcw.x) (PY $pcw.y) (PL $pcw.w) (PL $pcw.h) 'FFFFFF' $PAL.BUS_CTRL 0.75 5
    # esquinas casi rectas (radio de unos 4 pt): con el redondeo por defecto,
    # de unos 23 pt, el título y la leyenda pisaban el borde
    $sh.Adjustments.Item(1) = 0.03
    $cwBits = $ControlBits
    for ($k = 0; $k -lt $ControlNombres.Count; $k++) {
        $bx = $cwBits.x + ($k % $cwBits.porFila) * ($cwBits.w + $cwBits.sepX)
        $by = $cwBits.y + [Math]::Floor($k / $cwBits.porFila) * ($cwBits.h + $cwBits.sepY)
        $sh = Nueva-Caja $ws ('CW_' + $ControlNombres[$k]) (PX $bx) (PY $by) (PL $cwBits.w) (PL $cwBits.h) 'F2F2F2' 'BFBFBF' 0.5 5
        Set-Texto $sh ($ControlNombres[$k] + "`n0") (6 * $FS) $false '808080' 2 $false 3 'Consolas'
    }
    foreach ($e in $ControlTextos) {
        [void](Nueva-Etiqueta $ws $e.n (PX $e.x) (PY $e.y) (PL $e.w) (PL $e.h) $e.t ($e.size * $FS) $e.bold $e.color 1 $false 3)
    }
    # --- lámpara FAULT (EF-24): apagada; ModSecuenciador la enciende en rojo
    # con la causa y la dirección ---
    $lf = $LamparaFault
    $sh = Nueva-Caja $ws $lf.n (PX $lf.x) (PY $lf.y) (PL $lf.w) (PL $lf.h) 'F2F2F2' 'BFBFBF' 1 5
    $sh.Adjustments.Item(1) = 0.08
    # las líneas, separadas con CR (párrafos), como las repinta el VBA; el
    # título son los 5 caracteres de «FAULT»
    Set-Texto $sh "FAULT`rnone" (7 * $FS) $false '595959' 2 $true 3
    $sh.TextFrame2.TextRange.Characters(1, 5).Font.Bold = -1
    $sh.TextFrame2.TextRange.Characters(1, 5).Font.Size = 9 * $FS

    # --- ARISTAS DEL CABLEADO (encima de todo lo anterior) ---
    $puntas = PuntasReposo
    $hojaA = $wb.Worksheets.Item('_Aristas')
    Set-Valor $hojaA.Range('A1') 'arista'; Set-Valor $hojaA.Range('B1') 'ini'; Set-Valor $hojaA.Range('C1') 'fin'
    Set-Valor $hojaA.Range('D1') 'color'; Set-Valor $hojaA.Range('E1') 'discontinua'
    $fa = 2
    foreach ($e in $Aristas) {
        $sh = Nueva-Polilinea $ws $e.n (PuntosArista $e 1)
        # en reposo, cada bus con el color de su tipo: direcciones, datos o control
        $colorHex = switch ($e.tipo) { 'ctrl' { $PAL.CTRL_OFF } 'dir' { $PAL.BUS_DIR } default { $PAL.BUS_DAT } }
        $sh.Line.ForeColor.RGB = (Hex2Rgb $colorHex)
        $sh.Line.Weight = 3
        $sh.Line.BeginArrowheadLength = 2; $sh.Line.BeginArrowheadWidth = 2
        $sh.Line.EndArrowheadLength = 2; $sh.Line.EndArrowheadWidth = 2
        $sh.Line.BeginArrowheadStyle = $(if ($puntas[$e.n].ini) { 3 } else { 1 })
        $sh.Line.EndArrowheadStyle = $(if ($puntas[$e.n].fin) { 3 } else { 1 })
        $disc = 0
        if ($e.n -eq 'E_FLG_SEC' -or $e.n -eq 'E_OP_ALU') { $sh.Line.DashStyle = 4; $disc = 1 }      # msoLineDash
        Set-Valor $hojaA.Cells($fa, 1) $e.n
        Set-Valor $hojaA.Cells($fa, 2) ([int]$puntas[$e.n].ini)
        Set-Valor $hojaA.Cells($fa, 3) ([int]$puntas[$e.n].fin)
        Set-Valor $hojaA.Cells($fa, 4) ([double](Hex2Rgb $colorHex))
        Set-Valor $hojaA.Cells($fa, 5) ([double]$disc)
        $fa++
    }

    # --- dato viajero (siempre encima) ---
    $dv = Nueva-Caja $ws 'DATO_VIAJERO' 0 0 50 18 'FFC000' '7F6000' 1 5
    Set-Texto $dv '' 9 $true '000000' 2 $false 3 'Consolas'
    $dv.Visible = 0

    # =============================================================
    #  RUTAS (coordenadas finales, para que el dato siga el cable)
    # =============================================================
    $hojaR = $wb.Worksheets.Item('_Rutas')
    Set-Valor $hojaR.Range('A1') 'ruta'; Set-Valor $hojaR.Range('B1') 'aristas'; Set-Valor $hojaR.Range('C1') 'nPuntos'
    $rutas = TodasLasRutas
    $fr = 2
    foreach ($id in $rutas.Keys) {
        $seq = $rutas[$id]
        $partes = @(); $pts = @()
        for ($k = 0; $k -lt $seq.Count - 1; $k++) {
            # por dentro de un selector no hay arista: solo el punto de salida
            if (EsPasoInterno $seq[$k] $seq[$k + 1]) { $pts += , $Nodos[$seq[$k + 1]]; continue }
            $ae = AristaEntre $seq[$k] $seq[$k + 1]
            $partes += ('{0}:{1}' -f $ae.e.n, $ae.dir)
            $pp = PuntosArista $ae.e $ae.dir
            $desde = if ($k -eq 0) { 0 } else { 1 }            # sin repetir el punto de unión
            for ($q = $desde; $q -lt $pp.Count; $q++) { $pts += , $pp[$q] }
        }
        Set-Valor $hojaR.Cells($fr, 1) $id
        Set-Valor $hojaR.Cells($fr, 2) ($partes -join ';')
        Set-Valor $hojaR.Cells($fr, 3) ([double]$pts.Count)
        for ($q = 0; $q -lt $pts.Count; $q++) {
            Set-Valor $hojaR.Cells($fr, (4 + 2 * $q)) ([double](PX $pts[$q][0]))
            Set-Valor $hojaR.Cells($fr, (5 + 2 * $q)) ([double](PY $pts[$q][1]))
        }
        $fr++
    }

    # =============================================================
    #  HOJAS DE ESTADO
    # =============================================================
    $cpu = $wb.Worksheets.Item('_CPU')
    $nombresCpu = @('PC', 'IR_OP', 'IR_ARG', 'MAR', 'MDR', 'AX', 'BX', 'REN1', 'REN2', 'ALU', 'ZF', 'CF', 'SF', 'OF',
        'FASE', 'MICRO', 'NMICRO', 'CICLOS', 'INSTR', 'HALT', 'CORRIENDO', 'PAUSA', 'VELOCIDAD', 'ANIMAR',
        'SALTO', 'PROG_OK', 'LOG_N', 'PC_INSTR', 'ULT_MEM', 'ULT_MEM_T', 'ULT_PC', 'ULT_LINEA', 'SEL', 'CX', 'DX', 'ELEGIDO', 'ENCENDIDO',
        'FALLO', 'FALLO_DIR', 'PC_VUELTA')                # EF-24: la lámpara FAULT
    for ($k = 0; $k -lt $nombresCpu.Count; $k++) {
        Set-Valor $cpu.Cells(($k + 1), 1) $nombresCpu[$k]
        Set-Valor $cpu.Cells(($k + 1), 2) ([double]0)
    }
    Set-Valor $cpu.Range('B15') 'READY'
    Set-Valor $cpu.Range('B23') ([double]10)       # velocidad inicial: el máximo
    $cpu.Range('B24').Value2 = $true               # animación activada
    Set-Valor $cpu.Range('B29') ([double]-1)
    Set-Valor $cpu.Range('B31') ([double]-1)

    $ram = $wb.Worksheets.Item('_RAM')
    $ram.Range('A1:A256').Value2 = 0

    # E/S (T25): registros de los dispositivos; del teclado, B1 cabeza,
    # B2 cola, B3 bytes en la cola y B4 En_KBD; del LCD (T26), B5 cursor y
    # B6 Ld_LCD; del teclado en pantalla (T51), B7 Caps (1 = mayúsculas, al
    # empezar) y B8 Shift
    $hojaES = $wb.Worksheets.Item('_ES')
    $regsES = @('KBD_CABEZA', 'KBD_COLA', 'KBD_N', 'EN_KBD', 'LCD_CURSOR', 'LD_LCD', 'KBD_CAPS', 'KBD_SHIFT')
    for ($k = 0; $k -lt $regsES.Count; $k++) {
        Set-Valor $hojaES.Cells(($k + 1), 1) $regsES[$k]
        Set-Valor $hojaES.Cells(($k + 1), 2) ([double]0)
    }
    Set-Valor $hojaES.Cells(7, 2) ([double]1)

    # caché (T23): filas 1-6 = L1I, L1D y las 4 líneas de L2 (B = V,
    # C = etiqueta, D = último uso, E:L = 8 bytes); 8-10 = aciertos y fallos
    # de cada nivel; 11 = RAM; 12 = reloj y accesos de E/S; 13 = último acceso
    $hojaCache = $wb.Worksheets.Item('_Cache')
    $filasCache = @('L1I', 'L1D', 'L2_0', 'L2_1', 'L2_2', 'L2_3', '', 'L1I', 'L1D', 'L2', 'RAM', 'RELOJ', 'ULTIMO')
    for ($k = 0; $k -lt $filasCache.Count; $k++) {
        if ($filasCache[$k]) { Set-Valor $hojaCache.Cells(($k + 1), 1) $filasCache[$k] }
    }
    $hojaCache.Range('B1:L6').Value2 = 0
    $hojaCache.Range('B8:C12').Value2 = 0
    $hojaCache.Range('B13:F13').Value2 = '-'

    # swap: A = byte de cada dirección virtual (fila VA + 1), C = marco de cada
    # página (fila VPN + 1; -1 = no residente)
    $swp = $wb.Worksheets.Item('_Swap')
    $swp.Range('A1:A512').Value2 = 0
    $swp.Range('C1:C16').Value2 = -1
    # tabla de marcos (T18): D, R, orden FIFO y último uso LRU de cada página
    # (fila VPN + 1); I1 = contador de cargas, I2 = página resaltada (-1)
    $swp.Range('D1:F16').Value2 = 0
    $swp.Range('G1:G16').Value2 = -1
    $swp.Range('I1').Value2 = 0
    $swp.Range('I2').Value2 = -1
    # MMU (T19): I3 = traducciones, I4 = páginas ausentes (P = 0)
    $swp.Range('I3:I4').Value2 = 0
    # fallos de página (T20): I5 = expulsiones, I6 = write-back
    $swp.Range('I5:I6').Value2 = 0
    # Reloj (EF-23): la manecilla, en el marco 0
    $swp.Range('I7').Value2 = 0

    $mic = $wb.Worksheets.Item('_Micro')
    $enc = @('fase', 'codigo', 'texto', 'accion', 'arg1', 'arg2')
    for ($k = 0; $k -lt $enc.Count; $k++) { Set-Valor $mic.Cells(1, ($k + 1)) $enc[$k] }

    # ejemplos
    $ej = $wb.Worksheets.Item('_Ejemplos')
    Set-Valor $ej.Range('A1') 'ejemplo'; Set-Valor $ej.Range('B1') 'linea'; Set-Valor $ej.Range('D1') 'lista'; Set-Valor $ej.Range('E1') 'origen'
    # editor CRUD (EF-19): la pregunta pendiente (G2, H2), los cambios sin
    # guardar del editor (I2) y la copia de fábrica de los ejemplos (K:L
    # líneas, N lista), de donde Restore examples los devuelve
    Set-Valor $ej.Range('G1') 'pendiente'; Set-Valor $ej.Range('H1') 'programa'; Set-Valor $ej.Range('I1') 'cambios'
    Set-Valor $ej.Range('I2') 0
    Set-Valor $ej.Range('K1') 'fabrica'; Set-Valor $ej.Range('L1') 'linea'; Set-Valor $ej.Range('N1') 'ejemplos'
    $fe = 2; $fl2 = 2
    foreach ($nom in $Ejemplos.Keys) {
        Set-Valor $ej.Cells($fl2, 4) $nom; Set-Valor $ej.Cells($fl2, 5) 'example'; Set-Valor $ej.Cells($fl2, 14) $nom; $fl2++
        foreach ($linea in $Ejemplos[$nom]) {
            Set-Valor $ej.Cells($fe, 1) $nom
            Set-Valor $ej.Cells($fe, 2) ("'" + $linea)
            Set-Valor $ej.Cells($fe, 11) $nom
            Set-Valor $ej.Cells($fe, 12) ("'" + $linea)
            $fe++
        }
    }
    # la lista crece con los programas que guarda el usuario (T28)
    [void]$wb.Names.Add('EJEMPLOS_LISTA', "=OFFSET('_Ejemplos'!`$D`$2,0,0,COUNTA('_Ejemplos'!`$D:`$D)-1,1)", $false)
    $val = $ws.Range('EJEMPLO_SEL').MergeArea.Validation
    $val.Delete()
    $val.Add(3, 1, 1, '=EJEMPLOS_LISTA')
    Set-Valor $ws.Range('EJEMPLO_SEL') ([string]@($Ejemplos.Keys)[0])

    # =============================================================
    #  HOJA LOG
    # =============================================================
    $lg = $wb.Worksheets.Item('Log')
    $encLog = @('#', 'Instr', 'Fase', 'Micro', 'Operación', 'Detalle', 'PC', 'IR', 'MAR', 'MDR', 'AX', 'BX', 'CX', 'DX', 'ZF', 'CF', 'SF', 'OF', 'Línea',
                'Control (hex)', 'Control (binario)', 'Vertical')
    for ($k = 0; $k -lt $encLog.Count; $k++) { Set-Valor $lg.Cells(1, ($k + 1)) $encLog[$k] }
    $hl = $lg.Range('A1:V1'); $hl.Font.Bold = $true; $hl.Interior.Color = (Hex2Rgb '1F3864'); $hl.Font.Color = (Hex2Rgb 'FFFFFF')
    $lg.Cells.Font.Name = 'Consolas'; $lg.Cells.Font.Size = 9
    # anchos (caracteres): cada texto cabe en una sola línea, dentro de su banda.
    #   E Operación  52: la más larga, «CMP descarta el resultado: solo quedan los flags» (48)
    #   F Detalle    56: «Op1=PC=0x05 Op2=1 INC -> ALU=0x06 (flags sin cambios)» (53)
    #   I MAR         6: «0x180», direcciones de 9 bits
    #   S Línea     120: «[nnnn] DECODE D5  » + la operación y el detalle de la búsqueda (112; Excel pide 116)
    #   T, U y V: la micro-palabra (T14): «0xA0000000» (10), el binario en
    #   grupos de 4 (39) y la vertical «0x1100» (6)
    $anchoLog = @(6, 6, 9, 6, 52, 56, 5, 7, 6, 5, 5, 5, 5, 5, 4, 4, 4, 4, 120, 12, 42, 8)
    for ($k = 0; $k -lt $anchoLog.Count; $k++) { $lg.Columns($k + 1).ColumnWidth = [double]$anchoLog[$k] }
    $lg.Activate(); $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.FreezePanes = $true
    $xl.ActiveWindow.DisplayGridlines = $false
    # banda en las filas pares. StopIfTrue vale True por defecto en las reglas
    # creadas por COM: cortaría los colores de fase (columna C) en esas filas
    $banda = $lg.Range('A2:V5000').FormatConditions.Add(2, 0, '=AND($A2<>"",MOD(ROW(),2)=0)')
    $banda.Interior.Color = (Hex2Rgb 'F3F5F9')
    $banda.StopIfTrue = $false
    # EF-24: la fila FAULT, en rojo
    foreach ($fz in @(@('FETCH', '2E75B6'), @('DECODE', 'B7791F'), @('EXECUTE', '6B4FA0'), @('STORE', '3F7D32'), @('FAULT', 'C00000'))) {
        $fc = $lg.Range('C2:C5000').FormatConditions.Add(1, 3, ('="' + $fz[0] + '"'))
        $fc.Font.Color = (Hex2Rgb $fz[1]); $fc.Font.Bold = $true
    }
    $lg.Tab.Color = (Hex2Rgb '7F8FA6')

    # =============================================================
    #  HOJA TEORIA
    # =============================================================
    $te = $wb.Worksheets.Item('Teoria')
    $te.Cells.Font.Name = 'Segoe UI'; $te.Cells.Font.Size = 10
    # Cada línea: texto, tamaño, negrita de toda la línea y, opcional, los
    # nombres que van en negrita (la explicación que les sigue queda normal).
    # La tabla de la ISA va al final: la escribe el VBA desde ISA_INICIO hacia
    # abajo y borra ese bloque, así que nada puede quedar debajo de ella.
    $lineas = @(
        @('Simulador de CPU de 8 bits — guía de referencia', 16, $true),
        @('', 10, $false),
        @('1. Componentes (nombres de la lámina y del enunciado)', 13, $true),
        @('C.P. = PC (Program Counter): dirección de la siguiente instrucción.', 10, $false, @('C.P. = PC (Program Counter)')),
        @('R.I. = IR (Instruction Register): opcode + operando de la instrucción en curso.', 10, $false, @('R.I. = IR (Instruction Register)')),
        @('RDM = MAR (Memory Address Register): dirección de la celda que se lee o escribe.', 10, $false, @('RDM = MAR (Memory Address Register)')),
        @('RIM = MDR (Memory Data Register): dato recién leído de la RAM o por escribir en ella.', 10, $false, @('RIM = MDR (Memory Data Register)')),
        @('Acumulador = AX (Accumulator), BX, CX (Counter) y DX (Data): registros de propósito general de 8 bits.', 10, $false, @('Acumulador = AX (Accumulator), BX, CX (Counter) y DX (Data)')),
        @('REN1 y REN2 = TMP1 y TMP2: registros temporales de entrada de la ALU.', 10, $false, @('REN1 y REN2 = TMP1 y TMP2')),
        @('Operand 1, Operand 2 y Operation: las tres señales del Sequencer a la ALU. Los selectores eligen los operandos (TMP1 o PC; TMP2 o la constante 1) y Operation, la operación (ADD, SUB, INC, DEC, AND, OR, XOR, NOT).', 10, $false, @('Operand 1, Operand 2 y Operation')),
        @('R. Estado = Flags (Status Register): ZF, CF, SF (exigidos por el enunciado) y OF (de las diapositivas).', 10, $false, @('R. Estado = Flags (Status Register)')),
        @('Decodificador = Decoder y Secuenciador = Sequencer: forman la Control Unit; interpretan el opcode y emiten las control signals.', 10, $false, @('Decodificador = Decoder y Secuenciador = Sequencer')),
        @('Internal data bus: conecta PC, IR, AX, BX, CX, DX, MDR, ALU y TMP1/TMP2 (como en los diagramas del 8085/8086).', 10, $false, @('Internal data bus')),
        @('', 10, $false),
        @('2. Ciclo de instrucción (una micro-operación por ciclo de reloj)', 13, $true),
        @('FETCH:   F1 MAR ← PC   ·   F2 MDR ← M[MAR]   ·   F3 IR ← MDR   ·   F4 ALU: INC con Operand 1 = PC y Operand 2 = 1 (sin flags)   ·   F5 PC ← ALU', 10, $false, @('FETCH')),
        @('DECODE:  D1 el Decoder interpreta el opcode. Si la instrucción ocupa 2 bytes prepara el operando: D2 MAR ← PC · D3 MDR ← M[MAR] · D4 IR.op ← MDR · D5–D6 PC + 1 en la ALU', 10, $false, @('DECODE')),
        @('EXECUTE: la ALU opera y actualiza los flags, se accede a memoria (LOAD/STORE) o se evalúa el salto.', 10, $false, @('EXECUTE')),
        @('STORE:   write-back: el resultado va al registro destino (AX, BX, CX o DX) o a la memoria (M[MAR] ← MDR).', 10, $false, @('STORE')),
        @('', 10, $false),
        @('3. Flags (bits del registro de estado)', 13, $true),
        @('ZF (cero): 1 si el resultado es 0.  Ejemplo: 42 − 42 = 0 → ZF = 1.', 10, $false, @('ZF (cero)')),
        @('CF (acarreo): 1 si hay acarreo o préstamo sin signo.  Ejemplo: 200 + 60 = 260 → no cabe en 8 bits → resultado 4, CF = 1.', 10, $false, @('CF (acarreo)')),
        @('SF (signo): copia el bit 7 (MSB) del resultado; 1 = negativo en complemento a 2.  Ejemplo: 5 − 7 = FEh → SF = 1.', 10, $false, @('SF (signo)')),
        @('OF (desbordamiento): 1 si el resultado con signo sale de −128..127.  Ejemplo: 100 + 30 = 130 → se lee como −126 → OF = 1.', 10, $false, @('OF (desbordamiento)')),
        @('Como en x86: INC y DEC no tocan CF; AND/OR/XOR ponen CF = OF = 0; NOT, MOV, LOAD, STORE, IN y OUT no alteran flags.', 10, $false, @('INC y DEC', 'AND/OR/XOR', 'NOT, MOV, LOAD, STORE, IN y OUT')),
        @('', 10, $false),
        @('4. Buses y buffers tri-estado', 13, $true),
        @('Bus interno de datos: dentro de la CPU, une PC, IR, AX, BX, CX, DX, MDR, la ALU y TMP1/TMP2; sus rutas se encienden en naranja.', 10, $false, @('Bus interno de datos')),
        @('Bus externo (franja central del mapa): une la CPU con la MMU, las cachés, la RAM y la E/S. Tiene cuatro carriles:', 10, $false, @('Bus externo')),
        @('   Dirección virtual (MAR → MMU, 9 bits, «VA 080h») · Direcciones (la PA física, «PA 80h», o el puerto, «Port 00h») · Datos (lectura y escritura) · Control (MEM_R, MEM_W, IO_R, IO_W y CLK).', 10, $false, @('Dirección virtual', 'Direcciones', 'Datos', 'Control')),
        @('Solo MEMREAD (F2, D3 y el E2 de LOAD), MEMWRITE (el S1 de STORE), IN y OUT abren un ciclo de bus externo; el resto de micro-operaciones lo deja libre (carril discontinuo, etiqueta en gris).', 10, $false, @('MEMREAD', 'MEMWRITE')),
        @('Buffer tri-estado: cada componente se engancha al bus por uno. Enable = 1 pone su dato en el bus (naranja); Load = 1 carga lo que lleva el bus (Ld, verde); con los dos a 0 queda en alta impedancia (Z, gris).', 10, $false, @('Buffer tri-estado')),
        @('Reglas (lámina 17): cada bus tiene como mucho un emisor, y como mucho una de MEM_R, MEM_W, IO_R e IO_W está activa. Varios Ld a la vez sí valen. Si una se incumple, la CPU se detiene y dice qué señales chocan (por ejemplo, «bus INT: En_AX + En_BX»).', 10, $false, @('Reglas (lámina 17)')),
        @('', 10, $false),
        @('5. Micro-palabra (control word)', 13, $true),
        @('En cada pulso de reloj el Sequencer emite la micro-palabra: las señales que habilitan los caminos de esa micro-operación. Se ve en el panel Control word, bajo el Sequencer, y el Log la guarda en hex (columna T), binario (U) y vertical (V).', 10, $false, @('micro-palabra')),
        @('Horizontal (32 bits, una señal por bit, todas activas en alto): En_PC, Ld_PC, Ld_MAR, MEM_R, MEM_W, Ld_MDR, En_MDR, Ld_IR, Ld_IRop, En_IR, Ld_TMP1, Ld_TMP2, SEL_A, SEL_B, ALU_OP2–0, Ld_ALU, Ld_FLG, En_ALU,', 10, $false, @('Horizontal (32 bits, una señal por bit, todas activas en alto)')),
        @('   Ld/En de AX, BX, CX y DX, IO_R, IO_W, En_KBD y Ld_LCD (del bit 31 al 0). ALU_OP: 000 ADD · 001 SUB · 010 INC · 011 DEC · 100 AND · 101 OR · 110 XOR · 111 NOT.', 10, $false, @('ALU_OP')),
        @('Vertical (16 bits, lámina 17): campos EMISOR (4), DESTINO (4), ALU (4) y MEM_R MEM_W IO_R IO_W. Basta con códigos porque cada micro-operación tiene como mucho un emisor y un destino; decodificada da la horizontal.', 10, $false, @('Vertical (16 bits, lámina 17)')),
        @('Ejemplo, F1 MAR ← PC: horizontal 0xA0000000 (En_PC + Ld_MAR) = vertical 0x1100 (EMISOR 1 = PC, DESTINO 1 = MAR).', 10, $false, @('Ejemplo, F1 MAR ← PC')),
        @('', 10, $false),
        @('6. Memoria virtual y mapa de memoria', 13, $true),
        @('Dirección virtual (VA, 9 bits, 000h–1FFh): VPN = bits 8–5 (página 0–15) y offset = bits 4–0 (0–31). La emite el MAR; el PC es de 8 bits, así que el código queda en 000h–0FFh.', 10, $false, @('Dirección virtual (VA, 9 bits, 000h–1FFh)')),
        @('Dirección física (PA, 8 bits, 00h–FFh): PFN = bits 7–5 (marco 0–7) y offset = bits 4–0.  VPN = VA \ 32 · offset = VA mod 32 · PA = PFN × 32 + offset: el offset pasa sin traducir.', 10, $false, @('Dirección física (PA, 8 bits, 00h–FFh)')),
        @('Espacio virtual: 16 páginas de 32 B (512 B) en el área de swap del disco. 000h–0FFh (páginas 0–7) código y datos; 100h–1FFh (8–15) datos, con el bit A8 de LOAD y STORE. 0A0h y 1A0h son dos bytes distintos.', 10, $false, @('Espacio virtual')),
        @('RAM física: 256 B en 8 marcos de 32 B (dos filas de la matriz cada uno). Marcos 0–6 (00h–DFh): paginables. Marco 7 (E0h–FFh): fijo, de E/S; ninguna página lo usa y no pasa por la caché.', 10, $false, @('RAM física')),
        @('Marco 7: E0h–E7h cola del teclado · E8h–EFh búfer del LCD · F0h–FFh reservado.', 10, $false, @('Marco 7')),
        @('MMU: traduce cada acceso de la CPU (F2, D3, el E2 de LOAD y el S1 de STORE) con la tabla de marcos y lo muestra en su panel (VA, VPN, offset, PFN y PA, en hexadecimal y en binario).', 10, $false, @('MMU')),
        @('Tabla de marcos: por página, P (presente), PFN, D (modificada: solo la pone una escritura), R (referenciada), el orden de carga (FIFO) y el último uso en ciclos T (LRU).', 10, $false, @('Tabla de marcos')),
        @('Una celda vacía vale 00h, que es el opcode de HLT: si el programa se sale de su código, la CPU se detiene.', 10, $false),
        @('', 10, $false),
        @('7. Fallos de página y reemplazo (FIFO / LRU / Reloj)', 13, $true),
        @('Un acceso a una página con P = 0 detiene la micro-operación mientras la MMU la trae del swap; después el acceso sigue y la instrucción termina con normalidad:', 10, $false, @('P = 0')),
        @('   1. El panel MMU marca el fallo en rojo y la narración lo explica.', 10, $false),
        @('   2. La página ocupa el marco libre de número más bajo (0–6). Si no queda ninguno, sale la víctima de la política elegida en el panel (Policy).', 10, $false),
        @('   3. Si la víctima tiene D = 1, sus 32 bytes vuelven antes al swap (write-back); con D = 0 basta con olvidarla.', 10, $false, @('write-back')),
        @('   4. Los 32 bytes de la página pasan del swap al marco.', 10, $false),
        @('   5. La tabla marca la página (P = 1) y las cachés invalidan las 4 líneas de ese marco.', 10, $false),
        @('FIFO (por defecto): sale la página que entró antes, aunque se use mucho. LRU: sale la usada hace más tiempo (el último uso de la tabla). Con más páginas que marcos, los dos pueden dar distinto número de fallos.', 10, $false, @('FIFO (por defecto)', 'LRU')),
        @('Reloj (Clock, segunda oportunidad): una manecilla recorre en círculo los marcos 0–6 (el 7 de E/S no entra). Si la página del marco tiene R = 1, pasa a R = 0 y la manecilla avanza; la primera con R = 0 es la víctima y la manecilla queda en el marco siguiente. LOAD, RESET y Power la vuelven al marco 0.', 10, $false, @('Reloj (Clock, segunda oportunidad)')),
        @('El panel Policy cuenta las expulsiones y los write-back (con Clock, también dice a qué marco apunta la manecilla); el de la MMU, las traducciones y los fallos de página.', 10, $false),
        @('', 10, $false),
        @('8. Jerarquía de caché', 13, $true),
        @('Entre la MMU y la RAM, con la dirección física y líneas de 8 B: L1I (1 línea: búsquedas de instrucción, F2 y D3), L1D (1 línea: el E2 de LOAD y el S1 de STORE) y L2 común (4 líneas, totalmente asociativa).', 10, $false, @('L1I', 'L1D', 'L2')),
        @('Línea: V (válida), etiqueta = PA \ 8 (5 bits) y sus 8 bytes; desplazamiento = PA mod 8. Hay acierto si V = 1 y la etiqueta coincide. Un marco de 32 B son 4 líneas.', 10, $false, @('Línea')),
        @('Lectura: acierto en L1 → el dato sale de L1. Fallo en L1 y acierto en L2 → la línea pasa de L2 a L1. Fallo en las dos → víctima de L2 (una inválida o la LRU), 8 B de la RAM a L2 y de L2 a L1.', 10, $false, @('Lectura')),
        @('Escritura: write-through sin write-allocate. Cada STORE escribe en la RAM; si la línea está en L1D, L1I o L2 se actualiza esa copia, y si no está no se carga. Ninguna línea queda «sucia».', 10, $false, @('Escritura')),
        @('Inclusiva: toda línea de L1 está también en L2; si L2 expulsa una línea, la invalida en L1I y L1D. Un marco que recibe otra página y la edición a mano de la matriz invalidan sus líneas.', 10, $false, @('Inclusiva')),
        @('LRU de L2: el último uso cuenta cada acceso a L2; los aciertos en L1 no pasan por L2. El marco 7 de E/S nunca se cachea. Cada panel muestra HIT, MISS o -, aciertos, fallos y tasa de aciertos.', 10, $false, @('LRU de L2')),
        @('', 10, $false),
        @('9. Entrada / salida', 13, $true),
        @('La CPU llega a la E/S solo con IN y OUT (1 byte cada una), nunca con LOAD o STORE: el bus de direcciones lleva el puerto (KBD = 00h, LCD = 01h) y el de control, IO_R o IO_W en lugar de MEM_R o MEM_W.', 10, $false, @('IN y OUT')),
        @('IN reg, [KBD]: E1 MAR ← puerto KBD · E2 MDR ← KBD (IO_R; el teclado pone la cabeza de su cola en el bus, En_KBD = 1) · S1 reg ← MDR. Con la cola vacía devuelve 00h.', 10, $false, @('IN reg, [KBD]')),
        @('OUT [LCD], reg: E1 MAR ← puerto LCD · E2 MDR ← reg · S1 LCD ← MDR (IO_W; el latch del LCD toma el dato, Ld_LCD = 1). Ninguna de las dos toca los flags.', 10, $false, @('OUT [LCD], reg')),
        @('Teclado: cola circular de 8 B en E0h–E7h, con cabeza (H, la próxima que lee IN) y cola (T, donde entra la próxima tecla). Solo entran ASCII imprimibles (20h–7Eh); con la cola llena (8 de 8) la tecla se rechaza a la vista.', 10, $false, @('Teclado')),
        @('LCD 8×1: muestra el búfer de video E8h–EFh. Cada byte que toma el latch va a la posición del cursor, que avanza y tras EFh vuelve a E8h. Es la única salida de los programas.', 10, $false, @('LCD 8×1')),
        @('Sondeo del teclado: IN AX, [KBD] · CMP AX, 0 · JZ (vuelve a leer mientras la cola esté vacía).', 10, $false, @('Sondeo del teclado')),
        @('', 10, $false),
        @('10. LOAD y RESET', 13, $true),
        @('LOAD: registros y PC a 0; el swap se vacía y recibe el programa ensamblado (cada byte en su dirección virtual); todas las páginas con P = 0 y los marcos 0–6 a 00h; cachés inválidas y contadores a 0; teclado y LCD vacíos.', 10, $false, @('LOAD')),
        @('RESET: registros y PC a 0; las páginas residentes con D = 1 vuelven antes al swap, que conserva el programa y sus datos; después, lo mismo que LOAD: páginas con P = 0, marcos 0–6 a 00h, cachés y contadores a 0, teclado y LCD vacíos.', 10, $false, @('RESET')),
        @('Tras los dos la ejecución arranca en frío: la primera búsqueda falla en la página 0. RESET no garantiza repetir los mismos conteos (los datos modificados siguen en el swap); para repetir una ejecución exactamente, LOAD.', 10, $false),
        @('', 10, $false),
        @('11. Sintaxis del ensamblador', 13, $true),
        @('[etiqueta:] instrucción [operandos] [; comentario]      Números: 12 (decimal), 0Ch o 0x0C (hex), 1010b (binario), −1.', 10, $false, @('Números')),
        @('ORG n  = seguir ensamblando en la dirección n (hasta 1FFh).     DB a, b, ...  = reservar bytes con esos valores.', 10, $false, @('ORG n', 'DB a, b, ...')),
        @('Las instrucciones van en 000h–0FFh; los datos, en cualquier dirección virtual (cada una tiene su propio byte en el swap).', 10, $false),
        @('Alias x86 aceptados: MOV reg,[dir] = LOAD · MOV [dir],reg = STORE · JE = JZ · JNE = JNZ.', 10, $false, @('Alias x86 aceptados')),
        @('Indirecto por BX: LOAD reg, [BX] y STORE [BX], reg (también con MOV). La dirección es BX, en 000h–0FFh; solo BX sirve de registro base.', 10, $false, @('Indirecto por BX:')),
        @('E/S: IN reg, [KBD] lee la cabeza de la cola del teclado (00h si está vacía) · OUT [LCD], reg escribe en el LCD. KBD y LCD son nombres reservados.', 10, $false, @('E/S:')),
        @('', 10, $false),
        @('12. Codificación de las instrucciones', 13, $true),
        @('Nibble alto del opcode = operación (1 MOV, 2 LOAD/STORE, 3 ADD, 4 SUB, 5 CMP, 6 INC/DEC/NOT, 7 AND, 8 OR, 9 XOR, A saltos, B E/S, C LOAD/STORE con [BX]).', 10, $false, @('Nibble alto del opcode')),
        @('Nibble bajo = modo: x0–x3 reg,imm (AX, BX, CX, DX) · x4–xF reg,reg.   Instrucciones con inmediato, dirección o destino ocupan 2 bytes.', 10, $false, @('Nibble bajo')),
        @('Pares reg,reg (destino, fuente), nibbles 4 a F: AX,BX · AX,CX · AX,DX · BX,AX · BX,CX · BX,DX · CX,AX · CX,BX · CX,DX · DX,AX · DX,BX · DX,CX.', 10, $false, @('Pares reg,reg')),
        @('Registro en los bits 1–0: LOAD 20h–27h · STORE 28h–2Fh (bit 2 = A8) · INC 60h–63h · DEC 64h–67h · NOT 68h–6Bh (AX = 0, BX = 1, CX = 2, DX = 3).', 10, $false, @('Registro en los bits 1–0')),
        @('LOAD y STORE llevan el bit A8 en el opcode (bit 2) y los 8 bits bajos de la dirección en el operando: LOAD AX, [1A0h] = 24 A0.', 10, $false, @('LOAD y STORE')),
        @('E/S, 1 byte: IN reg, [KBD] B0h–B3h y OUT [LCD], reg B4h–B7h. El puerto (KBD = 00h, LCD = 01h) va implícito en el opcode.', 10, $false, @('E/S, 1 byte')),
        @('Indirecto por BX, 1 byte: LOAD reg, [BX] C0h–C3h y STORE [BX], reg C8h–CBh, con los bits de LOAD/STORE (bit 3 = STORE, bit 2 = A8 = 0). E1 hace MAR ← BX (En_BX, Ld_MAR).', 10, $false, @('Indirecto por BX, 1 byte')),
        @('', 10, $false),
        @('13. Nomenclatura', 13, $true),
        @('En la lámina RDM es el registro de DIRECCIONES y RIM el de DATOS. El audio del vídeo los intercambia en algún momento;', 10, $false, @('RDM', 'RIM')),
        @('aquí se sigue la diapositiva, coherente con las micro-órdenes escritas (RDM ← C.P. y RIM ← M(RDM)).', 10, $false),
        @('AX, BX, CX y DX llevan los nombres del 8086: CX es el registro contador (Count, el de los bucles) y DX el de datos (Data, el de la E/S).', 10, $false, @('AX, BX, CX y DX')),
        @('VA / PA = dirección virtual / física · VPN / PFN = número de página virtual / de marco · P, D, R = bits presente, modificada y referenciada · L1I, L1D, L2 = cachés de instrucciones, de datos y común.', 10, $false, @('VA / PA', 'VPN / PFN', 'P, D, R', 'L1I, L1D, L2')),
        @('Bibliografía: Informática básica. Eduardo Alcalde Lancharro, Miguel García López. McGraw-Hill.', 10, $false, @('Bibliografía')),
        @('', 10, $false),
        @('14. Tabla completa de la ISA (generada desde el código VBA, ModISA)', 13, $true)
    )
    for ($k = 0; $k -lt $lineas.Count; $k++) {
        $cel = $te.Cells(($k + 1), 1)
        $texto = [string]$lineas[$k][0]
        Set-Valor $cel $texto
        $cel.Font.Size = [double]$lineas[$k][1]
        $cel.Font.Bold = [bool]$lineas[$k][2]
        if ([double]$lineas[$k][1] -ge 13) {
            $cel.Font.Color = (Hex2Rgb '1F3864')
            if ([double]$lineas[$k][1] -eq 13) {
                $bb = $te.Range(('A{0}:F{0}' -f ($k + 1))).Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb 'B8C4D9')
            }
        }
        if ($lineas[$k].Count -gt 3) {
            foreach ($nombre in $lineas[$k][3]) {
                $p = $texto.IndexOf([string]$nombre)
                if ($p -ge 0) { $cel.Characters($p + 1, ([string]$nombre).Length).Font.Bold = $true }
            }
        }
    }
    $filaIsa = $lineas.Count + 2
    [void]$wb.Names.Add('ISA_INICIO', "='Teoria'!" + $te.Cells($filaIsa, 1).Address(), $false)
    $te.Columns(1).ColumnWidth = [double]12; $te.Columns(2).ColumnWidth = [double]18; $te.Columns(3).ColumnWidth = [double]7
    $te.Columns(4).ColumnWidth = [double]26; $te.Columns(5).ColumnWidth = [double]16; $te.Columns(6).ColumnWidth = [double]18

    # =============================================================
    #  HOJA C++ (SUBCONJUNTO) (T42): el código C, el ASM que genera el
    #  traductor de ModCSubset, las variables y lo que admite. No es un
    #  compilador de C++: el ASM entra por el editor y LOAD, como siempre
    # =============================================================
    $EjemplosC = [ordered]@{
        'Aritmética: a + b - c' = @(
            '// Suma y resta con valores de 8 bits sin signo'
            'int main() {'
            '    int a = 200;'
            '    int b = 100;'
            '    int c = 50;'
            '    int r = a + b - c;   // (200 + 100) mod 256 = 44; 44 - 50 = 250'
            '    r += 10;             // 260 mod 256 = 4'
            '    return 0;'
            '}'
        )
        'if / else: el mayor de dos' = @(
            '// El mayor de dos números con if / else'
            'int main() {'
            '    int x = 37;'
            '    int y = 52;'
            '    int mayor;'
            '    if (x > y) {'
            '        mayor = x;'
            '    } else {'
            '        mayor = y;'
            '    }'
            '    return 0;'
            '}'
        )
        'while: suma de 1 a n' = @(
            '// Suma de 1 a n con while'
            'int main() {'
            '    int n = 5;'
            '    int i = 1;'
            '    int suma = 0;'
            '    while (i <= n) {'
            '        suma += i;'
            '        i++;'
            '    }'
            '    return 0;'
            '}'
        )
    }
    $ejc = $wb.Worksheets.Item('_EjemplosC')
    Set-Valor $ejc.Range('A1') 'ejemplo'; Set-Valor $ejc.Range('B1') 'linea'; Set-Valor $ejc.Range('D1') 'lista'
    $fe = 2; $fl2 = 2
    foreach ($nom in $EjemplosC.Keys) {
        Set-Valor $ejc.Cells($fl2, 4) $nom; $fl2++
        foreach ($linea in $EjemplosC[$nom]) {
            Set-Valor $ejc.Cells($fe, 1) $nom
            Set-Valor $ejc.Cells($fe, 2) ("'" + $linea)
            $fe++
        }
    }
    $c8 = $wb.Worksheets.Item('C++ (subconjunto)')
    $c8.Cells.Font.Name = 'Segoe UI'; $c8.Cells.Font.Size = 10
    foreach ($a in @(@('A', 22), @('B', 300), @('C', 8), @('D', 34), @('E', 270), @('F', 8), @('G', 70), @('H', 56), @('I', 40), @('J', 10), @('K', 520))) { Set-AnchoPts $c8 $a[0] ([double]$a[1]) }
    $refC8 = "='C++ (subconjunto)'!"
    Set-Valor $c8.Range('A1') 'Subconjunto didáctico de C/C++ → ISA del simulador (8 bits)'
    $c8.Range('A1').Font.Size = 15; $c8.Range('A1').Font.Bold = $true; $c8.Range('A1').Font.Color = (Hex2Rgb '1F3864')
    Set-Valor $c8.Range('A2') 'No es C++ completo: el traductor de este libro (VBA, sin compiladores externos) pasa estas pocas construcciones a ASM real. «Compilar y cargar» copia ese ASM al editor del simulador y LOAD lo carga, como cualquier programa.'
    $c8.Range('A2').Font.Size = 9.5; $c8.Range('A2').Font.Color = (Hex2Rgb '595959')
    $c8.Rows(4).RowHeight = [double]22; $c8.Rows(5).RowHeight = [double]22; $c8.Rows(6).RowHeight = [double]30
    Set-Valor $c8.Range('A4') 'Ejemplo'
    $c8.Range('A4').Font.Bold = $true
    [void]$wb.Names.Add('CPP_EJEMPLO', $refC8 + $c8.Range('B4').Address(), $false)
    [void]$wb.Names.Add('CPP_EJEMPLOS_LISTA', "=OFFSET('_EjemplosC'!`$D`$2,0,0,COUNTA('_EjemplosC'!`$D:`$D)-1,1)", $false)
    $selC8 = $c8.Range('B4'); $selC8.Interior.Color = (Hex2Rgb 'FFF2CC')
    $selC8.Validation.Delete(); $selC8.Validation.Add(3, 1, 1, '=CPP_EJEMPLOS_LISTA')
    Set-Valor $selC8 ([string]@($EjemplosC.Keys)[0])
    $botonesC8 = @(
        @('BTN_CPP_ABRIR', 'Abrir', 'Btn_CppAbrir', '1F3864', $c8.Range('D4'), 90),
        @('BTN_CPP_COMPILAR', 'Compilar', 'Btn_CppCompilar', '2E75B6', $c8.Range('B5'), 90),
        @('BTN_CPP_CARGAR', 'Compilar y cargar', 'Btn_CppCargar', '548235', $c8.Range('B5'), 130),
        @('BTN_CPP_VARIABLES', 'Variables', 'Btn_CppVariables', '44546A', $c8.Range('G5'), 90)
    )
    $xC8 = 0
    foreach ($b in $botonesC8) {
        $x = [double]$b[4].Left + 2
        if ($b[0] -eq 'BTN_CPP_CARGAR') { $x = $xC8 }
        $sh = Nuevo-Boton $c8 $b[0] $x ([double]$b[4].Top + 2) $b[5] 18 $b[1] $b[2] $b[3]
        $sh.TextFrame2.TextRange.Font.Size = 9
        $xC8 = $x + $b[5] + 6
    }
    $msjC8 = $c8.Range('B6:I6'); $msjC8.Merge(); $msjC8.WrapText = $true; $msjC8.VerticalAlignment = -4108
    [void]$wb.Names.Add('CPP_MENSAJE', $refC8 + $c8.Range('B6').Address(), $false)
    $encC8 = @(@('A8', '#'), @('B8', 'Código C/C++ (una sentencia por línea)'), @('D8', 'Línea'), @('E8', 'ASM generado (va al editor del simulador)'),
               @('G8', 'Variable'), @('H8', 'Dirección'), @('I8', 'Valor'), @('K8', 'Qué admite este subconjunto (no es C++ completo)'))
    foreach ($e in $encC8) {
        Set-Valor $c8.Range($e[0]) $e[1]
        $c8.Range($e[0]).Font.Bold = $true; $c8.Range($e[0]).Font.Color = (Hex2Rgb 'FFFFFF'); $c8.Range($e[0]).Interior.Color = (Hex2Rgb '1F3864')
    }
    for ($k = 1; $k -le 40; $k++) { Set-Valor $c8.Cells(8 + $k, 1) ([double]$k) }
    $c8.Range('A9:A48').Font.Color = (Hex2Rgb '7F7F7F'); $c8.Range('A9:A48').HorizontalAlignment = -4152
    foreach ($r in @('B9:B48', 'D9:D48', 'E9:E48', 'G9:I40')) {
        $bd = $c8.Range($r).Borders; $bd.LineStyle = 1; $bd.Weight = 2; $bd.Color = (Hex2Rgb 'D3DAE6')
    }
    $c8.Range('B9:B48').Font.Name = 'Consolas'; $c8.Range('E9:E48').Font.Name = 'Consolas'; $c8.Range('E9:E48').Font.Size = 9
    $c8.Range('D9:E48').Interior.Color = (Hex2Rgb 'F3F5F9'); $c8.Range('D9:D48').HorizontalAlignment = -4108
    [void]$wb.Names.Add('CPP_FUENTE', $refC8 + $c8.Range('B9:B48').Address(), $false)
    [void]$wb.Names.Add('CPP_ASMLINEA', $refC8 + $c8.Range('D9:D48').Address(), $false)
    [void]$wb.Names.Add('CPP_ASM', $refC8 + $c8.Range('E9:E48').Address(), $false)
    [void]$wb.Names.Add('CPP_VARS', $refC8 + $c8.Range('G9:I40').Address(), $false)
    $admiteC8 = @(
        'Tipos: int, char, unsigned char y uint8_t; todos son de 8 bits sin signo (0–255).',
        'Declaración: int x;  o  int x = expr;  una por línea y fuera de if y while. Se inicializa al ejecutarse (sin valor, a 0).',
        'Asignación: x = expr;   x += expr;   x -= expr;   x++;   x--;   ++x;   --x;',
        'Expresión: valores unidos con + y −. Un valor es una variable o un número 0–255 (decimal o 0x..). Sin *, /, paréntesis ni negativos.',
        'Condición: a == b,  a != b,  a < b,  a > b,  a <= b,  a >= b. Compara sin signo; una sola comparación por condición.',
        'if (cond) { … } else { … }   y   while (cond) { … }, con la { en la misma línea; else va tras la } del if.',
        'int main() { … } es opcional; return 0; termina el programa (HLT). Comentarios con //.',
        'Aritmética módulo 256: 255 + 1 = 0 y 0 − 1 = 255 (CF lo marca, pero el programa no lo consulta).',
        'Traducción: AX acumula y BX lleva el segundo operando; CX y DX no se usan. Las variables viven en 100h, 101h… (página 8), hasta 32.',
        'Cada condición es un CMP y un salto sin signo: == JNZ · != JZ · < JNC · >= JC; > y <= comparan al revés (CMP b, a).',
        'Límite: el ASM generado tiene que caber en las 40 líneas del editor del simulador (unas 15 a 20 sentencias).',
        'No admite: for, do, switch, break, funciones, punteros, arrays, *, /, %, &&, ||, textos ni entrada/salida (cin, cout, printf).',
        '',
        'Cómo se usa: Abrir un ejemplo (o escribir el código) → Compilar → Compilar y cargar → en Simulador, RUN o STEP → aquí, Variables.'
    )
    for ($k = 0; $k -lt $admiteC8.Count; $k++) { Set-Valor $c8.Cells(9 + $k, 11) $admiteC8[$k] }
    $c8.Range("K9:K$(8 + $admiteC8.Count)").WrapText = $true
    $c8.Tab.Color = (Hex2Rgb '548235')
    $c8.Activate(); $xl.ActiveWindow.DisplayGridlines = $false

    foreach ($n in @('_CPU', '_RAM', '_Swap', '_Micro', '_Rutas', '_Aristas', '_Ejemplos', '_ES', '_Cache', '_Consola', '_EjemplosC')) {
        $wb.Worksheets.Item($n).Visible = 2      # xlSheetVeryHidden
    }
    $ws.Tab.Color = (Hex2Rgb '1F3864'); $te.Tab.Color = (Hex2Rgb '2D6A4A')
    $te.Activate(); $xl.ActiveWindow.DisplayGridlines = $false

    # =============================================================
    #  VBA
    # =============================================================
    Actualizar-Vba $wb "$RaizProyecto\vba"

    # vistas del mapa (ModVista) y área de impresión de Captura.ps1
    foreach ($v in $Vistas) {
        $rv = RangoMapa $v.c0 $v.f0 $v.c1 $v.f1
        if ($v.hojaEntera) { $rv = $ws.Range($ws.Cells(1, 1), $rv.Cells($rv.Rows.Count, $rv.Columns.Count)) }
        [void]$wb.Names.Add($v.n, "='Simulador'!" + $rv.Address(), $false)
    }
    # los dos paneles de la vista Demo (#145)
    foreach ($v in @($VistaDemo.izquierda, $VistaDemo.derecha)) {
        [void]$wb.Names.Add($v.n, "='Simulador'!" + (RangoMapa $v.c0 $v.f0 $v.c1 $v.f1).Address(), $false)
    }
    [void]$wb.Names.Add('IMPRESION', "='Simulador'!" + $ws.Range($ws.Cells(1, 1), $ws.Cells($FILN, $COLN)).Address(), $false)

    $ws.Activate()
    $xl.ActiveWindow.DisplayGridlines = $false
    $xl.ActiveWindow.DisplayHeadings = $false
    # hoja plana, sin paneles inmovilizados: al abrir se ve todo el mapa;
    # los botones de vista acercan cada zona
    $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1
    $xl.ActiveWindow.Zoom = 50
    $ws.Range("C$($e0)").Select()
    $xl.ScreenUpdating = $true

    # se guarda ANTES de ejecutar VBA: si algo fallara, el libro queda para inspeccionarlo
    $wb.SaveAs($Salida, 52)
    $sb.ControlFormat.Value = 10
    $cb.ControlFormat.Value = 1
    $cs.ControlFormat.Value = -4146       # xlOff: la vista solo se mueve si lo pides
    $res = $xl.Run('Ui_Inicializar')
    Write-Host "Inicializacion: $res"
    [void]$xl.Run('ConsolaReiniciar')     # consola del sistema vacía con su saludo (T44)
    [void]$xl.Run('TecladoRotular')       # teclado en pantalla: rótulos y Caps encendida (T51)
    [void]$xl.Run('CppAbrir', [string]@($EjemplosC.Keys)[0])   # hoja C++: el primer ejemplo, traducido (T42)
    [void]$xl.Run('CppCompilar')
    $wb.Save()
    $wb.Close($false)
    Write-Host "OK -> $Salida"
} catch {
    Write-Host "ERROR: $($_.Exception.Message)"
    Write-Host "  linea $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim())"
    $script:fallo = $true
} finally {
    Cerrar-ExcelPropio $ctx
}
if ($script:fallo) { exit 1 }
