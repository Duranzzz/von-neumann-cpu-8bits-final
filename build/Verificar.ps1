# =====================================================================
#  Verificar.ps1 - batería de pruebas del simulador (sin interfaz).
#    1. ALU y flags        casos límite de ZF, CF, SF y OF
#    2. Ensamblador        codificación correcta y errores esperados
#    3. Programas          los 5 ejemplos corren hasta HLT con el
#                          resultado correcto en memoria
#    4. Acceso a memoria   la CPU pasa por ModAcceso: contadores exactos,
#                          la pantalla no cuenta y el gancho no falla
#    5. Registros CX y DX  escritura y lectura con su chip, RESET, rutas
#                          del bus interno, transferencias y columnas del Log
#  -RecargarVba   reemplaza antes el código VBA con el de ..\vba\
#  -Guardar       al final deja el ejemplo 1 cargado y guarda el libro
# =====================================================================
param(
    [string]$Libro = '',
    [switch]$RecargarVba,
    [switch]$Guardar
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
if (-not $Libro) { $Libro = $LibroPorDefecto }

$ok = 0; $mal = 0
function Comprobar([string]$nombre, [string]$obtenido, [string]$esperado) {
    if ($obtenido -like $esperado) { $script:ok++; Write-Host ("  OK    {0,-34} {1}" -f $nombre, $obtenido) }
    else { $script:mal++; Write-Host ("  FALLA {0,-34} obtenido [{1}]  esperado [{2}]" -f $nombre, $obtenido, $esperado) }
}

$ctx = Nuevo-ExcelPropio
$xl = $ctx.App
try {
    $wb = $xl.Workbooks.Open($Libro)
    if ($RecargarVba) { Actualizar-Vba $wb "$RaizProyecto\vba"; Write-Host 'VBA recargado desde ..\vba' }

    Write-Host "`n1. ALU y flags"
    $casos = @(
        @('ADD 200+60 (acarreo)',      'ADD', 200, 60,  '4 ZF=0 CF=1 SF=0 OF=0'),
        @('ADD 100+30 (desb. signo)',  'ADD', 100, 30,  '130 ZF=0 CF=0 SF=1 OF=1'),
        @('ADD 255+1 (cero+acarreo)',  'ADD', 255, 1,   '0 ZF=1 CF=1 SF=0 OF=0'),
        @('SUB 42-42 (cero)',          'SUB', 42, 42,   '0 ZF=1 CF=0 SF=0 OF=0'),
        @('SUB 5-7 (prestamo, neg.)',  'SUB', 5, 7,     '254 ZF=0 CF=1 SF=1 OF=0'),
        @('SUB 128-1 (desb. signo)',   'SUB', 128, 1,   '127 ZF=0 CF=0 SF=0 OF=1'),
        @('CMP 23-42',                 'CMP', 23, 42,   '237 ZF=0 CF=1 SF=1 OF=0'),
        @('INC 127 (OF, CF intacto)',  'INC', 127, 0,   '128 ZF=0 CF=0 SF=1 OF=1'),
        @('INC 255 (vuelve a 0)',      'INC', 255, 0,   '0 ZF=1 CF=0 SF=0 OF=0'),
        @('DEC 128 (OF)',              'DEC', 128, 0,   '127 ZF=0 CF=0 SF=0 OF=1'),
        @('AND F0h,0Fh',               'AND', 240, 15,  '0 ZF=1 CF=0 SF=0 OF=0'),
        @('XOR FFh,0Fh',               'XOR', 255, 15,  '240 ZF=0 CF=0 SF=1 OF=0'),
        @('OR 01h,80h',                'OR', 1, 128,    '129 ZF=0 CF=0 SF=1 OF=0'),
        @('NOT 0Fh (no toca flags)',   'NOT', 15, 0,    '240 ZF=0 CF=0 SF=0 OF=0')
    )
    foreach ($c in $casos) { Comprobar $c[0] ([string]$xl.Run('Test_Alu', $c[1], $c[2], $c[3])) $c[4] }

    Write-Host "`n2. Ensamblador"
    $lineas = @(
        @('MOV AX, 5',          'OK 2 bytes | bytes: 10 05'),
        @('MOV BX, 0FFh',       'OK 2 bytes | bytes: 11 FF'),
        @('MOV AX, BX',         'OK 1 bytes | bytes: 12'),
        @('ADD BX, AX',         'OK 1 bytes | bytes: 33'),
        @('SUB AX, 1010b',      'OK 2 bytes | bytes: 40 0A'),
        @('LOAD AX, [80h]',     'OK 2 bytes | bytes: 20 80'),
        @('MOV AX, [0x81]',     'OK 2 bytes | bytes: 20 81'),
        @('STORE [82h], BX',    'OK 2 bytes | bytes: 23 82'),
        @('MOV [83h], AX',      'OK 2 bytes | bytes: 22 83'),
        @('INC AX',             'OK 1 bytes | bytes: 60'),
        @('NOT BX',             'OK 1 bytes | bytes: 65'),
        @('CMP BX, 0',          'OK 2 bytes | bytes: 51 00'),
        @('JMP 10',             'OK 2 bytes | bytes: A0 0A'),
        @('JE 20h',             'OK 2 bytes | bytes: A1 20'),
        @('JNC 5',              'OK 2 bytes | bytes: A4 05'),
        @('MOV AX, -1',         'OK 2 bytes | bytes: 10 FF'),
        @('HLT',                'OK 1 bytes | bytes: 00'),
        @('DB 1, 2, 3',         'OK 3 bytes | bytes: 01 02 03'),
        @('MOV AX, 300',        'ERR*8 bits*'),
        @('MOV AX, AX',         'ERR*no soportada*'),
        @('FOO AX',             'ERR*desconocida*'),
        @('JMP nada',           'ERR*no definida*'),
        @('LOAD AX, 5',         'ERR*no soportada*')
    )
    foreach ($l in $lineas) { Comprobar $l[0] ([string]$xl.Run('Test_Linea', $l[0])) $l[1] }

    Write-Host "`n3. Programas de ejemplo (corren hasta HLT)"
    $progs = @(
        @('1. Multiplicación por sumas sucesivas', 0x82, 15, 'M[82h] = PROD = 5 x 3'),
        @('2. c = a + b (diapositiva C++ y ASM)', 0x82, 8, 'M[82h] = C = 5 + 3'),
        @('3. Mayor de dos números (CMP + JC)', 0x82, 42, 'M[82h] = max(23, 42)'),
        @('4. Cuenta regresiva (bucle con JNZ)', 0x80, 0, 'M[80h] = CUENTA final'),
        @('5. Fibonacci hasta desbordar 8 bits (CF)', 0x80, 233, 'M[80h] = mayor Fibonacci < 256')
    )
    foreach ($p in $progs) {
        $carga = [string]$xl.Run('Test_Cargar', $p[0])
        $corr = [string]$xl.Run('Test_Correr', 20000)
        $v = [int]$xl.Run('Test_Mem', $p[1])
        Write-Host ("  {0}`n        carga: {1}`n        fin:   {2}" -f $p[0], $carga, $corr)
        Comprobar $p[3] ("{0}{1}" -f $v, $(if ($corr -like 'HALT*') { '' } else { ' (sin HLT)' })) ([string]$p[2])
    }

    Write-Host "`n4. Interfaz de acceso a memoria"
    # Ejemplo 2, contado a mano en sus microprogramas: lecturas de
    # instrucción = F2 de las 5 instrucciones + D3 de las 3 de 2 bytes = 8;
    # lecturas de dato = E2 de los 2 LOAD; escrituras = S1 del STORE
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    Comprobar 'Contadores a cero tras LOAD' ([string]$xl.Run('Test_Accesos')) 'I=0 D=0 W=0'
    [void]$xl.Run('Test_Correr', 20000)
    $tras = [string]$xl.Run('Test_Accesos')
    Comprobar 'Ejemplo 2: accesos de la CPU' $tras 'I=8 D=2 W=1'
    # la pantalla lee con MemRead: inspector, matriz y ventana no cuentan
    $ws = $wb.Worksheets.Item('Simulador')
    $ws.Activate()
    [void]$ws.Range('MEM_GRID').Cells(9, 2).Select()
    [void]$xl.Run('MemInspeccionar', 0x82)
    [void]$xl.Run('MemPintarTodo')
    [void]$xl.Run('MemVentana', 0x80)
    Comprobar 'Lecturas de pantalla no cuentan' ([string]$xl.Run('Test_Accesos')) $tras
    Comprobar 'Gancho de reemplazo (stub)' ([string]$xl.Run('Test_Gancho', 3)) "OK $tras"

    Write-Host "`n5. Registros CX y DX"
    # escritura y lectura en los límites de 8 bits; el chip muestra el valor
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    foreach ($r in @('CX', 'DX')) {
        foreach ($v in @(0, 127, 128, 255)) {
            Comprobar "$r <- $v" ([string]$xl.Run('Test_Reg', $r, $v)) ('{0} | {0:X2}h ({0})' -f $v)
        }
    }
    foreach ($p in @(@('AX', 1), @('BX', 2), @('CX', 3), @('DX', 4))) { [void]$xl.Run('Test_Reg', $p[0], $p[1]) }
    Comprobar 'Cuatro registros independientes' ([string]$xl.Run('Test_Regs')) 'AX=1 BX=2 CX=3 DX=4'
    [void]$xl.Run('Btn_Reset')
    Comprobar 'RESET pone los cuatro a cero' ([string]$xl.Run('Test_Regs')) 'AX=0 BX=0 CX=0 DX=0'
    Comprobar 'Chips de CX y DX tras RESET' ("{0} / {1}" -f $xl.Run('Test_Reg', 'CX', -1), $xl.Run('Test_Reg', 'DX', -1)) '0 | 00h (0) / 0 | 00h (0)'

    # rutas del bus interno: toda X>CX, CX>X, X>DX y DX>X, con sus aristas
    # dibujadas. Emisores y lectores como en EnBus de Layout.ps1
    $hr = $wb.Worksheets.Item('_Rutas')
    $rutas = @{}
    $nr = $hr.Cells($hr.Rows.Count, 1).End(-4162).Row
    for ($f = 2; $f -le $nr; $f++) { $rutas[[string]$hr.Cells($f, 1).Value2] = [string]$hr.Cells($f, 2).Value2 }
    $esperadas = @(foreach ($o in 'PC', 'IR', 'AX', 'BX', 'CX', 'DX', 'ALU', 'MDR') {
        foreach ($d in 'PC', 'IR', 'AX', 'BX', 'CX', 'DX', 'MDR', 'REN1', 'REN2') {
            if ($o -ne $d -and ($o -match '^[CD]X$' -or $d -match '^[CD]X$')) { "$o>$d" }
        }
    })
    $faltan = @($esperadas | Where-Object { -not $rutas.ContainsKey($_) })
    Comprobar 'Rutas con CX o DX en _Rutas' ("{0} de {1}" -f ($esperadas.Count - $faltan.Count), $esperadas.Count) '28 de 28'
    $sinForma = 0
    foreach ($id in $esperadas) {
        if (-not $rutas.ContainsKey($id)) { continue }
        foreach ($pz in ($rutas[$id] -split ';')) { try { [void]$ws.Shapes.Item(($pz -split ':')[0]) } catch { $sinForma++ } }
    }
    Comprobar 'Aristas de esas rutas dibujadas' "$sinForma sin forma" '0 sin forma'

    # transferencias como la micro-operación XFER: el destino se carga y
    # toda la ruta queda encendida (naranja ED7D31)
    function RutaEncendida([string]$id) {
        $partes = @($rutas[$id] -split ';')
        $on = @($partes | Where-Object { $ws.Shapes.Item(($_ -split ':')[0]).Line.ForeColor.RGB -eq 3243501 }).Count
        if ($partes.Count -gt 0 -and $on -eq $partes.Count) { 'ruta encendida' } else { "ruta $on/$($partes.Count)" }
    }
    [void]$xl.Run('Test_Reg', 'AX', 0x80)
    [void]$xl.Run('Test_Reg', 'MDR', 0x2A)
    [void]$xl.Run('Test_Alu', 'ADD', 2, 3)
    $movs = @(
        @('AX', 'CX', $true, '128 | 80h (128)'),
        @('CX', 'DX', $true, '128 | 80h (128)'),
        @('DX', 'REN1', $false, '128 | 80h'),
        @('MDR', 'CX', $false, '42 | 2Ah (42)'),
        @('CX', 'REN2', $false, '42 | 2Ah'),
        @('ALU', 'DX', $false, '5 | 05h (5)'),
        @('DX', 'BX', $false, '5 | 05h (5)'),
        @('CX', 'MDR', $false, '42 | 2Ah')
    )
    foreach ($m in $movs) {
        $res = [string]$xl.Run('Test_Mover', $m[0], $m[1], $m[2])
        $anim = if ($m[2]) { ', animada' } else { '' }
        Comprobar ("{0} > {1}{2}" -f $m[0], $m[1], $anim) ("{0} · {1}" -f $res, (RutaEncendida "$($m[0])>$($m[1])")) ("{0} · ruta encendida" -f $m[3])
    }

    # Log: columnas CX y DX tras BX, y el panel del mapa sigue mostrando la
    # línea formateada (ahora en la columna S)
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    [void]$xl.Run('Test_Correr', 20000)
    $lg = $wb.Worksheets.Item('Log')
    Comprobar 'Columnas del Log' ((1..19 | ForEach-Object { [string]$lg.Cells(1, $_).Value2 }) -join ' ') '# Instr Fase Micro Operación Detalle PC IR MAR MDR AX BX CX DX ZF CF SF OF Línea'
    $ult = $lg.Cells($lg.Rows.Count, 1).End(-4162).Row
    Comprobar 'Log: CX y DX en la última fila' ("CX={0} DX={1}" -f $lg.Cells($ult, 13).Text, $lg.Cells($ult, 14).Text) 'CX=0x00 DX=0x00'
    $linea = [string]$lg.Cells($ult, 19).Value2
    Comprobar 'Log: línea formateada en S' $linea '`[0*Detener el reloj*'
    $tit = $ws.Cells.Find('Log de micro-operaciones')
    Comprobar 'Panel del log = última línea' ([string]$ws.Cells($tit.Row + 1, $tit.Column).Value2) ([WildcardPattern]::Escape($linea))

    if ($Guardar) {
        [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
        $wb.Save()
        Write-Host "`nLibro guardado con el ejemplo 1 cargado."
    }
    $wb.Close($false)
} catch {
    Write-Host "EXCEPCION: $($_.Exception.Message)"
    $mal++
} finally {
    Cerrar-ExcelPropio $ctx
}
Write-Host ("`nRESUMEN: {0} correctas, {1} fallidas" -f $ok, $mal)
if ($mal -gt 0) { exit 1 }
