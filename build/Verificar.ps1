# =====================================================================
#  Verificar.ps1 - batería de pruebas del simulador (sin interfaz).
#  Abre el libro en un Excel propio, visible y minimizado, que se renueva
#  por tramos ($reciclarAntes); ejecuta todas las secciones en orden y
#  termina con un resumen por sección (correctas, fallidas y segundos) y el
#  total. Si una sección lanza una excepción, dice en cuál fue y qué
#  secciones quedaron sin ejecutar: la ejecución queda INCOMPLETA, no es un
#  pase. Código de salida 1 si algo falla o queda sin ejecutar.
#    1. ALU y flags          casos límite de ZF, CF, SF y OF
#    2. Ensamblador          codificación y errores esperados
#    3. Programas            los 3 ejemplos hasta HLT, con su resultado
#    4. Acceso a memoria     contadores de ModAcceso; la pantalla no cuenta
#    5. Registros CX y DX    chips, RESET, rutas del bus y columnas del Log
#    6. ISA (#4)             los 256 bytes frente a un modelo independiente
#    7. Direcciones de 9 bits  000h, 0FFh, 100h y 1FFh, etiqueta en 180h
#    8. Hoja Log             anchos y color de fase (usa las medidas de la 3)
#    9. Código VBA           el del libro es vba/, mayúsculas incluidas
#   10. Memoria virtual      swap de 16 páginas, page-in/out, RESET y LOAD
#   11. RAM en 8 marcos      inspector, rótulos, bordes, tintes y edición
#   12. Tabla de marcos      VPN/P/PFN/D/R/FIFO/LRU del panel (T18)
#   13. Bus externo          ciclos de bus y etiquetas (T12)
#   14. Teclado              cola circular de 8 B en E0h-E7h (T25)
#   15. MMU                  traducción de cada acceso (T19)
#   16. Cachés               L1I, L1D y L2 con la traza de #22 (T23)
#   17. LCD 8x1              búfer de video E8h-EFh y latch (T26)
#   18. Buffers tri-estado   emisores y cargas en cada paso (T13)
#   19. Fallos de página     FIFO y LRU, expulsiones y write-back (T20)
#   20. Paneles de caché     HIT/MISS y tasas; tras la 19 restaura la
#                            animación con [bool] y lo comprueba (T24, T47)
#   21. IN y OUT             E/S por puertos (T27)
#   22. Micro-palabra        horizontal y vertical, contra los buses (T14)
#   23. Cargador virtual     LOAD en el swap y RAM a cero tras RESET (T21)
#   24. Identidad            banda, logo, contraste y vista inicial (T31)
#   25. RESET                write-back antes de vaciar los marcos (T46)
#       (no hay sección 26)
#   27. Reglas de los buses  colisiones inyectadas y programas sin ellas (T15)
#   28. Catálogo             Open, Verify, Load, Save as y Delete (T28); el
#                            reemplazo y el borrado preguntan (EF-19)
#   29. Programas 1 y 2      desborde y cola de 8 y 9 teclas (T29)
#   30. Programa 3           contadores FIFO/LRU calculados en el README (T30)
#   31. Consola              órdenes, alias, colores e historial (T44)
#   32. Formatos de matriz   hexadecimal, binario, decimal y mnemónico (T32)
#   33. Pulido de la matriz  rótulos sin aviso, con control negativo (T33)
#   34. Hoja Teoria          tabla ISA = Doc_IsaMarkdown (T35)
#   35. Avisos de caché      0 avisos tras repintar, con control negativo (T48)
#   36. Vista Memoria        encuadre, zoom, leyenda y 40 repintados (T49)
#   37. Rendimiento          RUN sin animación de cada programa del catálogo,
#                            cronometrado (T36)
#   38. Teclado en pantalla  las 43 teclas y su macro, Caps, Shift y
#                            Backspace, cola llena, vuelta y eco (T51)
#   39. Encendido y apagado  Power: transiciones, RUN en marcha, pendientes,
#                            páginas modificadas, mandos y consola apagados (T53)
#   40. Subconjunto C/C++    traducción a ASM, carga con LOAD y ejecución en
#                            la CPU; errores con su línea (T42)
#   41. Presión del swap     programa 4: 16 páginas con 7 marcos, FIFO y
#                            LRU, write-back, RESET y límites de 1FFh (T54)
#   42. Recorrido de una tecla  programa 5: IN, STORE, página sucia y
#                            write-back al swap, etapa por etapa; con y sin
#                            animación, RESET pendiente y Power (T55)
#   43. Recorridos de caché  programa 6: cada acceso a L1I, L1D, L2 y RAM
#                            frente a la traza razonada, rutas y narración del
#                            nivel real, con y sin animación, invalidaciones,
#                            RESET y Power (T56)
#   44. Demostración         programa 7: teclado, LCD, ALU y flags, buses y
#                            micro-palabra, MMU, cachés, swap y Byte trace;
#                            RESET, Power, el paso de C/C++ y el catálogo
#                            final, con y sin animación (T57)
#   45. Dato viajero         la polilínea de cada ruta sobre sus cables, con
#                            las columnas generadas y un 25 % más anchas, y
#                            aristas vacías o mal formadas (EF-10)
#   46. Bus de control       un indicador por línea: RD, WR, IOR e IOW con el
#                            ciclo de bus, CLK en cada micro-operación y RST
#                            con RESET y Power (EF-11)
#   47. Código y datos       tinte de cada byte por su origen tras LOAD, con
#                            fallos y expulsiones, RESET y edición; leyenda,
#                            PC, marcos, formatos y 100 repintados (EF-13)
#   48. Tabla interactiva    cada fila de la tabla de marcos resalta su página
#                            en el swap y su marco en la RAM, sin cambiar el
#                            estado; apagado y con el siguiente acceso (EF-12)
#   49. Tablas en inglés     ISA, traza y micro-palabra de README_EN.md frente
#                            a sus generadores; las españolas no cambian y
#                            Comprobar-Docs.ps1 pasa (EF-14)
#   51. Editor CRUD          New con y sin cambios, editar y reemplazar un
#                            ejemplo y un programa propio, Delete con
#                            Confirm y Cancel, reabrir, Restore examples
#                            (texto, bytes y orden) y Assemble & Run con y
#                            sin error (EF-19)
#   52. Indirecto por BX     LOAD reg, [BX] y STORE [BX], reg: ISA,
#                            ensamblador, MAR <- BX con su ruta y su buffer,
#                            fallo de página y caché como un acceso directo y
#                            el ejemplo 4 calculado a mano (EF-22)
#   53. Política Reloj       programas 3 y 4 con Clock frente a las tablas
#                            del README (fallos, víctimas, write-back y
#                            manecilla), R borrado al pasar, marco 7 fuera,
#                            panel, RESET y Power (EF-23)
#   54. Lámpara FAULT        una prueba por causa (opcode inválido, E/S sin
#                            dispositivo, PC más allá de FFh, dato ejecutado,
#                            marco 7 directo y con [BX], colisión): lámpara,
#                            celda, fila del Log y CPU detenida; RESET, LOAD
#                            y Power la apagan y el catálogo llega a HLT sin
#                            ella (EF-24)
#   55. Ecuaciones           el texto de las 32 ecuaciones de la micro-palabra
#                            y En_MAR evaluado en cada micro-paso de los 256
#                            opcodes (y [BX]) frente a ControlDerivar; cinco
#                            a mano, control negativo, En_MAR frente al buffer
#                            MARX y los dos README (EF-29)
#  -RecargarVba   reemplaza antes el código VBA con el de ..\vba\
#  -Guardar       al final deja el ejemplo 1 cargado y guarda el libro
#  -Exhaustiva    en la sección 6 ejecuta los 256 bytes en los dos estados
#                 de partida (unos 15 minutos más). Sin él se ejecutan los
#                 opcodes definidos, los saltos en ambos estados, los
#                 reservados y una muestra de inválidos.
#  -Secciones     solo esas secciones, en el orden del script: "9,28-30".
#                 Añade sola la sección de la que depende otra (la 3 antes
#                 de la 8, la 19 antes de la 20 y la 23 antes de la 25) y
#                 respeta los Excel nuevos de $reciclarAntes (EF-17).
#  El resumen final da, por sección, la memoria comprometida del sistema, la
#  privada de Excel y la memoria de GPU compartida de Excel al acabarla (con
#  gráficos integrados, esa memoria sale de la RAM).
# =====================================================================
param(
    [string]$Libro = '',
    [switch]$RecargarVba,
    [switch]$Guardar,
    [switch]$Exhaustiva,
    [string]$Secciones = ''
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
if (-not $Libro) { $Libro = $LibroPorDefecto }

# -Secciones (EF-17): ejecuta una copia de este script con solo esas
# secciones. Cada sección va desde su línea «    Seccion "N. ...» hasta la
# siguiente; el preámbulo y el cierre (desde «    if ($Guardar)») se copian
# enteros. La copia va a %TEMP%, carga Comun.ps1 de este build\ y corre en
# un proceso aparte con los mismos parámetros; su código de salida es el de
# esta ejecución.
if ($Secciones) {
    $lineasScript = (Get-Content -LiteralPath $PSCommandPath -Raw -Encoding UTF8) -split "`r?`n"
    # número de sección -> su primera línea; $numeros, en el orden del script
    # (una hashtable: un diccionario ordenado indexado con un entero daría la
    # posición, no la clave)
    $inicios = @{}; $numeros = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt $lineasScript.Count; $i++) {
        if ($lineasScript[$i] -match '^    Seccion "(\d+)\. ') { $inicios[[int]$Matches[1]] = $i; $numeros.Add([int]$Matches[1]) }
    }
    if ($numeros.Count -eq 0) { throw 'No se reconocen las secciones de Verificar.ps1.' }
    # el cierre se busca tras la última sección: este mismo bloque tiene una
    # línea que empieza igual
    $cierre = -1
    for ($i = $inicios[$numeros[$numeros.Count - 1]]; $i -lt $lineasScript.Count; $i++) {
        if ($lineasScript[$i] -match '^    if \(\$Guardar\) \{') { $cierre = $i; break }
    }
    if ($cierre -lt 0) { throw 'No se reconoce el cierre de Verificar.ps1 (if ($Guardar)).' }
    # lo pedido: números y rangos; un rango puede saltar números que no
    # existen (no hay sección 26), un número suelto no
    $pedidas = @()
    foreach ($trozo in ($Secciones -split ',')) {
        $t = $trozo.Trim()
        if ($t -match '^(\d+)\s*-\s*(\d+)$') {
            $pedidas += @([int]$Matches[1]..[int]$Matches[2] | Where-Object { $inicios.ContainsKey($_) })
        } elseif ($t -match '^\d+$') {
            if (-not $inicios.ContainsKey([int]$t)) { throw "No existe la sección $t. Hay: $($numeros -join ', ')." }
            $pedidas += [int]$t
        } elseif ($t) {
            throw "No entiendo «$t» en -Secciones; usa números y rangos, por ejemplo 9,28-30."
        }
    }
    if ($pedidas.Count -eq 0) { throw "-Secciones no nombra ninguna sección existente." }
    # estado compartido entre secciones (ver $reciclarAntes): la 8 mide el Log
    # que deja la 3, la 20 restaura la animación de la 19 y la 25 usa el
    # editor y el swap de la 23
    $requiere = @{ 8 = 3; 20 = 19; 25 = 23 }
    $elegidas = New-Object System.Collections.Generic.List[int]
    foreach ($n in $pedidas) { if (-not $elegidas.Contains($n)) { $elegidas.Add($n) } }
    foreach ($n in @($elegidas)) {
        if ($requiere.ContainsKey($n) -and -not $elegidas.Contains($requiere[$n])) {
            $elegidas.Add($requiere[$n])
            Write-Host ("Se añade la sección {0}: la {1} depende de ella." -f $requiere[$n], $n)
        }
    }
    $orden = @($numeros | Where-Object { $elegidas.Contains($_) })
    $copia = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $inicios[$numeros[0]]; $i++) {
        $copia.Add(($lineasScript[$i] -replace [regex]::Escape('. "$PSScriptRoot\Comun.ps1"'), ('. "{0}\Comun.ps1"' -f $PSScriptRoot)))
    }
    # la sección 4 define $ws; con -Secciones puede no correr
    $copia.Add("    `$ws = `$wb.Worksheets.Item('Simulador')")
    for ($k = 0; $k -lt $numeros.Count; $k++) {
        if ($orden -notcontains $numeros[$k]) { continue }
        $hasta = if ($k + 1 -lt $numeros.Count) { $inicios[$numeros[$k + 1]] } else { $cierre }
        for ($i = $inicios[$numeros[$k]]; $i -lt $hasta; $i++) { $copia.Add($lineasScript[$i]) }
    }
    for ($i = $cierre; $i -lt $lineasScript.Count; $i++) { $copia.Add($lineasScript[$i]) }
    $tmp = Join-Path $env:TEMP ("Verificar-secciones-{0}.ps1" -f [guid]::NewGuid().ToString('N'))
    [IO.File]::WriteAllText($tmp, ($copia -join "
"), (New-Object System.Text.UTF8Encoding $true))
    Write-Host ("Secciones: {0}" -f ($orden -join ', '))
    $argumentos = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $tmp, '-Libro', $Libro)
    if ($RecargarVba) { $argumentos += '-RecargarVba' }
    if ($Guardar) { $argumentos += '-Guardar' }
    if ($Exhaustiva) { $argumentos += '-Exhaustiva' }
    try {
        & (Get-Process -Id $PID).Path @argumentos
        $codigo = $LASTEXITCODE
    } finally {
        Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue
    }
    exit $codigo
}

$ok = 0; $mal = 0
# resumen por sección (T36): correctas, fallidas y segundos de cada una,
# en el orden en que se ejecutan; $secActual es la que está en marcha
$porSeccion = [ordered]@{}; $secActual = $null; $relojSeccion = $null
$relojTotal = [Diagnostics.Stopwatch]::StartNew(); $inicioRun = Get-Date
$previstas = @([regex]::Matches((Get-Content $PSCommandPath -Raw -Encoding UTF8), '(?m)^    Seccion "(\d+)\. ') | ForEach-Object { $_.Groups[1].Value })
function Comprobar([string]$nombre, [string]$obtenido, [string]$esperado) {
    if ($obtenido -like $esperado) {
        $script:ok++; if ($script:secActual) { $script:porSeccion[$script:secActual].ok++ }
        Write-Host ("  OK    {0,-34} {1}" -f $nombre, $obtenido)
    } else {
        $script:mal++; if ($script:secActual) { $script:porSeccion[$script:secActual].mal++ }
        Write-Host ("  FALLA {0,-34} obtenido [{1}]  esperado [{2}]" -f $nombre, $obtenido, $esperado)
    }
}
# empieza una sección: cierra el reloj de la anterior, escribe el título y,
# si toca, cambia de Excel antes de poner en marcha el reloj
function Seccion([string]$titulo) {
    Cerrar-Seccion
    $script:secActual = $titulo
    $script:porSeccion[$titulo] = @{ ok = 0; mal = 0; s = 0.0; excepcion = ''; memoria = $null }
    Write-Host "`n$titulo"
    if ($script:reciclarAntes -contains [int]($titulo -split '\.')[0]) { Reciclar-Excel }
    $script:relojSeccion = [Diagnostics.Stopwatch]::StartNew()
}
# Excel nuevo antes de estas secciones (T36). Un mismo Excel que repinta el
# mapa durante muchos minutos acaba cayéndose en este equipo (dos veces en
# la sección 21 y una en la 14 el 2026-10-25); por tramos, ninguno pasa de
# unos 9 minutos. Ningún corte separa estado compartido: el Log va de la 3 a
# la 8, la animación de la 19 a la 20 y el editor y el swap de la 23 a la 25
# (39: las secciones nuevas del lote L09, 39-41, en su propio tramo; 42:
# el recorrido de T55, que repinta el mapa animado, en otro; 43: los
# recorridos animados de la caché de T56, en otro; 44: la demostración de
# T57, en otro)
$reciclarAntes = 9, 19, 21, 23, 28, 34, 37, 39, 42, 43, 44, 45, 47, 51, 52, 53, 54, 55
function Reciclar-Excel {
    try { $script:wb.Close($false) } catch { }
    Cerrar-ExcelPropio $script:ctx
    $script:ctx = Nuevo-ExcelPropio -Visible
    $script:xl = $script:ctx.App
    $script:xl.WindowState = -4140    # xlMinimized
    $script:wb = $script:xl.Workbooks.Open($Libro)
    if ($RecargarVba) { Actualizar-Vba $script:wb "$RaizProyecto\vba" }
    if ($script:ws) { $script:ws = $script:wb.Worksheets.Item('Simulador') }
    Write-Host '  (Excel nuevo para este tramo)'
}
function Cerrar-Seccion {
    if ($script:secActual -and $script:relojSeccion) {
        $script:porSeccion[$script:secActual].s = $script:relojSeccion.Elapsed.TotalSeconds
        $script:porSeccion[$script:secActual].memoria = Medir-Memoria
        $script:relojSeccion = $null
    }
}
# Memoria al acabar una sección (EF-17): la comprometida del sistema (GB), la
# privada del Excel de la batería (MB) y su memoria de GPU compartida (MB). Las
# clases de rendimiento de CIM no dependen del idioma de Windows; si una no
# está disponible, su valor queda vacío y la batería sigue.
function Medir-Memoria {
    $m = @{ sistema = $null; excel = $null; gpu = $null }
    try {
        $os = Get-CimInstance Win32_OperatingSystem
        $m.sistema = ($os.TotalVirtualMemorySize - $os.FreeVirtualMemory) / 1MB
    } catch { }
    if ($script:ctx -and $script:ctx.Pid) {
        try { $m.excel = (Get-Process -Id $script:ctx.Pid -ErrorAction Stop).PrivateMemorySize64 / 1MB } catch { }
        try {
            $suma = 0.0; $hay = $false
            foreach ($g in @(Get-CimInstance Win32_PerfFormattedData_GPUPerformanceCounters_GPUProcessMemory -ErrorAction Stop)) {
                if ($g.Name -like ("pid_{0}_*" -f $script:ctx.Pid)) { $suma += [double]$g.SharedUsage; $hay = $true }
            }
            if ($hay) { $m.gpu = $suma / 1MB }
        } catch { }
    }
    return $m
}
function Texto-Memoria($m) {
    if ($null -eq $m) { return '{0,9} {1,9} {2,8}' -f '', '', '' }
    $a = if ($null -ne $m.sistema) { '{0:N1}' -f $m.sistema } else { '-' }
    $b = if ($null -ne $m.excel) { '{0:N0}' -f $m.excel } else { '-' }
    $c = if ($null -ne $m.gpu) { '{0:N0}' -f $m.gpu } else { '-' }
    return '{0,9} {1,9} {2,8}' -f $a, $b, $c
}

# Excel visible y minimizado, no oculto (T36): con la ventana oculta el
# driver gráfico acumula memoria confirmada al repintar el mapa (el
# ejemplo 1, +1,25 GB oculto frente a +0,11 GB minimizado, 2026-10-25) y
# la batería completa agotaba la del equipo hacia la sección 21
$ctx = Nuevo-ExcelPropio -Visible
$xl = $ctx.App
$xl.WindowState = -4140    # xlMinimized
try {
    $wb = $xl.Workbooks.Open($Libro)
    if ($RecargarVba) { Actualizar-Vba $wb "$RaizProyecto\vba"; Write-Host 'VBA recargado desde ..\vba' }

    Seccion "1. ALU y flags"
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

    Seccion "2. Ensamblador"
    $lineas = @(
        @('MOV AX, 5',          'OK 2 bytes | bytes: 10 05'),
        @('MOV BX, 0FFh',       'OK 2 bytes | bytes: 11 FF'),
        @('MOV AX, BX',         'OK 1 bytes | bytes: 14'),
        @('ADD BX, AX',         'OK 1 bytes | bytes: 37'),
        @('SUB AX, 1010b',      'OK 2 bytes | bytes: 40 0A'),
        @('LOAD AX, [80h]',     'OK 2 bytes | bytes: 20 80'),
        @('MOV AX, [0x81]',     'OK 2 bytes | bytes: 20 81'),
        @('STORE [82h], BX',    'OK 2 bytes | bytes: 29 82'),
        @('MOV [83h], AX',      'OK 2 bytes | bytes: 28 83'),
        @('INC AX',             'OK 1 bytes | bytes: 60'),
        @('NOT BX',             'OK 1 bytes | bytes: 69'),
        @('CMP BX, 0',          'OK 2 bytes | bytes: 51 00'),
        # cuatro registros (ejemplos del diseño de #4 con A8 = 0)
        @('LOAD AX, [080h]',    'OK 2 bytes | bytes: 20 80'),
        @('LOAD CX, [0A0h]',    'OK 2 bytes | bytes: 22 A0'),
        @('STORE [0FFh], DX',   'OK 2 bytes | bytes: 2B FF'),
        @('MOV DX, CX',         'OK 1 bytes | bytes: 1F'),
        @('ADD BX, 05h',        'OK 2 bytes | bytes: 31 05'),
        @('MOV CX, 7',          'OK 2 bytes | bytes: 12 07'),
        @('SUB CX, DX',         'OK 1 bytes | bytes: 4C'),
        @('CMP DX, AX',         'OK 1 bytes | bytes: 5D'),
        @('XOR CX, AX',         'OK 1 bytes | bytes: 9A'),
        @('AND DX, 0Fh',        'OK 2 bytes | bytes: 73 0F'),
        @('INC CX',             'OK 1 bytes | bytes: 62'),
        @('DEC DX',             'OK 1 bytes | bytes: 67'),
        @('NOT CX',             'OK 1 bytes | bytes: 6A'),
        @('mov cx, [0x90]',     'OK 2 bytes | bytes: 22 90'),
        @('MOV [91h], DX',      'OK 2 bytes | bytes: 2B 91'),
        # direcciones de datos de 9 bits: A8 en el bit 2 del opcode (#11)
        @('LOAD CX, [1A0h]',    'OK 2 bytes | bytes: 26 A0'),
        @('STORE [1FFh], DX',   'OK 2 bytes | bytes: 2F FF'),
        @('LOAD AX, [100h]',    'OK 2 bytes | bytes: 24 00'),
        @('MOV [180h], BX',     'OK 2 bytes | bytes: 2D 80'),
        @('MOV DX, [0x1FF]',    'OK 2 bytes | bytes: 27 FF'),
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
        @('LOAD AX, 5',         'ERR*no soportada*'),
        @('MOV CX, CX',         'ERR*no soportada*'),
        @('INC EX',             'ERR*necesita un registro*EX*'),
        @('DX: HLT',            'ERR*reservado*DX*'),
        @('cx: HLT',            'ERR*reservado*cx*'),
        @('LOAD AX, [200h]',    'ERR*1FFh*'),
        @('MOV AX, [-1]',       'ERR*negativa*'),
        @('JMP 100h',           'ERR*000h-0FFh*')
    )
    foreach ($l in $lineas) { Comprobar $l[0] ([string]$xl.Run('Test_Linea', $l[0])) $l[1] }

    Seccion "3. Programas de ejemplo (corren hasta HLT)"
    $progs = @(
        @('1. Multiplicación por sumas sucesivas', 0x82, 15, 'M[82h] = PROD = 5 x 3'),
        @('2. c = a + b (diapositiva C++ y ASM)', 0x82, 8, 'M[82h] = C = 5 + 3'),
        @('3. Mayor de dos números (CMP + JC)', 0x82, 42, 'M[82h] = max(23, 42)')
    )
    # (T57: los ejemplos 4 y 5 salieron del catálogo; sus bucles y el
    # desborde los cubren los programas 1 y 2, secciones 29 y 37)
    # ancho que necesitan los textos de una columna del Log: se copian a la
    # columna Z, se ajusta y se lee su ancho (la sección 8 lo compara)
    $lgHoja = $wb.Worksheets.Item('Log')
    $necesario = @{ E = 0.0; F = 0.0; S = 0.0 }
    function AnchoNecesario([string]$col) {
        $ult = $lgHoja.Cells($lgHoja.Rows.Count, 1).End(-4162).Row
        if ($ult -lt 2) { return 0.0 }
        $lgHoja.Range("Z2:Z$ult").Value2 = $lgHoja.Range("${col}2:${col}$ult").Value2
        [void]$lgHoja.Columns(26).AutoFit()
        $w = [double]$lgHoja.Columns(26).ColumnWidth
        [void]$lgHoja.Range('Z:Z').ClearContents()
        $lgHoja.Columns(26).ColumnWidth = $lgHoja.StandardWidth
        return $w
    }
    foreach ($p in $progs) {
        $carga = [string]$xl.Run('Test_Cargar', $p[0])
        $corr = [string]$xl.Run('Test_Correr', 20000)
        $v = [int]$xl.Run('Test_MemV', $p[1])
        Write-Host ("  {0}`n        carga: {1}`n        fin:   {2}" -f $p[0], $carga, $corr)
        Comprobar $p[3] ("{0}{1}" -f $v, $(if ($corr -like 'HALT*') { '' } else { ' (sin HLT)' })) ([string]$p[2])
        foreach ($col in 'E', 'F', 'S') { $necesario[$col] = [Math]::Max($necesario[$col], (AnchoNecesario $col)) }
    }

    Seccion "4. Interfaz de acceso a memoria"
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

    Seccion "5. Registros CX y DX"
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

    Seccion "6. ISA de cuatro registros (diseño de #4)"
    # Modelo independiente, escrito desde las reglas de #4 (no lee ModISA):
    # nibble alto = operación y nibble bajo = modo; pares reg, reg con
    # k = nibble - 4, destino = k \ 3 y fuente = k mod 3 (+1 si >= destino).
    # LOAD/STORE: bit 2 = A8 (dirección de 9 bits). E/S (#27): B0h-B3h IN
    # reg, [KBD] y B4h-B7h OUT [LCD], reg, de 1 byte y sin flags. Indirecto
    # por BX (EF-22): C0h-C3h LOAD reg, [BX] y C8h-CBh STORE [BX], reg, de 1
    # byte, con la dirección = BX (A8 = 0); Test_Instr pone el dato también
    # en esa dirección (si no pisa la instrucción, bytes 0-2).
    $REG = @('AX', 'BX', 'CX', 'DX')
    $DOS = @{ 1 = 'MOV'; 3 = 'ADD'; 4 = 'SUB'; 5 = 'CMP'; 7 = 'AND'; 8 = 'OR'; 9 = 'XOR' }
    $SALTOS = @('JMP', 'JZ', 'JNZ', 'JC', 'JNC', 'JS', 'JNS')
    function Hx([int]$v) { '{0:X2}h' -f ($v -band 0xFF) }
    function HxV([int]$v) { '{0:X3}h' -f ($v -band 0x1FF) }
    # mn, destino, fuente (registro, IMM o MEM) y bytes; $null si no está definido
    function ModeloIsa([int]$op) {
        $hi = $op -shr 4; $lo = $op -band 0xF
        if ($op -eq 0) { return @{ mn = 'HLT'; d = ''; s = ''; n = 1 } }
        if ($op -eq 1) { return @{ mn = 'NOP'; d = ''; s = ''; n = 1 } }
        if ($DOS.ContainsKey($hi)) {
            if ($lo -le 3) { return @{ mn = $DOS[$hi]; d = $REG[$lo]; s = 'IMM'; n = 2 } }
            $k = $lo - 4; $di = ($k - $k % 3) / 3; $si = $k % 3
            if ($si -ge $di) { $si++ }
            return @{ mn = $DOS[$hi]; d = $REG[$di]; s = $REG[$si]; n = 1 }
        }
        if ($hi -eq 2 -and $lo -le 7) { return @{ mn = 'LOAD'; d = $REG[$lo % 4]; s = 'MEM'; n = 2; a8 = ($lo -band 4) * 64 } }
        if ($hi -eq 2) { return @{ mn = 'STORE'; d = 'MEM'; s = $REG[$lo % 4]; n = 2; a8 = ($lo -band 4) * 64 } }
        if ($hi -eq 6 -and $lo -le 11) { return @{ mn = @('INC', 'DEC', 'NOT')[($lo - $lo % 4) / 4]; d = $REG[$lo % 4]; s = ''; n = 1 } }
        if ($hi -eq 0xA -and $lo -le 6) { return @{ mn = $SALTOS[$lo]; d = 'DIR'; s = ''; n = 2 } }
        if ($hi -eq 0xB -and $lo -le 3) { return @{ mn = 'IN'; d = $REG[$lo]; s = 'KBD'; n = 1 } }
        if ($hi -eq 0xB -and $lo -le 7) { return @{ mn = 'OUT'; d = 'LCD'; s = $REG[$lo - 4]; n = 1 } }
        if ($hi -eq 0xC -and $lo -le 3) { return @{ mn = 'LOAD'; d = $REG[$lo]; s = 'BXI'; n = 1 } }
        if ($hi -eq 0xC -and $lo -ge 8 -and $lo -le 11) { return @{ mn = 'STORE'; d = 'BXI'; s = $REG[$lo - 8]; n = 1 } }
        return $null
    }
    function TextoModelo([int]$op, [int]$arg) {
        $m = ModeloIsa $op
        if (-not $m) { return "DB $(Hx $op)" }
        if ($m.mn -eq 'HLT' -or $m.mn -eq 'NOP') { return $m.mn }
        if ($m.mn -eq 'LOAD' -and $m.s -eq 'BXI') { return "LOAD $($m.d), [BX]" }
        if ($m.mn -eq 'STORE' -and $m.d -eq 'BXI') { return "STORE [BX], $($m.s)" }
        if ($m.mn -eq 'LOAD') { return "LOAD $($m.d), [$(HxV ($m.a8 + $arg))]" }
        if ($m.mn -eq 'STORE') { return "STORE [$(HxV ($m.a8 + $arg))], $($m.s)" }
        if ($m.mn -eq 'IN') { return "IN $($m.d), [KBD]" }
        if ($m.mn -eq 'OUT') { return "OUT [LCD], $($m.s)" }
        if ($m.d -eq 'DIR') { return "$($m.mn) $(Hx $arg)" }
        if ($m.s -eq 'IMM') { return "$($m.mn) $($m.d), $(Hx $arg)" }
        if ($m.s) { return "$($m.mn) $($m.d), $($m.s)" }
        return "$($m.mn) $($m.d)"
    }
    # estado tras ejecutar una instrucción, en el formato de Test_Instr
    function EjecutarModelo([int]$op, [int]$arg, [int[]]$r0, [string]$f0, [int]$dato) {
        $r = @{ AX = $r0[0]; BX = $r0[1]; CX = $r0[2]; DX = $r0[3] }
        $zf = [int][string]$f0[0]; $cf = [int][string]$f0[1]; $sf = [int][string]$f0[2]; $of = [int][string]$f0[3]
        $mem = $dato; $alto = '-'; $pc = 1
        $m = ModeloIsa $op
        # [BX]: el dato está en la dirección BX, salvo que caiga en los bytes
        # 0-2 de la instrucción (op, arg y 00h)
        $bxDir = $r0[1] -band 0xFF
        $enBx = if ($bxDir -eq 0) { $op } elseif ($bxDir -eq 1) { $arg } elseif ($bxDir -eq 2) { 0 } else { $dato }
        if ($m -and ($m.s -eq 'BXI' -or $m.d -eq 'BXI')) { $mem = $enBx }
        if (-not $m) { $alto = 'HLT' }
        else {
            $pc = $m.n
            $x = if ($REG -contains $m.d) { $r[$m.d] } else { 0 }
            $y = if ($m.s -eq 'IMM') { $arg } elseif ($REG -contains $m.s) { $r[$m.s] } else { 0 }
            $res = $null
            # LOAD/STORE usan la dirección 090h o 190h (A8): sin MMU, las dos
            # caen en la celda 90h, que es la que guarda $dato / $mem
            switch ($m.mn) {
                'HLT' { $alto = 'HLT' }
                'MOV' { $r[$m.d] = $y }
                'LOAD' { $r[$m.d] = if ($m.s -eq 'BXI') { $enBx } else { $dato } }
                'STORE' { $mem = $r[$m.s] }
                'ADD' { $t = $x + $y; $res = $t -band 0xFF; $cf = [int]($t -gt 255); $of = [int]((($x -bxor $res) -band ($y -bxor $res) -band 0x80) -ne 0) }
                { $_ -eq 'SUB' -or $_ -eq 'CMP' } { $res = ($x - $y + 256) -band 0xFF; $cf = [int]($x -lt $y); $of = [int]((($x -bxor $y) -band ($x -bxor $res) -band 0x80) -ne 0) }
                'AND' { $res = $x -band $y; $cf = 0; $of = 0 }
                'OR' { $res = $x -bor $y; $cf = 0; $of = 0 }
                'XOR' { $res = $x -bxor $y; $cf = 0; $of = 0 }
                'INC' { $res = ($x + 1) -band 0xFF; $of = [int]($x -eq 0x7F) }
                'DEC' { $res = ($x + 255) -band 0xFF; $of = [int]($x -eq 0x80) }
                'NOT' { $r[$m.d] = (-bnot $x) -band 0xFF }
                # Test_Instr empieza con la cola de teclado vacía: IN da 00h;
                # OUT solo escribe en el LCD
                'IN' { $r[$m.d] = 0 }
            }
            if ($null -ne $res) {
                $zf = [int]($res -eq 0); $sf = [int](($res -band 0x80) -ne 0)
                if ($m.mn -ne 'CMP') { $r[$m.d] = $res }
            }
            if ($m.d -eq 'DIR') {
                $toma = switch ($m.mn) {
                    'JMP' { $true } 'JZ' { $zf -eq 1 } 'JNZ' { $zf -eq 0 } 'JC' { $cf -eq 1 }
                    'JNC' { $cf -eq 0 } 'JS' { $sf -eq 1 } 'JNS' { $sf -eq 0 }
                }
                if ($toma) { $pc = $arg }
            }
        }
        return ('{0} {1} {2} {3}|{4}{5}{6}{7}|{8}|{9}|{10}' -f $r.AX, $r.BX, $r.CX, $r.DX, $zf, $cf, $sf, $of, (Hx $pc), (Hx $mem), $alto)
    }

    # desensamblado de los 256 bytes frente al modelo
    $definidos = @(0..255 | Where-Object { ModeloIsa $_ })
    $reservados = @(0..255 | Where-Object { [string]$xl.Run('IsaReservado', $_) -ne '' })
    Comprobar 'Opcodes del diseño' ("{0} ejecutables + {1} reservados = {2}; {3} inválidos" -f $definidos.Count, $reservados.Count, ($definidos.Count + $reservados.Count), (256 - $definidos.Count - $reservados.Count)) '165 ejecutables + 0 reservados = 165; 91 inválidos'
    $difs = @(0..255 | Where-Object { [string]$xl.Run('Test_Texto', $_, 0x90) -cne (TextoModelo $_ 0x90) })
    Comprobar 'Desensamblado de los 256 bytes' ("{0} diferencias{1}" -f $difs.Count, $(if ($difs) { ' (primera ' + (Hx $difs[0]) + ': ' + $xl.Run('Test_Texto', $difs[0], 0x90) + ')' })) '0 diferencias'

    # ida y vuelta: desensamblar y volver a ensamblar da los mismos bytes
    Comprobar 'Ida y vuelta de los 256 bytes' ([string]$xl.Run('Test_IdaVuelta')) 'iguales=256 de 256'

    # bytes ejecutados con los microprogramas reales frente al modelo, en dos
    # estados de partida (los saltos se toman en uno y no en el otro). Cada
    # micro-operación cuesta ~0,1 s, así que por defecto el estado B solo
    # repite los saltos y de los inválidos se toma una muestra
    $opsSalto = @(0xA0..0xA6)
    $invalidos = if ($Exhaustiva) { @() } else { @(0x02, 0x0F, 0x6C, 0x6F, 0xA7, 0xAF, 0xB8, 0xC4, 0xCC, 0xFF) }
    $estados = @(
        @{ regs = @(200, 60, 127, 128); fl = '1010'; ops = $(if ($Exhaustiva) { @(0..255) } else { $definidos + $invalidos }) },
        @{ regs = @(1, 255, 0, 129); fl = '0101'; ops = $(if ($Exhaustiva) { @(0..255) } else { $opsSalto }) }
    )
    foreach ($e in $estados) {
        $txtRegs = $e.regs -join ','
        $malos = @($e.ops | Where-Object { [string]$xl.Run('Test_Instr', $_, 0x90, $txtRegs, $e.fl, 0x5A) -ne (EjecutarModelo $_ 0x90 $e.regs $e.fl 0x5A) })
        $nota = if ($malos) { ' (primero ' + (Hx $malos[0]) + ': ' + $xl.Run('Test_Instr', $malos[0], 0x90, $txtRegs, $e.fl, 0x5A) + ' / modelo ' + (EjecutarModelo $malos[0] 0x90 $e.regs $e.fl 0x5A) + ')' } else { '' }
        Comprobar ("Ejecución ({0}; {1})" -f $txtRegs, $e.fl) ("{0} de {1}{2}" -f ($e.ops.Count - $malos.Count), $e.ops.Count, $nota) ("{0} de {0}" -f $e.ops.Count)
    }
    # IN y OUT (#27) ya no se detienen como reservados: los ocho se ejecutan
    $esT27 = @(0xB0..0xB7 | Where-Object { ([string]$xl.Run('Test_Instr', $_, 0x90, '1,2,3,4', '0000', 0)) -notlike '*HLT' })
    Comprobar 'IN y OUT se ejecutan' ("{0} de 8" -f $esT27.Count) '8 de 8'

    # casos límite de la sección 1 repetidos con CX y DX como operandos
    $casosCxDx = @(
        @('ADD CX, DX  200+60 (acarreo)',  0x3C, 0,   '0,0,200,60',  '0000', '0 0 4 60|0100|01h|5Ah|-'),
        @('ADD DX, CX  100+30 (OF)',       0x3F, 0,   '0,0,30,100',  '0000', '0 0 30 130|0011|01h|5Ah|-'),
        @('ADD CX, 1   255+1',             0x32, 1,   '0,0,255,0',   '0000', '0 0 0 0|1100|02h|5Ah|-'),
        @('SUB DX, CX  42-42 (cero)',      0x4F, 0,   '0,0,42,42',   '0000', '0 0 42 0|1000|01h|5Ah|-'),
        @('SUB CX, DX  5-7 (préstamo)',    0x4C, 0,   '0,0,5,7',     '0000', '0 0 254 7|0110|01h|5Ah|-'),
        @('SUB DX, 1   128-1 (OF)',        0x43, 1,   '0,0,0,128',   '0000', '0 0 0 127|0001|02h|5Ah|-'),
        @('CMP CX, DX  23-42',             0x5C, 0,   '0,0,23,42',   '0000', '0 0 23 42|0110|01h|5Ah|-'),
        @('INC CX  127 (OF, CF intacto)',  0x62, 0,   '0,0,127,0',   '0100', '0 0 128 0|0111|01h|5Ah|-'),
        @('INC DX  255 (CF intacto)',      0x63, 0,   '0,0,0,255',   '0100', '0 0 0 0|1100|01h|5Ah|-'),
        @('DEC CX  128 (OF)',              0x66, 0,   '0,0,128,0',   '0100', '0 0 127 0|0101|01h|5Ah|-'),
        @('AND DX, CX  F0h,0Fh',           0x7F, 0,   '0,0,15,240',  '0000', '0 0 15 0|1000|01h|5Ah|-'),
        @('XOR CX, 0Fh FFh,0Fh',           0x92, 15,  '0,0,255,0',   '0000', '0 0 240 0|0010|02h|5Ah|-'),
        @('OR DX, AX   01h,80h',           0x8D, 0,   '128,0,0,1',   '0000', '128 0 0 129|0010|01h|5Ah|-'),
        @('NOT CX  0Fh (no toca flags)',   0x6A, 0,   '0,0,15,0',    '1010', '0 0 240 0|1010|01h|5Ah|-')
    )
    foreach ($c in $casosCxDx) { Comprobar $c[0] ([string]$xl.Run('Test_Instr', $c[1], $c[2], $c[3], $c[4], 0x5A)) $c[5] }

    Seccion "7. Direcciones de datos de 9 bits"
    # STORE y LOAD de ida y vuelta en los extremos de cada mitad del espacio
    # virtual; el bit A8 aparece en los opcodes (28h/2Ch, 21h/25h)
    foreach ($va in 0x000, 0x0FF, 0x100, 0x1FF) {
        $dirTxt = '{0:X3}h' -f $va
        $a8 = if ($va -ge 0x100) { 4 } else { 0 }
        $res = [string]$xl.Run('Test_Programa', "MOV AX, 5Ah|STORE [$dirTxt], AX|LOAD BX, [$dirTxt]|HLT", 200)
        $obt = "{0} | {1} | {2} | M={3}" -f $res, $xl.Run('Test_Editor', 2), $xl.Run('Test_Editor', 3), $xl.Run('Test_MemV', $va)
        $esp = "OK | AX=90 BX=90 CX=0 DX=0 ZF=0 CF=0 SF=0 OF=0 HLT | 002 | {0:X2} {1:X2} | 004 | {2:X2} {1:X2} | M=90" -f (0x28 + $a8), ($va -band 0xFF), (0x21 + $a8)
        Comprobar "STORE y LOAD en $dirTxt" $obt $esp
    }
    # una etiqueta en 180h usada por LOAD: el dato va a la página 12 del swap
    $res = [string]$xl.Run('Test_Programa', 'LOAD AX, [V]|HLT|ORG 180h|V: DB 7', 200)
    Comprobar 'Etiqueta en 180h' ("{0} | {1} | {2}" -f $res, $xl.Run('Test_Editor', 1), $xl.Run('Test_Editor', 4)) 'OK | AX=7 BX=0 CX=0 DX=0 * HLT | 000 | 24 80 | 180 | 07'
    $lg = $wb.Worksheets.Item('Log')
    $marLog = @(2..($lg.Cells($lg.Rows.Count, 1).End(-4162).Row) | ForEach-Object { [string]$lg.Cells($_, 9).Text }) -contains '0x180'
    Comprobar 'Log: MAR con 9 bits' "0x180 en la columna MAR: $marLog" '0x180 en la columna MAR: True'
    [void]$xl.Run('MemVentana', 0x180)
    Comprobar 'Ventana de memoria en 180h' ("{0} {1}" -f $ws.Shapes.Item('MEMW_D4').TextFrame2.TextRange.Text, $ws.Shapes.Item('MEMW_H4').TextFrame2.TextRange.Text) '180h 07'
    Comprobar 'Chip del MAR con 9 bits' ([string]$xl.Run('Test_Reg', 'MAR', 0x1A0)) '416 | 1A0h'
    # la página 12 (180h) entró en el marco libre 1: su celda es la 20h (#20)
    [void]$xl.Run('MemInspeccionar', 0x20)
    Comprobar 'Inspector: direcciones virtuales' ([string]$ws.Range('INSP_DIR').Value2) '*VA 180h'
    $dis = @(@(0x20, 0x80), @(0x26, 0xA0), @(0x2F, 0xFF)) | ForEach-Object { [string]$xl.Run('Test_Texto', $_[0], $_[1]) }
    Comprobar 'Desensamblado con A8' ($dis -join ' / ') 'LOAD AX, `[080h`] / LOAD CX, `[1A0h`] / STORE `[1FFh`], DX'
    # errores: fuera del espacio y código fuera de 000h-0FFh (0A0h y 1A0h ya
    # no comparten celda: el cargador escribe en el swap, #21, sección 23)
    $errores = @(
        @('ORG 1FFh + DB 1, 2',          'ORG 1FFh|DB 1, 2',                    'ERR*1FFh*'),
        @('Código en 100h',              'ORG 100h|HLT',                        'ERR*000h-0FFh*')
    )
    foreach ($er in $errores) { Comprobar $er[0] ([string]$xl.Run('Test_Programa', $er[1], 200)) $er[2] }

    Seccion "8. Hoja Log (anchos y colores de fase)"
    # E, F y S caben en una línea con los textos más largos de los tres
    # ejemplos (medidos en la sección 3); S queda dentro de su banda, que
    # sigue hasta la micro-palabra (A:V, T14)
    $nombresCol = @{ E = 'Operación'; F = 'Detalle'; S = 'Línea' }
    foreach ($col in 'E', 'F', 'S') {
        $ancho = [double]$lgHoja.Columns($col).ColumnWidth
        $cabe = if ($necesario[$col] -le $ancho) { 'cabe' } else { 'se recorta' }
        Comprobar ("Log: {0} ({1}) sin recortes" -f $col, $nombresCol[$col]) ("{0} (necesita {1:N1}, tiene {2:N1})" -f $cabe, $necesario[$col], $ancho) 'cabe*'
    }
    Comprobar 'Log: banda y cabecera hasta V' ("{0} / {1}" -f $lgHoja.Range('A1:V1').Interior.Color, $lgHoja.Range('V1').Interior.Color) ("{0} / {0}" -f $lgHoja.Range('A1').Interior.Color)
    # color de fase en todas las filas, pares e impares: 60 micro-pasos del
    # ejemplo 1 (FETCH, DECODE, EXECUTE y STORE)
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Test_Correr', 60)
    $colorFase = @{ FETCH = 0xB6752E; DECODE = 0x1F79B7; EXECUTE = 0xA04F6B; STORE = 0x327D3F }   # BGR de 2E75B6, B7791F, 6B4FA0, 3F7D32
    $bien = 0; $pares = 0
    for ($f = 2; $f -le 61; $f++) {
        $c = $lgHoja.Cells($f, 3)
        if ($c.DisplayFormat.Font.Color -eq $colorFase[[string]$c.Value2]) { $bien++; if ($f % 2 -eq 0) { $pares++ } }
    }
    Comprobar 'Log: color de fase en cada fila' ("{0} de 60 ({1} de 30 pares)" -f $bien, $pares) '60 de 60 (30 de 30 pares)'

    Seccion "9. Código VBA del libro frente a vba/ (mayúsculas incluidas)"
    # El editor de VBA da a cada nombre las mismas mayúsculas en todo el
    # proyecto: un parámetro llamado t hacía que la función T() se guardara
    # como t(). Se compara cada módulo del libro con su fuente, línea a línea
    # y distinguiendo mayúsculas (sin las líneas Attribute, que no se cargan).
    $vbp = $wb.VBProject
    $fuentes = [ordered]@{}
    foreach ($arch in Get-ChildItem "$RaizProyecto\vba" -Filter 'Mod*.bas' | Sort-Object Name) {
        $fuentes[$arch.BaseName] = @{ ruta = $arch.FullName; comp = $vbp.VBComponents.Item($arch.BaseName) }
    }
    foreach ($c in $vbp.VBComponents) {
        if ($c.Type -ne 100) { continue }
        $nomDoc = $null
        try { $nomDoc = [string]$c.Properties.Item('Name').Value } catch {}
        if ($nomDoc -eq 'Simulador') { $fuentes['HojaSimulador'] = @{ ruta = "$RaizProyecto\vba\HojaSimulador.cls.txt"; comp = $c } }
        if ($c.Name -eq $wb.CodeName) { $fuentes['ThisWorkbook'] = @{ ruta = "$RaizProyecto\vba\ThisWorkbook.cls.txt"; comp = $c } }
    }
    function SinBlancosFinales($lista) {
        $n = $lista.Count
        while ($n -gt 0 -and ([string]$lista[$n - 1]).Trim() -eq '') { $n-- }
        if ($n -eq 0) { return , @() }
        return , @($lista[0..($n - 1)])
    }
    # Cada línea distinta se clasifica por las palabras que cambian. Si es
    # algo más que mayúsculas, falla. Si solo cambian mayúsculas, también:
    # T aparte, y cualquier otra palabra porque dos identificadores comparten
    # nombre (las seis colisiones antiguas, Color, Desc, Flags, Nombre,
    # Ocupado y Valor, se renombraron en #61 y no deben volver).
    $conT = @(); $otrasLineas = @(); $colisiones = @{}; $lineasColision = @()
    foreach ($nom in $fuentes.Keys) {
        $fuente = SinBlancosFinales @(Get-Content $fuentes[$nom].ruta -Encoding UTF8 | Where-Object { $_ -notmatch '^Attribute\s+VB_' })
        $cm = $fuentes[$nom].comp.CodeModule
        $enLibro = SinBlancosFinales @(if ($cm.CountOfLines -gt 0) { $cm.Lines(1, $cm.CountOfLines) -split "
" })
        if ($fuente.Count -ne $enLibro.Count) { $otrasLineas += ('{0}: {1} líneas en vba/ y {2} en el libro' -f $nom, $fuente.Count, $enLibro.Count) }
        for ($i = 0; $i -lt [Math]::Min($fuente.Count, $enLibro.Count); $i++) {
            if ([string]$fuente[$i] -ceq [string]$enLibro[$i]) { continue }
            $donde = '{0}:{1}' -f $nom, ($i + 1)
            if ([string]$fuente[$i] -ne [string]$enLibro[$i]) { $otrasLineas += "$donde «$(([string]$enLibro[$i]).Trim())»"; continue }
            $pa = [regex]::Matches($fuente[$i], '\w+'); $pb = [regex]::Matches($enLibro[$i], '\w+')
            for ($k = 0; $k -lt $pa.Count; $k++) {
                if ($pa[$k].Value -ceq $pb[$k].Value) { continue }
                if ($pa[$k].Value -eq 't') { $conT += "$donde «$(([string]$enLibro[$i]).Trim())»"; continue }
                $w = '{0} > {1}' -f $pa[$k].Value, $pb[$k].Value
                $colisiones[$w] = 1 + $colisiones[$w]
                if ($lineasColision -notcontains $donde) { $lineasColision += $donde }
            }
        }
    }
    Comprobar ("T() conserva su nombre ({0} módulos)" -f $fuentes.Count) ("{0} líneas con t{1}" -f $conT.Count, $(if ($conT) { ': ' + (($conT | Select-Object -First 3) -join ' | ') })) '0 líneas con t'
    Comprobar 'Sin otras diferencias que mayúsculas' ("{0}{1}" -f $otrasLineas.Count, $(if ($otrasLineas) { ': ' + (($otrasLineas | Select-Object -First 3) -join ' | ') })) '0'
    # cada grafía de vba/ que el libro cambia, con sus apariciones, y las
    # primeras líneas afectadas
    $resumenColisiones = ($colisiones.Keys | Sort-Object | ForEach-Object { '{0} ({1})' -f $_, $colisiones[$_] }) -join ', '
    Comprobar 'Mismas mayúsculas en cada nombre' ("{0} líneas{1}" -f $lineasColision.Count, $(if ($lineasColision) { ": $resumenColisiones | " + (($lineasColision | Select-Object -First 3) -join ' ') })) '0 líneas'

    Seccion "10. Memoria virtual y swap (512 B en 16 páginas)"
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    $grid = $ws.Range('SWAP_GRID')
    # primer y último byte de las páginas 0, 7, 8 y 15: el byte del swap, su
    # celda del panel (fila = VA \ 16) y la dirección de esa fila a la izquierda
    foreach ($va in 0x000, 0x01F, 0x0E0, 0x0FF, 0x100, 0x11F, 0x1E0, 0x1FF) {
        $val = ($va * 7 + 0x35) -band 0xFF
        [void]$xl.Run('SwapEscribir', $va, $val)
        $celda = $grid.Cells([int][Math]::Floor($va / 16) + 1, ($va % 16) + 1)
        $rotulo = [string]$celda.Offset(0, -($va % 16) - 1).Text
        Comprobar ("Swap {0:X3}h (página {1})" -f $va, [int][Math]::Floor($va / 32)) ("{0} | celda {1} | fila {2}" -f $xl.Run('SwapLeer', $va), $celda.Text, $rotulo) ("{0} | celda {0:X2} | fila {1:X3}" -f $val, ($va - $va % 16))
    }
    # page-in y page-out: la página 9 (120h-13Fh) pasa al marco 2, la CPU
    # cambia un byte, vuelve al swap y entra de nuevo en el marco 5
    $patron = @(0..31 | ForEach-Object { ($_ * 9 + 1) -band 0xFF })
    for ($k = 0; $k -lt 32; $k++) { [void]$xl.Run('SwapEscribir', 0x120 + $k, $patron[$k]) }
    [void]$xl.Run('SwapPaginaAMarco', 9, 2)
    $marco2 = (0..31 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('Test_Mem', 0x40 + $_) }) -join ' '
    Comprobar 'Page-in: página 9 en el marco 2' $marco2 (($patron | ForEach-Object { '{0:X2}' -f $_ }) -join ' ')
    [void]$xl.Run('MemWrite', 0x45, 0xAA)
    [void]$xl.Run('SwapMarcoAPagina', 2, 9)
    [void]$xl.Run('SwapPaginaAMarco', 9, 5)
    $conCambio = @($patron); $conCambio[5] = 0xAA
    $marco5 = (0..31 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('Test_Mem', 0xA0 + $_) }) -join ' '
    Comprobar 'Page-out y page-in: el cambio sobrevive' $marco5 (($conCambio | ForEach-Object { '{0:X2}' -f $_ }) -join ' ')
    # marca de residencia en el panel: página 9 en el marco 5
    [void]$xl.Run('SwapMarcarResidente', 9, 5)
    $resPag9 = $ws.Range('SWAP_RES').Cells(19, 1)
    Comprobar 'Residencia de la página 9' ("{0} | {1}" -f $xl.Run('SwapResidente', 9), ($resPag9.Text -replace "`n", ' ')) '5 | P9 M5'
    # RESET conserva el swap y deja todas las páginas fuera de la RAM (T05)
    [void]$xl.Run('Btn_Reset')
    Comprobar 'RESET conserva el swap' ("{0:X2} {1:X2} | {2} | {3}" -f $xl.Run('SwapLeer', 0x125), $xl.Run('SwapLeer', 0x1FF), $xl.Run('SwapResidente', 9), ($resPag9.Text -replace "`n", ' ')) ('AA {0:X2} | -1 | P9 -' -f ((0x1FF * 7 + 0x35) -band 0xFF))
    # LOAD vacía el swap y carga en él el programa (T05, #21): el swap suma
    # lo mismo que los bytes del editor (columna Hex), lo demás queda a 00h y
    # la RAM se queda vacía
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    $suma = ($wb.Worksheets.Item('_Swap').Range('A1:A512').Value2 | Measure-Object -Sum).Sum
    $sumaHex = (@($ws.Range('EDITOR_HEX').Value2) | Where-Object { $_ } | ForEach-Object { ([string]$_).Split(' ') } | ForEach-Object { [Convert]::ToInt32($_, 16) } | Measure-Object -Sum).Sum
    $sumaRam = ($wb.Worksheets.Item('_RAM').Range('A1:A256').Value2 | Measure-Object -Sum).Sum
    Comprobar 'LOAD vacía el swap y carga el programa' ("suma {0} | RAM {1} | página 9 en {2} | celda 1FFh {3}" -f $suma, $sumaRam, $xl.Run('SwapResidente', 9), $grid.Cells(32, 16).Text) ("suma {0} | RAM 0 | página 9 en -1 | celda 1FFh 00" -f $sumaHex)
    # el panel solo muestra _Swap: lo que se escribe en él se repinta
    $antesSwap = [int]$xl.Run('SwapLeer', 0)
    $grid.Cells(1, 1).Value2 = 'FF'
    Comprobar 'El panel del swap no se edita' ("{0} | {1}" -f $grid.Cells(1, 1).Text, $xl.Run('SwapLeer', 0)) ('{0:X2} | {0}' -f $antesSwap)

    Seccion "11. RAM en 8 marcos de 32 B"
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    $mg = $ws.Range('MEM_GRID'); $marcos = $ws.Range('MEM_MARCOS')
    # inspector: primer y último byte de cada marco dan su dirección física,
    # su marco y su desplazamiento
    $malInsp = @()
    for ($f = 0; $f -lt 8; $f++) {
        foreach ($d in ($f * 32), ($f * 32 + 31)) {
            [void]$xl.Run('MemInspeccionar', $d)
            $txt = [string]$ws.Range('INSP_DIR').Value2
            if ($txt -notlike ('{0:X2}h  ({0})  marco {1} + {2:X2}h*' -f $d, $f, ($d % 32))) { $malInsp += $txt }
        }
    }
    Comprobar 'Inspector: 16 bytes en el límite de cada marco' ("{0} de 16{1}" -f (16 - $malInsp.Count), $(if ($malInsp) { ' | ' + $malInsp[0] })) '16 de 16'
    [void]$xl.Run('MemInspeccionar', 0xE0); $insE0 = [string]$ws.Range('INSP_DIR').Value2
    [void]$xl.Run('MemInspeccionar', 0xE8); $insE8 = [string]$ws.Range('INSP_DIR').Value2
    Comprobar 'Inspector: zonas del marco 7' ("{0} / {1}" -f $insE0, $insE8) '*marco 7 + 00h (E/S: cola de teclado)* / *marco 7 + 08h (E/S: búfer del LCD)*'
    # rótulos de los marcos y página residente (marcas del swap, T16)
    $rot = (0..7 | ForEach-Object { ($marcos.Cells($_ * 2 + 1, 1).Text -replace "`n", ' ') }) -join ' | '
    Comprobar 'Rótulos de los 8 marcos' $rot 'M0 - | M1 - | M2 - | M3 - | M4 - | M5 - | M6 - | M7 E/S'
    [void]$xl.Run('SwapMarcarResidente', 9, 2)
    Comprobar 'Marco 2 guarda la página 9' ("{0} | {1}" -f ($marcos.Cells(5, 1).Text -replace "`n", ' '), $marcos.Cells(5, 1).Interior.Color) 'M2 P9 | 13626050'
    [void]$xl.Run('Btn_Reset')
    Comprobar 'RESET: el marco 2 queda sin página' ($marcos.Cells(5, 1).Text -replace "`n", ' ') 'M2 -'
    # bordes entre marcos (fila 2 de cada marco) y tinte de cada marco
    $bordes = "{0} {1} {2} {3}" -f $mg.Cells(1, 5).Borders(9).Weight, $mg.Cells(2, 5).Borders(9).Weight, $mg.Cells(8, 5).Borders(9).Weight, $mg.Cells(16, 5).Borders(9).Weight
    Comprobar 'Bordes: fino dentro, medio entre marcos' $bordes '2 -4138 -4138 2'
    $tintes = "{0} {1} {2}" -f $mg.Cells(1, 6).Interior.Color, $mg.Cells(3, 6).Interior.Color, $mg.Cells(15, 6).Interior.Color
    Comprobar 'Tinte: marco par, impar y de E/S' $tintes '16446446 16777215 15333102'
    # editar un byte del marco 7 no cambia el swap; en el marco 2, solo tras
    # el write-back (page-out) de su página
    $mg.Cells(16, 4).Value2 = '3C'
    Comprobar 'Edición en el marco 7 (F3h)' ("RAM {0:X2} | swap 0F3h {1:X2}, 1F3h {2:X2}" -f $xl.Run('Test_Mem', 0xF3), $xl.Run('SwapLeer', 0xF3), $xl.Run('SwapLeer', 0x1F3)) 'RAM 3C | swap 0F3h 00, 1F3h 00'
    $mg.Cells(5, 6).Value2 = '5A'
    $antes = '{0:X2}' -f $xl.Run('SwapLeer', 0x125)
    [void]$xl.Run('SwapMarcoAPagina', 2, 9)
    Comprobar 'Edición en el marco 2 y write-back' ("RAM 45h {0:X2} | swap 125h antes {1}, después {2:X2}" -f $xl.Run('Test_Mem', 0x45), $antes, $xl.Run('SwapLeer', 0x125)) 'RAM 45h 5A | swap 125h antes 00, después 5A'
    # el marcador del PC sigue: tras el primer paso, borde grueso en 00h
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    [void]$xl.Run('Test_Correr', 1)
    Comprobar 'Marcador del PC en 00h' ([string]$mg.Cells(1, 1).Borders(7).Weight) '4'

    Seccion "12. Tabla de marcos (T18)"
    # estados conocidos con las rutinas públicas; cada fila se lee del panel
    # por COM (VPN | VA | P | PFN | D | R | FIFO | LRU), sin pasar por el VBA
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    $cpuHoja = $wb.Worksheets.Item('_CPU')
    function FilaTablaT18([int]$vpn) {
        $fila = $ws.Range('TABLA_FILAS').Rows($vpn + 1)
        return ((1, 2, 4, 5, 6, 7, 8, 10 | ForEach-Object { [string]$fila.Cells(1, $_).Text }) -join ' | ')
    }
    function MarcosT18([int]$pfn) { return ($ws.Range('MEM_MARCOS').Cells($pfn * 2 + 1, 1).Text -replace "`n", ' ') }
    Comprobar 'T18 · tras LOAD, página 9 fuera' (FilaTablaT18 9) '9 | 120h | 0 | - | 0 | 0 | - | -'
    $cpuHoja.Range('B18').Value2 = 40          # R_CICLOS: el pulso en curso es el T 41
    [void]$xl.Run('TablaCargar', 9, 2)
    Comprobar 'T18 · página 9 cargada en el marco 2' ("{0} || {1} || {2}" -f (FilaTablaT18 9), (MarcosT18 2), ($ws.Range('SWAP_RES').Cells(19, 1).Text -replace "`n", ' ')) '9 | 120h | 1 | 2 | 0 | 0 | 1 | T 41 || M2 P9 || P9 M2'
    $cpuHoja.Range('B18').Value2 = 43
    [void]$xl.Run('TablaCargar', 3, 0)
    $cpuHoja.Range('B18').Value2 = 49
    [void]$xl.Run('TablaUsar', 9, $false)
    Comprobar 'T18 · lectura en la página 9' ("{0} | fondo {1}" -f (FilaTablaT18 9), $ws.Range('TABLA_FILAS').Rows(10).Cells(1, 1).Interior.Color) '9 | 120h | 1 | 2 | 0 | 1 | 1 | T 50 | fondo 10086143'
    $cpuHoja.Range('B18').Value2 = 59
    [void]$xl.Run('TablaUsar', 3, $true)
    Comprobar 'T18 · escritura en la página 3' ("{0} || 9 sigue resaltada: {1}" -f (FilaTablaT18 3), ($ws.Range('TABLA_FILAS').Rows(10).Cells(1, 1).Interior.Color -eq 10086143)) '3 | 060h | 1 | 0 | 1 | 1 | 2 | T 60 || 9 sigue resaltada: False'
    Comprobar 'T18 · consultas de la página 3' ("{0} {1} {2} {3} {4} {5}" -f $xl.Run('TablaPresente', 3), $xl.Run('TablaMarco', 3), $xl.Run('TablaSucia', 3), $xl.Run('TablaReferida', 3), $xl.Run('TablaOrdenFifo', 3), $xl.Run('TablaUltimoUso', 3)) 'True 0 True True 2 60'
    [void]$xl.Run('TablaQuitar', 9)
    Comprobar 'T18 · la página 9 sale de la RAM' ("{0} || {1}" -f (FilaTablaT18 9), (MarcosT18 2)) '9 | 120h | 0 | - | 0 | 0 | - | - || M2 -'
    # RESET (T05): todas las páginas con P = 0, D = 0, R = 0; el orden FIFO vuelve a 1
    [void]$xl.Run('Btn_Reset')
    [void]$xl.Run('TablaCargar', 5, 1)
    Comprobar 'T18 · RESET vacía la tabla' ("{0} || {1}" -f (FilaTablaT18 3), (FilaTablaT18 5)) '3 | 060h | 0 | - | 0 | 0 | - | - || 5 | 0A0h | 1 | 1 | 0 | 0 | 1 | T 1'
    Comprobar 'T18 · Test_TablaFila = panel' ([string]$xl.Run('Test_TablaFila', 5)) (FilaTablaT18 5)

    Seccion "13. Bus externo del sistema (T12)"
    # Test_BusPasos da, por micro-operación, su código y el ciclo de bus
    # ("--" = reposo); Test_BusMapa lee las etiquetas («(on)» = en uso) y los
    # carriles continuos del mapa
    $libreT12 = 'VA --- | PA -- | D -- | MEM_R=0  MEM_W=0  IO_R=0  IO_W=0 | en uso:'
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    Comprobar 'LOAD: bus externo en reposo' ([string]$xl.Run('Test_BusMapa')) $libreT12
    Comprobar 'Leyenda del bus externo' ([string]$ws.Shapes.Item('LBL_BUSX_NOTA').TextFrame2.TextRange.Text) 'External bus: dashed = idle, solid = in use*internal bus*'
    # ADD AX, BX: la búsqueda lee el opcode por el bus; la ejecución en la
    # ALU es interna y deja libres todas las líneas externas
    [void]$xl.Run('Test_Programa', 'MOV AX, 5|MOV BX, 3|ADD AX, BX|HLT', 0)
    [void]$xl.Run('Test_BusPasos', 26)
    $opT12 = '{0:X2}h' -f [int]$xl.Run('Test_MemV', 4)
    Comprobar 'ADD AX, BX: búsqueda (F2)' ([string]$xl.Run('Test_BusPasos', 2)) "F1 -- | F2 MEM_R VA 004h PA 04h R $opT12"
    Comprobar 'ADD AX, BX: etiquetas en F2' ([string]$xl.Run('Test_BusMapa')) "VA 004h (on) | PA 04h (on) | Read $opT12 (on) | MEM_R=1  MEM_W=0  IO_R=0  IO_W=0 (on) | en uso: VA DIR DATR CTL"
    Comprobar 'ADD AX, BX: F3 a E3 sin ciclo de bus' ([string]$xl.Run('Test_BusPasos', 7)) 'F3 -- | F4 -- | F5 -- | D1 -- | E1 -- | E2 -- | E3 --'
    Comprobar 'ADD AX, BX: tras la ALU (E3), todo libre' ([string]$xl.Run('Test_BusMapa')) $libreT12
    Comprobar 'ADD AX, BX: S1 y resultado' ("{0} | {1}" -f $xl.Run('Test_BusPasos', 1), $xl.Run('Test_Regs')) 'S1 -- | AX=8 *'
    # LOAD AX, [80h]: lee el operando (D3) y luego el dato (E2)
    [void]$xl.Run('Test_Programa', 'LOAD AX, [80h]|HLT|ORG 80h|DB 7', 0)
    $opT12 = '{0:X2}h' -f [int]$xl.Run('Test_MemV', 0)
    $pasosT12 = "F1 -- | F2 MEM_R VA 000h PA 00h R $opT12 | F3 -- | F4 -- | F5 -- | D1 -- | D2 -- | D3 MEM_R VA 001h PA 01h R 80h | D4 -- | D5 -- | D6 -- | E1 -- | E2 MEM_R VA 080h PA 20h R 07h"
    Comprobar 'LOAD AX, [80h]: ciclos de bus' ([string]$xl.Run('Test_BusPasos', 13)) $pasosT12
    Comprobar 'LOAD AX, [80h]: etiquetas en E2' ([string]$xl.Run('Test_BusMapa')) 'VA 080h (on) | PA 20h (on) | Read 07h (on) | MEM_R=1  MEM_W=0  IO_R=0  IO_W=0 (on) | en uso: VA DIR DATR CTL'
    Comprobar 'LOAD AX, [80h]: S1 libera el bus' ("{0} | {1}" -f $xl.Run('Test_BusPasos', 1), $xl.Run('Test_BusMapa')) "S1 -- | $libreT12"
    # STORE [190h], AX: escritura con MEM_W; la dirección virtual (A8 = 1) y
    # la física van en carriles distintos
    [void]$xl.Run('Test_Programa', 'MOV AX, 0Fh|STORE [190h], AX|HLT', 0)
    [void]$xl.Run('Test_BusPasos', 13)
    $pasosT12 = [string]$xl.Run('Test_BusPasos', 14)
    # la página 12 entra al escribir (S1): su celda se pide después (#20)
    $paT12 = '{0:X2}h' -f [int]$xl.Run('AccesoDireccionFisica', 0x190)
    Comprobar 'STORE [190h], AX: E1 y E2 internas, S1 escribe' ($pasosT12 -replace '^.* \| (E1 .*)$', '$1') "E1 -- | E2 -- | S1 MEM_W VA 190h PA $paT12 W 0Fh"
    Comprobar 'STORE [190h], AX: etiquetas en S1' ([string]$xl.Run('Test_BusMapa')) "VA 190h (on) | PA $paT12 (on) | Write 0Fh (on) | MEM_R=0  MEM_W=1  IO_R=0  IO_W=0 (on) | en uso: VA DIR DATW CTL"
    [void]$xl.Run('Btn_Reset')
    Comprobar 'RESET: bus externo en reposo' ([string]$xl.Run('Test_BusMapa')) $libreT12

    Seccion "14. Teclado y su cola de 8 B (T25)"
    # TecladoEstado da los registros (cabeza, cola, cuenta) y los bytes en
    # espera; Test_TecladoPanel lee el panel: cada byte («+» = en la cola),
    # los punteros (H cabeza, T cola), la cuenta y el estado
    $mg = $ws.Range('MEM_GRID')
    function ColaRamT25 { (1..8 | ForEach-Object { $mg.Cells(15, $_).Text }) -join ' ' }
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    Comprobar 'LOAD: cola vacía' ("{0} | {1}" -f $xl.Run('TecladoEstado'), $xl.Run('Test_TecladoPanel')) 'H=0 T=0 N=0 | | . . . . . . . . | HT . . . . . . . | 0 / 8 | EMPTY'
    Comprobar 'Encolar 8: cola llena' ("{0} | {1}" -f $xl.Run('TecladoEscribir', 'ABCDEFGH'), $xl.Run('Test_TecladoPanel')) '8 | A+ B+ C+ D+ E+ F+ G+ H+ | HT . . . . . . . | 8 / 8 | FULL'
    Comprobar 'Los 8 bytes en la matriz (E0h-E7h)' (ColaRamT25) '41 42 43 44 45 46 47 48'
    $novenaT25 = $xl.Run('TecladoEncolar', 'I')
    Comprobar 'Novena tecla rechazada' ("{0} | {1} | {2} | {3}" -f $novenaT25, $ws.Range('KBD_AVISO').Text, $ws.Range('KBD_AVISO').Font.Color, $xl.Run('TecladoEstado')) "False | Queue full (8 of 8): key 'I' rejected | 192 | H=0 T=0 N=8 | 41 42 43 44 45 46 47 48"
    Comprobar 'Tras el destello, el panel igual' ([string]$xl.Run('Test_TecladoPanel')) 'A+ B+ C+ D+ E+ F+ G+ H+ | HT . . . . . . . | 8 / 8 | FULL'
    Comprobar 'Aviso en la barra de estado' ([string]$ws.Range('ESTADO').Text) 'Teclado: la cola está llena (8 de 8)*'
    $sacadosT25 = (1..3 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('TecladoDesencolar') }) -join ' '
    Comprobar 'Desencolar 3' ("{0} | {1} | {2}" -f $sacadosT25, $xl.Run('TecladoEstado'), $xl.Run('Test_TecladoPanel')) '41 42 43 | H=3 T=0 N=5 | 44 45 46 47 48 | A B C D+ E+ F+ G+ H+ | T . . H . . . . | 5 / 8 | '
    Comprobar 'Encolar 3 más: la cola da la vuelta' ("{0} | {1} | {2}" -f $xl.Run('TecladoEscribir', 'XYZ'), $xl.Run('TecladoEstado'), $xl.Run('Test_TecladoPanel')) '3 | H=3 T=3 N=8 | 44 45 46 47 48 58 59 5A | X+ Y+ Z+ D+ E+ F+ G+ H+ | . . . HT . . . . | 8 / 8 | FULL'
    Comprobar 'Matriz tras la vuelta' (ColaRamT25) '58 59 5A 44 45 46 47 48'
    $sacadosT25 = (1..9 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('TecladoDesencolar') }) -join ' '
    Comprobar 'Sale en orden; vacía devuelve 00h' ("{0} | {1}" -f $sacadosT25, $xl.Run('TecladoEstado')) '44 45 46 47 48 58 59 5A 00 | H=3 T=3 N=0 |'
    # desde el panel: lo escrito en la celda de entrada, con una ñ
    $ws.Range('KBD_ENTRADA').Value2 = 'Hi ñ'
    Comprobar 'Panel: «Hi ñ», la ñ rechazada' ("{0} | {1} | entrada «{2}»" -f $xl.Run('TecladoEstado'), $ws.Range('KBD_AVISO').Text, $ws.Range('KBD_ENTRADA').Text) "H=3 T=6 N=3 | 48 69 20 | Key 'ñ' rejected: printable ASCII only (20h-7Eh) | entrada «»"
    Comprobar 'Panel: H, i y espacio en la cola' ([string]$xl.Run('Test_TecladoPanel')) 'X Y Z H+ i+ ␣+ G H | . . . H . . T . | 3 / 8 | '
    Comprobar 'Fuera de 20h-7Eh: é y tabulador' ("{0} {1} | {2}" -f $xl.Run('TecladoEncolar', 'é'), $xl.Run('TecladoEncolar', "`t"), $xl.Run('TecladoEstado')) 'False False | H=3 T=6 N=3 | 48 69 20'
    [void]$xl.Run('TecladoEnKbd', $true); $enUnoT25 = $ws.Range('KBD_BUFFER').Text
    [void]$xl.Run('TecladoEnKbd', $false)
    Comprobar 'Buffer tri-estado En_KBD' ("{0} / {1}" -f $enUnoT25, $ws.Range('KBD_BUFFER').Text) 'Tri-state buffer: En_KBD = 1, drives the data bus / Tri-state buffer: En_KBD = 0, Z (off the data bus)'
    [void]$xl.Run('Btn_Reset')
    Comprobar 'RESET: cola vacía y E0h-E7h a 00h' ("{0} | {1} | {2} | aviso «{3}»" -f $xl.Run('TecladoEstado'), (ColaRamT25), $xl.Run('Test_TecladoPanel'), $ws.Range('KBD_AVISO').Text) 'H=0 T=0 N=0 | | 00 00 00 00 00 00 00 00 | . . . . . . . . | HT . . . . . . . | 0 / 8 | EMPTY | aviso «»'

    Seccion "15. MMU: traducción de cada acceso (T19)"
    # MmuEstado da la última traducción; Test_MmuPanel, el panel entero:
    # estado | binario (VA = VPN offset / VPN / offset / PFN / PA = PFN offset)
    # | cálculo | aviso | cuenta | on u off. FilaTablaT19 lee del panel de la
    # tabla VPN | P | PFN | D | R | FIFO | LRU
    function FilaTablaT19([int]$vpn) {
        $fila = $ws.Range('TABLA_FILAS').Rows($vpn + 1)
        return ((1, 4, 5, 6, 7, 8, 10 | ForEach-Object { [string]$fila.Cells(1, $_).Text }) -join ' | ')
    }
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    Comprobar 'T19 · tras LOAD, panel vacío' ([string]$xl.Run('Test_MmuPanel')) '-- |  | PA = PFN * 32 + offset | No access yet: every page starts with P = 0 | Accesses 0 * faults 0 | off'
    # tabla conocida y llamadas directas a la MMU (casos de #19)
    foreach ($parT19 in @(@(0, 3), @(1, 5), @(9, 2), @(15, 6))) { [void]$xl.Run('TablaCargar', $parT19[0], $parT19[1]) }
    $vasT19 = @(0x000, 0x01F, 0x020, 0x13A, 0x1FF)
    $trT19 = $vasT19 | ForEach-Object { '{0:X3}h->{1:X2}h' -f $_, [int]$xl.Run('MmuTraducir', $_, $false) }
    Comprobar 'T19 · cinco traducciones' ($trT19 -join ' ') '000h->60h 01Fh->7Fh 020h->A0h 13Ah->5Ah 1FFh->DFh'
    Comprobar 'T19 · panel tras 1FFh' ([string]$xl.Run('Test_MmuPanel')) 'VA 1FFh VPN 15 off 31 PFN 6 PA DFh | 1111 11111 / 1111 / 11111 / 110 / 110 11111 | PA = PFN * 32 + offset = 6 * 32 + 31 = DFh * read | Page 15 in frame 6 * R = 1 | Accesses 5 * faults 0 | on'
    $consT19 = $vasT19 | ForEach-Object { '{0:X2}h' -f [int]$xl.Run('AccesoDireccionFisica', $_) }
    Comprobar 'T19 · la consulta no cuenta' ("{0} | {1}" -f ($consT19 -join ' '), $xl.Run('MmuContadores')) '60h 7Fh A0h 5Ah DFh | T=5 F=0'
    Comprobar 'T19 · R = 1 y D = 0 tras leer' ((0, 1, 9, 15 | ForEach-Object { FilaTablaT19 $_ }) -join ' || ') '0 | 1 | 3 | 0 | 1 | 1 | T 1 || 1 | 1 | 5 | 0 | 1 | 2 | T 1 || 9 | 1 | 2 | 0 | 1 | 3 | T 1 || 15 | 1 | 6 | 0 | 1 | 4 | T 1'
    # página ausente: provisional hasta #20 (su marco de carga, sin copiar);
    # la 15 no recibe el marco 7 de E/S y sigue con P = 0
    [void]$xl.Run('Btn_Reset')
    $paT19 = '{0:X2}h' -f [int]$xl.Run('MmuTraducir', 0x13A, $true)
    Comprobar 'T19 · página 9 ausente' ("{0} | {1} | {2}" -f $paT19, (FilaTablaT19 9), ($ws.Range('MMU_AVISO').Text)) '1Ah | 9 | 1 | 0 | 1 | 1 | 1 | T * | Page fault: page 9 -> free frame 0'
    $paT19 = '{0:X2}h' -f [int]$xl.Run('MmuTraducir', 0x1F0, $true)
    Comprobar 'T19 · página 15 en un marco libre' ("{0} | {1} | {2} | {3}" -f $paT19, (FilaTablaT19 15), $xl.Run('MmuContadores'), $xl.Run('Test_MmuPanel')) '30h | 15 | 1 | 1 | 1 | 1 | 2 | T * | T=2 F=2 | VA 1F0h VPN 15 off 16 PFN 1 PA 30h | 1111 10000 / 1111 / 10000 / 001 / 001 10000 | PA = PFN * 32 + offset = 1 * 32 + 16 = 30h * write | Page fault: page 15 -> free frame 1 | Accesses 2 * faults 2 | on'
    # ejecución real: lectura y luego escritura en la página 4; D = 1 solo
    # tras la escritura (E2 del LOAD = T 13, S1 del STORE = T 28)
    [void]$xl.Run('Test_Programa', 'LOAD AX, [80h]|STORE [81h], AX|HLT|ORG 80h|DB 7', 13)
    Comprobar 'T19 · LOAD [80h]: E2 lee la página 4' ("{0} || {1} || {2}" -f (FilaTablaT19 0), (FilaTablaT19 4), $xl.Run('Test_MmuPanel')) '0 | 1 | 0 | 0 | 1 | 1 | T 8 || 4 | 1 | 1 | 0 | 1 | 2 | T 13 || VA 080h VPN 4 off 0 PFN 1 PA 20h | 0100 00000 / 0100 / 00000 / 001 / 001 00000 | PA = PFN * 32 + offset = 1 * 32 + 0 = 20h * read | Page fault: page 4 -> free frame 1 | Accesses 3 * faults 2 | on'
    [void]$xl.Run('Test_Correr', 15)
    Comprobar 'T19 · STORE [81h]: S1 pone D = 1' ("{0} || {1} || {2}" -f (FilaTablaT19 0), (FilaTablaT19 4), $xl.Run('Test_MmuPanel')) '0 | 1 | 0 | 0 | 1 | 1 | T 22 || 4 | 1 | 1 | 1 | 1 | 2 | T 28 || VA 081h VPN 4 off 1 PFN 1 PA 21h | 0100 00001 / 0100 / 00001 / 001 / 001 00001 | PA = PFN * 32 + offset = 1 * 32 + 1 = 21h * write | Page 4 in frame 1 * R = 1, D = 1 (write) | Accesses 6 * faults 2 | on'
    Comprobar 'T19 · el bus conserva VA y PA' ("{0} | M[81h] = {1:X2}" -f $xl.Run('BusEstado'), $xl.Run('Test_MemV', 0x81)) 'MEM_W VA 081h PA 21h W 07h | M?81h? = 07'
    [void]$xl.Run('Test_Correr', 1)
    Comprobar 'T19 · sin acceso (F1), panel en gris' ([string]$xl.Run('Test_MmuPanel')) 'VA 081h VPN 4 * | off'
    # la ejecución sigue la tabla: con la página 9 en el marco 5, LOAD [125h] lee A5h
    [void]$xl.Run('Test_Programa', 'LOAD AX, [125h]|HLT', 0)
    [void]$xl.Run('TablaCargar', 9, 5)
    [void]$xl.Run('MemWrite', 0xA5, 0x3C)
    [void]$xl.Run('Test_Correr', 13)
    Comprobar 'T19 · LOAD [125h] con la página 9 en M5' ("{0} | {1} | {2}" -f $xl.Run('MmuEstado'), $xl.Run('BusEstado'), (FilaTablaT19 9)) 'VA 125h VPN 9 off 5 PFN 5 PA A5h | MEM_R VA 125h PA A5h R 3Ch | 9 | 1 | 5 | 0 | 1 | 1 | T 13'
    [void]$xl.Run('Test_Correr', 1)
    Comprobar 'T19 · AX recibe el byte de A5h' ([string]$xl.Run('Test_Regs')) 'AX=60 *'
    # 080h y 181h, en las páginas 4 y 12: con los fallos de página (#20)
    # cada una entra en su propio marco libre
    $resT19 = [string]$xl.Run('Test_Programa', 'LOAD AX, [80h]|LOAD BX, [181h]|HLT|ORG 80h|DB 1|ORG 181h|DB 2', 200)
    $marco2T19 = $ws.Range('MEM_MARCOS').Cells(5, 1).Text -replace "`n", ' '
    Comprobar 'T19 · páginas 4 y 12 en marcos distintos' ("{0} | {1} || {2} || {3} | {4}" -f ($resT19 -replace ' CX=.*$', ''), (FilaTablaT19 4), (FilaTablaT19 12), $marco2T19, $xl.Run('MmuContadores')) 'OK | AX=1 BX=2 | 4 | 1 | 1 | 0 | 1 | 2 | T * || 12 | 1 | 2 | 0 | 1 | 3 | T * || M2 P12 | T=7 F=3'
    # el inspector y la ventana de memoria consultan sin contar ni marcar
    $antesT19 = "{0} | {1}" -f $xl.Run('MmuContadores'), (FilaTablaT19 12)
    [void]$xl.Run('MemInspeccionar', 0x41)
    [void]$xl.Run('MemVentana', 0x181)
    Comprobar 'T19 · el inspector no cuenta' ("{0} | {1}" -f $xl.Run('MmuContadores'), (FilaTablaT19 12)) $antesT19
    Comprobar 'T19 · inspector de la celda 41h' ([string]$ws.Range('INSP_DIR').Value2) '*VA 181h'
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T19 · RESET vacía panel y cuenta' ("{0} | {1} | {2}" -f $xl.Run('MmuEstado'), $xl.Run('MmuContadores'), (FilaTablaT19 12)) '-- | T=0 F=0 | 12 | 0 | - | 0 | 0 | - | -'

    Seccion "16. Cachés L1I, L1D y L2 (T23)"
    # CacheUltimo da el resultado de un acceso en L1 y en L2 y quién lo
    # atendió; CacheEstado, la dirección inicial de cada línea válida (en L2,
    # con su último uso: @n = n.º de acceso desde LOAD o RESET); y
    # CacheContadores, aciertos/fallos de cada nivel, líneas leídas / bytes
    # escritos en la RAM y accesos al marco de E/S
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    $vacioT23 = 'L1I -- | L1D -- | L2 -- -- -- -- | L1I 0/0 L1D 0/0 L2 0/0 RAM 0/0 E/S 0'
    Comprobar 'T23 · tras LOAD, todo inválido' ("{0} | {1} | {2}" -f $xl.Run('CacheEstado'), $xl.Run('CacheContadores'), $xl.Run('CacheFuente')) "$vacioT23 | -"
    # la traza a mano de #22, llamando a la caché con direcciones físicas;
    # W escribe 5Ah y cada lectura se compara con la RAM
    $trazaT23 = @(
        @('I', 0x00, 'I 00h: L1I MISS, L2 MISS * RAM', 'L1I 00h | L1D -- | L2 00h@1 -- -- --'),
        @('D', 0x80, 'D 80h: L1D MISS, L2 MISS * RAM', 'L1I 00h | L1D 80h | L2 00h@1 80h@2 -- --'),
        @('W', 0x81, 'W 81h: L1D HIT, L2 HIT * RAM', 'L1I 00h | L1D 80h | L2 00h@1 80h@3 -- --'),
        @('I', 0x01, 'I 01h: L1I HIT, L2 - * L1I', 'L1I 00h | L1D 80h | L2 00h@1 80h@3 -- --'),
        @('D', 0x88, 'D 88h: L1D MISS, L2 MISS * RAM', 'L1I 00h | L1D 88h | L2 00h@1 80h@3 88h@5 --'),
        @('W', 0x90, 'W 90h: L1D MISS, L2 MISS * RAM', 'L1I 00h | L1D 88h | L2 00h@1 80h@3 88h@5 --'),
        @('D', 0x81, 'D 81h: L1D MISS, L2 HIT * L2', 'L1I 00h | L1D 80h | L2 00h@1 80h@7 88h@5 --'),
        @('D', 0x98, 'D 98h: L1D MISS, L2 MISS * RAM', 'L1I 00h | L1D 98h | L2 00h@1 80h@7 88h@5 98h@8'),
        @('D', 0xA0, 'D A0h: L1D MISS, L2 MISS * RAM', 'L1I -- | L1D A0h | L2 A0h@9 80h@7 88h@5 98h@8'),
        @('I', 0x02, 'I 02h: L1I MISS, L2 MISS * RAM', 'L1I 00h | L1D A0h | L2 A0h@9 80h@7 00h@10 98h@8')
    )
    $pasoT23 = 0; $lecturasT23 = @{}
    foreach ($pT23 in $trazaT23) {
        $pasoT23++
        if ($pT23[0] -eq 'W') { [void]$xl.Run('CacheEscribir', $pT23[1], 0x5A); $datoT23 = 'RAM {0:X2}' -f [int]$xl.Run('Test_Mem', $pT23[1]) }
        else {
            $leidoT23 = [int]$xl.Run('CacheLeer', $pT23[1], $pT23[0]); $lecturasT23[$pasoT23] = $leidoT23
            $datoT23 = if ($leidoT23 -eq [int]$xl.Run('Test_Mem', $pT23[1])) { 'igual a la RAM' } else { 'DISTINTO de la RAM: {0:X2}' -f $leidoT23 }
        }
        $esperadoT23 = if ($pT23[0] -eq 'W') { 'RAM 5A' } else { 'igual a la RAM' }
        Comprobar ("T23 · traza {0}: {1} {2:X2}h" -f $pasoT23, $pT23[0], $pT23[1]) ("{0} | {1} | {2}" -f $xl.Run('CacheUltimo'), $xl.Run('CacheEstado'), $datoT23) ("{0} | {1} | {2}" -f $pT23[2], $pT23[3], $esperadoT23)
    }
    Comprobar 'T23 · el paso 7 lee lo escrito en el 3' ('{0:X2}h' -f $lecturasT23[7]) '5Ah'
    Comprobar 'T23 · tamaños: líneas de 8 B' ("{0} | {1}" -f $xl.Run('CacheLinea', 'L1I', 0), $xl.Run('CacheLinea', 'L2', 2)) (("00h: {0} | 00h: {0}") -f ((0..7 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('Test_Mem', $_) }) -join ' '))
    Comprobar 'T23 · totales de la traza' ([string]$xl.Run('CacheContadores')) 'L1I 1/2 L1D 1/6 L2 2/7 RAM 6/2 E/S 0'
    # gancho de reemplazo (#7): el marco 4 (80h-9Fh) sale de las tres cachés
    Comprobar 'T23 · gancho: se invalida el marco 4' ("{0} | {1} | {2}" -f $xl.Run('Test_Gancho', 4), $xl.Run('CacheEstado'), $xl.Run('Test_CacheIgualRam')) 'OK I=0 D=0 W=0 | L1I 00h | L1D A0h | L2 A0h@9 -- 00h@10 -- | OK 4 lineas'
    # el marco 7 de E/S no se cachea: nunca acierta ni carga líneas
    [void]$xl.Run('CacheLeer', 0xE3, 'D'); [void]$xl.Run('CacheLeer', 0xE3, 'D')
    [void]$xl.Run('CacheEscribir', 0xE8, 0x41)
    Comprobar 'T23 · el marco 7 va directo a la RAM' ("{0} | {1} | {2} | RAM E8h {3:X2}" -f $xl.Run('CacheUltimo'), $xl.Run('CacheContadores'), $xl.Run('CacheEstado'), [int]$xl.Run('Test_Mem', 0xE8)) 'W E8h: L1D -, L2 - * E/S | L1I 1/2 L1D 1/6 L2 2/7 RAM 6/2 E/S 3 | L1I 00h | L1D A0h | L2 A0h@9 -- 00h@10 -- | RAM E8h 41'
    # la edición en vivo de la matriz escribe la RAM: la línea de 02h sale de
    # L1I y de L2, y la siguiente lectura trae el byte nuevo
    $ws.Range('MEM_GRID').Cells(1, 3).Value2 = '77'
    $estadoT23 = [string]$xl.Run('CacheEstado')
    Comprobar 'T23 · editar 02h invalida su línea' ("{0} | {1:X2}h | {2}" -f $estadoT23, [int]$xl.Run('CacheLeer', 0x02, 'I'), $xl.Run('CacheUltimo')) 'L1I -- | L1D A0h | L2 A0h@9 -- -- -- | 77h | I 02h: L1I MISS, L2 MISS * RAM'
    # por la CPU: el ejemplo 2 entero (I = F2 y D3, D = E2, W = S1)
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    [void]$xl.Run('Test_Correr', 20000)
    # los datos (página 4) entran en el marco 1: su línea es la 20h (#20)
    Comprobar 'T23 · ejemplo 2 por la CPU' ("{0} | {1} | {2} | M[82h] = {3}" -f $xl.Run('CacheContadores'), $xl.Run('CacheEstado'), $xl.Run('CacheFuente'), $xl.Run('Test_MemV', 0x82)) 'L1I 7/1 L1D 2/1 L2 1/2 RAM 2/1 E/S 0 | L1I 00h | L1D 20h | L2 00h@1 20h@10 -- -- | L1I | M?82h? = 8'
    Comprobar 'T23 · ejemplo 2: líneas = RAM' ("{0} | {1}" -f $xl.Run('Test_CacheIgualRam'), $xl.Run('CacheLinea', 'L1D', 0)) 'OK 4 lineas | 20h: 05 03 08 00 00 00 00 00'
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Test_Correr', 20000)
    Comprobar 'T23 · ejemplo 1: líneas = RAM' ("{0} | M[82h] = {1}" -f $xl.Run('Test_CacheIgualRam'), $xl.Run('Test_MemV', 0x82)) 'OK * lineas | M?82h? = 15'
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T23 · RESET vacía las cachés' ("{0} | {1}" -f $xl.Run('CacheEstado'), $xl.Run('CacheContadores')) $vacioT23

    Seccion "17. LCD 8×1 y su búfer de video (T26)"
    # LcdEstado da el cursor, el latch, el búfer E8h-EFh y la pantalla;
    # Test_LcdPanel lee el panel: cada posición («.» = vacía), el cursor («^»
    # bajo su posición), su dirección y Ld_LCD. BuferRamT26 lee E8h-EFh en la
    # matriz de memoria
    $mg = $ws.Range('MEM_GRID')
    function BuferRamT26 { (9..16 | ForEach-Object { $mg.Cells(15, $_).Text }) -join ' ' }
    $bloqueT26 = [string][char]0x2592
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    Comprobar 'T26 · tras LOAD, pantalla vacía' ("{0} | «{1}» | {2}" -f $xl.Run('LcdCursor'), $xl.Run('LcdTexto'), $xl.Run('Test_LcdPanel')) '0 | «        » | . . . . . . . . | ^ . . . . . . . | E8h | Ld_LCD 0'
    # 10 caracteres: el cursor da la vuelta tras EFh e I y J pisan A y B
    Comprobar 'T26 · escribir 10 caracteres' ("{0} | {1}" -f $xl.Run('LcdEscribirTexto', 'ABCDEFGHIJ'), $xl.Run('LcdEstado')) '10 | C=2 Ld=0 | 49 4A 43 44 45 46 47 48 | IJCDEFGH'
    Comprobar 'T26 · panel tras la vuelta' ("{0} | {1}" -f $xl.Run('Test_LcdPanel'), $ws.Range('LCD_ULTIMO').Text) "I J C D E F G H | . . ^ . . . . . | EAh | Ld_LCD 0 | Wrote 4Ah ('J') at E9h; cursor now at EAh"
    Comprobar 'T26 · el búfer en la matriz (E8h-EFh)' (BuferRamT26) '49 4A 43 44 45 46 47 48'
    # no imprimibles: un bloque; 00h, posición vacía
    foreach ($vT26 in 0x07, 0xFF, 0x00) { [void]$xl.Run('LcdEscribir', $vT26) }
    Comprobar 'T26 · 07h y FFh como bloque, 00h vacío' ("«{0}» | {1} | {2}" -f $xl.Run('LcdTexto'), $xl.Run('Test_LcdPanel'), $ws.Range('LCD_ULTIMO').Text) ("«IJ{0}{0} FGH» | I J {0} {0} . F G H | . . . . . ^ . . | EDh | Ld_LCD 0 | Wrote 00h (blank) at ECh; cursor now at EDh" -f $bloqueT26)
    # el teclado y el LCD comparten el marco 7 sin pisarse
    [void]$xl.Run('TecladoEscribir', 'OK')
    Comprobar 'T26 · teclado y LCD independientes' ("{0} | «{1}» | C={2}" -f $xl.Run('TecladoEstado'), $xl.Run('LcdTexto'), $xl.Run('LcdCursor')) ("H=0 T=2 N=2 | 4F 4B | «IJ{0}{0} FGH» | C=5" -f $bloqueT26)
    # la pantalla conserva su contenido mientras el bus trabaja (ejemplo 2 entero)
    [void]$xl.Run('Test_Correr', 20000)
    Comprobar 'T26 · la CPU no toca la pantalla' ("«{0}» | C={1} | M[82h] = {2}" -f $xl.Run('LcdTexto'), $xl.Run('LcdCursor'), $xl.Run('Test_MemV', 0x82)) ("«IJ{0}{0} FGH» | C=5 | M?82h? = 8" -f $bloqueT26)
    # el latch Ld_LCD en el panel
    [void]$xl.Run('LcdLd', $true)
    $abiertoT26 = "{0} | {1} | {2}" -f $xl.Run('Test_LcdPanel'), $ws.Range('LCD_LATCH').Text, $ws.Range('LCD_LD').Interior.Color
    [void]$xl.Run('LcdLd', $false)
    Comprobar 'T26 · Ld_LCD a 1 y de vuelta a 0' ("{0} || {1}" -f $abiertoT26, $ws.Range('LCD_LATCH').Text) '* | Ld_LCD 1 | Latch open (Ld_LCD = 1): the byte on the data bus goes to the cursor | 3243501 || Latch closed (Ld_LCD = 0): the screen keeps its contents'
    # escribir el búfer en la matriz cambia la pantalla
    $mg.Cells(15, 9).Value2 = '5A'
    Comprobar 'T26 · editar E8h en la matriz' ("«{0}» | C={1}" -f $xl.Run('LcdTexto'), $xl.Run('LcdCursor')) ("«ZJ{0}{0} FGH» | C=5" -f $bloqueT26)
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T26 · RESET: búfer a 00h y cursor en E8h' ("{0} | «{1}» | {2} | {3}" -f (BuferRamT26), $xl.Run('LcdTexto'), $xl.Run('Test_LcdPanel'), $xl.Run('TecladoEstado')) '00 00 00 00 00 00 00 00 | «        » | . . . . . . . . | ^ . . . . . . . | E8h | Ld_LCD 0 | H=0 T=0 N=0 |'

    Seccion "18. Buffers tri-estado (T13)"
    # Test_TriPasos da, por micro-operación, los buses activos (INT interno de
    # datos, DIRI camino de direcciones, VA, PA, DAT y CTL externos) con su
    # emisor, su valor y quién carga; Test_TriMapa lee los indicadores del
    # mapa: los que no están en Z (En = emite, sin marca = Ld, X = colisión)
    # y cuántos quedan en Z
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    Comprobar 'T13 · tras LOAD, todo en Z' ([string]$xl.Run('Test_TriMapa')) 'ninguno | Z 25'
    [void]$xl.Run('Test_Programa', 'LOAD AX, [80h]|STORE [81h], AX|LOAD BX, [80h]|HLT|ORG 80h|DB 7', 0)
    $opT13 = '{0:X2}' -f [int]$xl.Run('Test_MemV', 0)
    Comprobar 'T13 · F1: el PC emite hacia el MAR' ([string]$xl.Run('Test_TriPasos', 1)) 'F1 DIRI: PCA 000 > MAR'
    Comprobar 'T13 · F2 en frío: emite la RAM' ([string]$xl.Run('Test_TriPasos', 1)) "F2 VA: MARX 000 > MMU_VA; PA: MMU_PA 00 > CACHE_A+RAM_A; DAT: RAM_D $opT13 > MDRX; CTL: CU MEM_R"
    Comprobar 'T13 · F2 en el mapa' ([string]$xl.Run('Test_TriMapa')) "MARX=000 En · MDRX=Ld · CU=MEM_R En · MMU_VA=Ld · MMU_PA=00 En · RAM_A=Ld · RAM_D=$opT13 En · CACHE_A=Ld | Z 17"
    $f3T13 = [string]$xl.Run('Test_TriPasos', 1)
    $f4T13 = [string]$xl.Run('Test_TriPasos', 1)
    $mapaF4T13 = [string]$xl.Run('Test_TriMapa')
    Comprobar 'T13 · F3 a F5' ("{0} | {1} | {2}" -f $f3T13, $f4T13, $xl.Run('Test_TriPasos', 1)) "F3 INT: MDR $opT13 > IR | F4 -- | F5 INT: ALU 01 > PC"
    Comprobar 'T13 · F4 sin bus: todo en Z' $mapaF4T13 'ninguno | Z 25'
    # D3 lee el operando de la línea 00h, que ya está en L1I: emite la caché.
    # La celda física de 080h la da la MMU (con fallos de página, #20, puede
    # no ser la 80h): se pide después de ejecutar
    $pasosT13 = [string]$xl.Run('Test_TriPasos', 9)
    $pa80T13 = '{0:X2}' -f [int]$xl.Run('AccesoDireccionFisica', 0x80)
    Comprobar 'T13 · D1 a S1 de LOAD AX, [80h]' $pasosT13 "D1 -- | D2 DIRI: PCA 001 > MAR | D3 VA: MARX 001 > MMU_VA; PA: MMU_PA 01 > CACHE_A; DAT: CACHE_D 80 > MDRX; CTL: CU MEM_R | D4 INT: MDR 80 > IR | D5 -- | D6 INT: ALU 02 > PC | E1 DIRI: IRA 080 > MAR | E2 VA: MARX 080 > MMU_VA; PA: MMU_PA $pa80T13 > CACHE_A+RAM_A; DAT: RAM_D 07 > MDRX; CTL: CU MEM_R | S1 INT: MDR 07 > AX"
    # STORE [81h], AX: E2 pasa AX al MDR y S1 escribe en la RAM y en la caché,
    # que tiene la línea 80h (write-through)
    $pasosT13 = [string]$xl.Run('Test_TriPasos', 13)
    Comprobar 'T13 · E2 de STORE: AX > MDR' ($pasosT13 -replace '^.* \| (E2 .*)$', '$1') 'E2 INT: AX 07 > MDR'
    $pa81T13 = '{0:X2}' -f ([int]('0x' + $pa80T13) + 1)
    Comprobar 'T13 · S1 de STORE (escritura)' ([string]$xl.Run('Test_TriPasos', 1)) "S1 VA: MARX 081 > MMU_VA; PA: MMU_PA $pa81T13 > CACHE_A+RAM_A; DAT: MDRX 07 > RAM_D+CACHE_D; CTL: CU MEM_W"
    Comprobar 'T13 · S1 en el mapa' ([string]$xl.Run('Test_TriMapa')) "MARX=081 En · MDRX=07 En · CU=MEM_W En · MMU_VA=Ld · MMU_PA=$pa81T13 En · RAM_A=Ld · RAM_D=Ld · CACHE_A=Ld · CACHE_D=Ld | Z 16"
    $pasosT13 = [string]$xl.Run('Test_TriPasos', 13)
    Comprobar 'T13 · E2 de LOAD BX: acierto en L1D' ($pasosT13 -replace '^.* \| (E2 .*)$', '$1') "E2 VA: MARX 080 > MMU_VA; PA: MMU_PA $pa80T13 > CACHE_A; DAT: CACHE_D 07 > MDRX; CTL: CU MEM_R"
    # la regla del bus en cada micro-operación del ejemplo 1 entero (bucle,
    # lecturas, escrituras y saltos)
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    Comprobar 'T13 · un emisor por bus: ejemplo 1' ("{0} | colisiones {1}" -f $xl.Run('Test_TriRevisar', 20000), $xl.Run('TriColisiones')) 'OK 470 pasos, 339 con algun bus activo | colisiones 0'
    # ciclos de E/S como los usará IN/OUT (#27): el puerto sale del MAR, el
    # teclado emite (En_KBD) y el LCD carga (Ld_LCD)
    [void]$xl.Run('BusReposo')
    [void]$xl.Run('BusCiclo', 'IO_R', 0)
    [void]$xl.Run('BusDato', 0x41)
    $ioT13 = "{0} | {1} | {2}" -f $xl.Run('TriEstado', 'PA'), $xl.Run('TriEstado', 'DAT'), $xl.Run('TriEstado', 'CTL')
    [void]$xl.Run('BusReposo')
    [void]$xl.Run('BusCiclo', 'IO_W', 1)
    [void]$xl.Run('BusDato', 0x48)
    Comprobar 'T13 · IO_R y IO_W' ("{0} || {1} | {2}" -f $ioT13, $xl.Run('TriEstado', 'DAT'), $xl.Run('TriComp', 'LCD_D')) 'MARX 00 | KBD_D 41 > MDRX | CU IO_R || MDRX 48 > LCD_D | Ld'
    # dos emisores en un bus: se cuentan y se pintan en rojo (la regla la
    # aplicará #15); el reposo los vuelve a Z
    [void]$xl.Run('BusReposo')
    [void]$xl.Run('TriEmisor', 'INT', 'AX', '05')
    [void]$xl.Run('TriEmisor', 'INT', 'BX', '03')
    [void]$xl.Run('TriCarga', 'INT', 'MDR')
    Comprobar 'T13 · dos emisores: colisión visible' ("{0} | {1} | {2} | {3}" -f $xl.Run('TriEstado', 'INT'), $xl.Run('TriEmisores', 'INT'), $xl.Run('TriColisiones'), $xl.Run('Test_TriMapa')) 'AX 05 + BX 03 > MDR | 2 | 1 | AX=05 X · BX=03 X · MDR=Ld | Z 22'
    [void]$xl.Run('BusReposo')
    Comprobar 'T13 · el reposo vuelve a Z' ("{0} | {1}" -f $xl.Run('Test_TriMapa'), $xl.Run('TriColisiones')) 'ninguno | Z 25 | 0'
    [void]$xl.Run('Test_Programa', 'MOV AX, 1|HLT', 2)
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T13 · RESET: todo en Z' ([string]$xl.Run('Test_TriMapa')) 'ninguno | Z 25'

    Seccion "19. Fallos de página con FIFO y LRU (T20)"
    # El swap se siembra de dos formas: LOAD carga en él el programa (#21), o
    # la prueba escribe con SwapEscribir el primer y el último byte de cada
    # página antes de provocar los fallos llamando a la MMU. MmuPaginacion =
    # fallos, expulsiones y write-back. FilaTablaT20 lee del panel de la tabla
    # VPN | P | PFN | D | R | FIFO | LRU, y MarcosT20 la página de cada marco
    $cpuHoja = $wb.Worksheets.Item('_CPU')
    function FilaTablaT20([int]$vpn) {
        $fila = $ws.Range('TABLA_FILAS').Rows($vpn + 1)
        return ((1, 4, 5, 6, 7, 8, 10 | ForEach-Object { [string]$fila.Cells(1, $_).Text }) -join ' | ')
    }
    function MarcosT20 {
        $m = @{}
        for ($q = 0; $q -lt 16; $q++) { $f = [int]$xl.Run('SwapResidente', $q); if ($f -ge 0) { $m[$f] = $q } }
        return (($m.Keys | Sort-Object | ForEach-Object { 'M{0} P{1}' -f $_, $m[$_] }) -join ' · ')
    }
    function SembrarT20 {
        for ($q = 0; $q -lt 16; $q++) { [void]$xl.Run('SwapEscribir', $q * 32, 0xA0 + $q); [void]$xl.Run('SwapEscribir', $q * 32 + 31, 0xB0 + $q) }
    }
    # cada marco con página guarda su primer y último byte del swap
    function CopiasT20 {
        $malT20 = @()
        for ($q = 0; $q -lt 16; $q++) {
            $f = [int]$xl.Run('SwapResidente', $q)
            if ($f -lt 0) { continue }
            if ([int]$xl.Run('Test_Mem', $f * 32) -ne (0xA0 + $q) -or [int]$xl.Run('Test_Mem', $f * 32 + 31) -ne (0xB0 + $q)) { $malT20 += "P$q en M$f" }
        }
        if ($malT20) { return 'mal: ' + ($malT20 -join ', ') } else { return 'copias bien' }
    }
    # LOAD: el programa está en el swap (los bytes del editor) y la RAM y la
    # tabla, vacías
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    $codT20 = (0..7 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('SwapLeer', $_) }) -join ' '
    $hexT20 = ((@($ws.Range('EDITOR_HEX').Value2) | Where-Object { $_ }) -join ' ').Substring(0, 23)
    $ramT20 = (0..7 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('Test_Mem', $_) }) -join ' '
    Comprobar 'T20 · LOAD siembra el swap' ("{0} | {1} | {2} | {3} | {4}" -f ($codT20 -eq $hexT20), $ramT20, ((0x80..0x82 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('SwapLeer', $_) }) -join ' '), $xl.Run('MmuPaginacion'), $xl.Run('AccesoDireccionFisica', 0x80)) 'True | 00 00 00 00 00 00 00 00 | 05 03 00 | F=0 E=0 W=0 | -1'
    # la primera búsqueda falla en la página 0, que entra en el marco libre 0
    [void]$xl.Run('Test_Correr', 2)
    Comprobar 'T20 · la primera búsqueda falla' ("{0} | {1} | {2}" -f (FilaTablaT20 0), $ws.Range('MMU_AVISO').Text, $xl.Run('MmuPaginacion')) '0 | 1 | 0 | 0 | 1 | 1 | T 2 | Page fault: page 0 -> free frame 0 | F=1 E=0 W=0'
    # el ejemplo 2 entero: los datos (página 4) van al marco libre 1
    [void]$xl.Run('Test_Correr', 20000)
    Comprobar 'T20 · ejemplo 2 con fallos de página' ("{0} | {1} | M[82h] = {2} | RAM 22h {3} | swap 082h {4}" -f (MarcosT20), $xl.Run('MmuPaginacion'), $xl.Run('Test_MemV', 0x82), $xl.Run('Test_Mem', 0x22), $xl.Run('SwapLeer', 0x82)) 'M0 P0 · M1 P4 | F=2 E=0 W=0 | M?82h? = 8 | RAM 22h 8 | swap 082h 0'
    # RESET: la página 4 (D = 1) vuelve al swap antes de salir de la RAM
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T20 · RESET hace write-back' ("swap 082h {0} | {1} | {2}" -f $xl.Run('SwapLeer', 0x82), (FilaTablaT20 4), $xl.Run('MmuPaginacion')) 'swap 082h 8 | 4 | 0 | - | 0 | 0 | - | - | F=0 E=0 W=0'
    # la misma cadena de referencias con FIFO y con LRU (7 marcos: 0-6),
    # contada a mano: 0 1 2 3 4 5 6 llenan los marcos; 0 y 1 aciertan;
    #   FIFO: 8, 0, 9, 1 y 2 fallan y expulsan a 0, 1, 2, 3 y 4: 12 fallos
    #   LRU:  8 expulsa a 2, 0 acierta, 9 expulsa a 3, 1 acierta y 2 expulsa
    #         a 4: 10 fallos
    # cada acceso ocurre en su propio ciclo T (R_CICLOS, para el LRU)
    $refsT20 = 0, 1, 2, 3, 4, 5, 6, 0, 1, 8, 0, 9, 1, 2
    $esperadoT20 = @{
        FIFO = 'F=12 E=5 W=0 | M0 P8 · M1 P0 · M2 P9 · M3 P1 · M4 P2 · M5 P5 · M6 P6 | copias bien'
        LRU  = 'F=10 E=3 W=0 | M0 P0 · M1 P1 · M2 P8 · M3 P9 · M4 P2 · M5 P5 · M6 P6 | copias bien'
    }
    foreach ($polT20 in 'FIFO', 'LRU') {
        [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
        [void]$xl.Run('MmuFijarPolitica', $polT20)
        SembrarT20
        $tT20 = 0
        foreach ($vpnT20 in $refsT20) { Set-Valor $cpuHoja.Range('B18') $tT20; $tT20++; [void]$xl.Run('MmuTraducir', $vpnT20 * 32, $false) }
        Comprobar "T20 · cadena de referencias con $polT20" ("{0} | {1} | {2}" -f $xl.Run('MmuPaginacion'), (MarcosT20), (CopiasT20)) $esperadoT20[$polT20]
    }
    Comprobar 'T20 · política en el panel' ("{0} | {1} | {2}" -f $xl.Run('MmuPolitica'), $ws.Range('MMU_POLITICA').Text, $ws.Range('MMU_REEMPLAZOS').Text) 'LRU | LRU | Evicted 3 · written back 0'
    # víctima con D = 1 (vuelve al swap) y víctima con D = 0 (no)
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    [void]$xl.Run('MmuFijarPolitica', 'FIFO')
    SembrarT20
    [void]$xl.Run('MmuTraducir', 0x005, $true)
    [void]$xl.Run('MemWrite', 0x05, 0x77)
    foreach ($vpnT20 in 1..6) { [void]$xl.Run('MmuTraducir', $vpnT20 * 32, $false) }
    [void]$xl.Run('MmuTraducir', 8 * 32, $false)
    $sucioT20 = "{0} | swap 005h {1:X2}" -f $ws.Range('MMU_AVISO').Text, [int]$xl.Run('SwapLeer', 0x005)
    [void]$xl.Run('MmuTraducir', 9 * 32, $false)
    Comprobar 'T20 · write-back solo si D = 1' ("{0} || {1} | swap 020h {2:X2} | {3}" -f $sucioT20, $ws.Range('MMU_AVISO').Text, [int]$xl.Run('SwapLeer', 0x020), $xl.Run('MmuPaginacion')) 'Page fault: page 8 -> frame 0, evicts page 0 (FIFO, written back) | swap 005h 77 || Page fault: page 9 -> frame 1, evicts page 1 (FIFO) | swap 020h A1 | F=9 E=2 W=1'
    # el marco que se reutiliza sale de la caché (gancho de #7)
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    [void]$xl.Run('Test_Correr', 20000)
    $cacheT20 = [string]$xl.Run('CacheEstado')
    foreach ($vpnT20 in 2, 3, 5, 6, 8, 9) { [void]$xl.Run('MmuTraducir', $vpnT20 * 32, $false) }
    Comprobar 'T20 · la caché olvida el marco 0' ("{0} || {1} | {2}" -f $cacheT20, $xl.Run('CacheEstado'), $xl.Run('MmuPaginacion')) 'L1I 00h | L1D 20h | L2 00h@1 20h@10 -- -- || L1I -- | L1D 20h | L2 -- 20h@10 -- -- | F=8 E=1 W=0'
    # por la CPU: fallo al leer el operando (D3) y al escribir un dato (S1);
    # la instrucción interrumpida termina bien
    [void]$xl.Run('Test_Programa', 'JMP 1Fh|ORG 1Fh|LOAD AX, [80h]|STORE [1A0h], AX|HLT|ORG 80h|DB 5', 21)
    Comprobar 'T20 · fallo en D3 (operando)' ("{0} | {1} | {2}" -f $xl.Run('MmuEstado'), $ws.Range('MMU_AVISO').Text, $xl.Run('MmuPaginacion')) 'VA 020h VPN 1 off 0 PFN 1 PA 20h | Page fault: page 1 -> free frame 1 | F=2 E=0 W=0'
    [void]$xl.Run('Test_Correr', 20)
    Comprobar 'T20 · fallo en S1 (escritura)' ("{0} | {1} | {2} | {3}" -f $xl.Run('MmuEstado'), $xl.Run('BusEstado'), $ws.Range('MMU_AVISO').Text, $ws.Range('ESTADO').Text) 'VA 1A0h VPN 13 off 0 PFN 3 PA 60h | MEM_W VA 1A0h PA 60h W 05h | Page fault: page 13 -> free frame 3 | Fallo de página: la página 13 entra en el marco 3.'
    [void]$xl.Run('Test_Correr', 20000)
    Comprobar 'T20 · el programa termina bien' ("{0} | M[1A0h] = {1} | {2} | {3}" -f ([string]$xl.Run('Test_Regs') -replace ' BX=.*$', ''), $xl.Run('Test_MemV', 0x1A0), (FilaTablaT20 13), (MarcosT20)) 'AX=5 | M?1A0h? = 5 | 13 | 1 | 3 | 1 | 1 | 4 | T 41 | M0 P0 · M1 P1 · M2 P4 · M3 P13'
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T20 · RESET guarda la página 13' ("swap 1A0h {0} | {1} | {2}" -f $xl.Run('SwapLeer', 0x1A0), (MarcosT20), $ws.Range('MMU_REEMPLAZOS').Text) 'swap 1A0h 5 |  | Evicted 0 · written back 0'

    Seccion "20. Paneles de caché (T24)"
    # Test_CachePanel(nivel) lee el panel: indicador | líneas (V Tag Line
    # +0..+7 LRU; en L2 separadas por « / ») | contadores (H aciertos, M
    # fallos y tasa). LineaPanelT24 compara cada línea del panel con el estado
    # de la caché (CacheLinea), y TasaT24 calcula a mano la tasa esperada
    function LineaPanelT24([string]$nivel, [int]$k) {
        $fila = $ws.Range("CACHE_$($nivel)_LIN").Rows($k + 1)
        $bytes = (4..11 | ForEach-Object { $fila.Cells(1, $_).Text }) -join ' '
        $estado = [string]$xl.Run('CacheLinea', $nivel, $k)
        if ($estado -eq '--') { return ('V0 ' + $fila.Cells(1, 1).Text) }
        return $(if ("$($fila.Cells(1, 3).Text)h: $bytes" -eq $estado) { 'igual' } else { "panel $($fila.Cells(1, 3).Text)h: $bytes / caché $estado" })
    }
    function TasaT24([string]$nivel) {
        $h = [int]$xl.Run('CacheAciertos', $nivel); $m = [int]$xl.Run('CacheFallos', $nivel)
        if ($h + $m -eq 0) { return "H 0 . M 0 . - %" }
        $d = [int][Math]::Floor((1000 * $h + [Math]::Floor(($h + $m) / 2)) / ($h + $m))
        return ("H {0} . M {1} . {2}.{3} %" -f $h, $m, [Math]::Floor($d / 10), ($d % 10))
    }
    # sin animar (B24 = R_ANIMAR), salvo en la prueba del viaje animado
    $cpuHoja = $wb.Worksheets.Item('_CPU')
    $animabaT24 = $cpuHoja.Range('B24').Value2
    Set-Valor $cpuHoja.Range('B24') $false
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    $ceroT24 = '0 00 00 00 00 00 00 00 00 00 00 -'
    Comprobar 'T24 · tras LOAD, paneles vacíos' ("{0} || {1} || {2} | {3}" -f $xl.Run('Test_CachePanel', 'L1I'), $xl.Run('Test_CachePanel', 'L1D'), $xl.Run('Test_CachePanel', 'L2'), $ws.Range('CACHE_RAM').Text) "- | $ceroT24 | H 0 . M 0 . - % || - | $ceroT24 | H 0 . M 0 . - % || - | $ceroT24 / $ceroT24 / $ceroT24 / $ceroT24 | H 0 . M 0 . - % | RAM: 0 lines read (0 B) · 0 bytes written · I/O frame 0 (no cache)"
    # la traza de #22 con llamadas directas; en el paso 7 (D 81h) L1D falla
    # y L2 acierta
    $trazaT24 = @(@('I', 0x00), @('D', 0x80), @('W', 0x81), @('I', 0x01), @('D', 0x88), @('W', 0x90), @('D', 0x81), @('D', 0x98), @('D', 0xA0), @('I', 0x02))
    $pasoT24 = 0
    foreach ($pT24 in $trazaT24) {
        $pasoT24++
        if ($pT24[0] -eq 'W') { [void]$xl.Run('CacheEscribir', $pT24[1], 0x5A) } else { [void]$xl.Run('CacheLeer', $pT24[1], $pT24[0]) }
        if ($pasoT24 -eq 7) {
            $paso7T24 = "{0} {1} {2} | {3} {4} | {5}" -f $ws.Range('CACHE_L1I_IND').Text, $ws.Range('CACHE_L1D_IND').Text, $ws.Range('CACHE_L2_IND').Text, $ws.Range('CACHE_L1D_IND').Interior.Color, $ws.Range('CACHE_L2_IND').Interior.Color, $ws.Range('CACHE_L1D_NOTA').Text
        }
    }
    Comprobar 'T24 · paso 7: L1D MISS y L2 HIT' $paso7T24 '- MISS HIT | 13551615 13561798 | D 81h: L1D MISS, L2 HIT * L2'
    Comprobar 'T24 · tras la traza: L1I y L1D' ("{0} | {1} | {2} || {3} | {4} | {5}" -f $ws.Range('CACHE_L1I_IND').Text, (LineaPanelT24 'L1I' 0), $ws.Range('CACHE_L1I_CTA').Text.Replace([string][char]0x00B7, '.'), $ws.Range('CACHE_L1D_IND').Text, (LineaPanelT24 'L1D' 0), $ws.Range('CACHE_L1D_CTA').Text.Replace([string][char]0x00B7, '.')) 'MISS | igual | H 1 . M 2 . 33.3 % || - | igual | H 1 . M 6 . 14.3 %'
    $lruT24 = (0..3 | ForEach-Object { $ws.Range('CACHE_L2_LIN').Cells($_ + 1, 3).Text + '=' + $ws.Range('CACHE_L2_LIN').Cells($_ + 1, 12).Text + ' ' + $ws.Range('CACHE_L2_LIN').Cells($_ + 1, 13).Text }) -join ' / '
    Comprobar 'T24 · L2: líneas, orden LRU y uso' ("{0} | {1} | {2}" -f ((0..3 | ForEach-Object { LineaPanelT24 'L2' $_ }) -join ' '), $lruT24, $ws.Range('CACHE_L2_CTA').Text.Replace([string][char]0x00B7, '.')) 'igual igual igual igual | A0=2 @9 / 80=4 @7 / 00=1 @10 / 98=3 @8 | H 2 . M 7 . 22.2 %'
    Comprobar 'T24 · tráfico con la RAM' ([string]$ws.Range('CACHE_RAM').Text) 'RAM: 6 lines read (48 B) · 2 bytes written · I/O frame 0 (no cache)'
    # el gancho invalida el marco 4: sus líneas de L2 quedan con V = 0, en gris
    [void]$xl.Run('Test_Gancho', 4)
    $vT24 = (1..4 | ForEach-Object { $ws.Range('CACHE_L2_LIN').Cells($_, 1).Text }) -join ' '
    Comprobar 'T24 · gancho: líneas del marco 4 en gris' ("V {0} | color {1} | uso «{2}»" -f $vT24, $ws.Range('CACHE_L2_LIN').Rows(2).Font.Color, $ws.Range('CACHE_L2_LIN').Cells(2, 13).Text) 'V 1 0 1 0 | color 8355711 | uso «»'
    # el marco 7 de E/S no usa ningún nivel
    [void]$xl.Run('CacheLeer', 0xE3, 'D')
    Comprobar 'T24 · E/S: ningún nivel' ("{0} {1} {2} | {3}" -f $ws.Range('CACHE_L1I_IND').Text, $ws.Range('CACHE_L1D_IND').Text, $ws.Range('CACHE_L2_IND').Text, $ws.Range('CACHE_L2_NOTA').Text) '- - - | D E3h: L1D -, L2 - * E/S · I/O frame, not cached'
    # con «Animar datos», la línea viaja RAM -> L2 -> L1 y todo vuelve a su
    # estado de reposo
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    Set-Valor $cpuHoja.Range('B24') $true
    [void]$xl.Run('CacheLeer', 0x00, 'I')
    Set-Valor $cpuHoja.Range('B24') $false
    Comprobar 'T24 · viaje animado y reposo' ("{0} | {1} {2} | {3} {4} | {5}" -f (LineaPanelT24 'L1I' 0), $ws.Shapes.Item('G_CACHE_D').Line.DashStyle, $ws.Shapes.Item('G_L2_L1I').Line.DashStyle, $ws.Range('CACHE_L1I_LIN').Interior.Color, $ws.Range('CACHE_L2_LIN').Rows(1).Interior.Color, ($ws.Range('MEM_GRID').Cells(1, 1).Interior.Color -ne 10086143)) 'igual | 4 4 | 16777215 16777215 | True'
    # por la CPU: el ejemplo 1 entero; los contadores y la tasa del panel son
    # los de la caché, y cada línea del panel es la de la caché
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Test_Correr', 20000)
    $ctaT24 = ('L1I', 'L1D', 'L2' | ForEach-Object { $ws.Range("CACHE_$($_)_CTA").Text.Replace([string][char]0x00B7, '.') }) -join ' || '
    Comprobar 'T24 · ejemplo 1: contadores y tasas' $ctaT24 (('L1I', 'L1D', 'L2' | ForEach-Object { TasaT24 $_ }) -join ' || ')
    Comprobar 'T24 · ejemplo 1: líneas = caché' ("{0} {1} {2}" -f (LineaPanelT24 'L1I' 0), (LineaPanelT24 'L1D' 0), ((0..3 | ForEach-Object { LineaPanelT24 'L2' $_ }) -join ' ')) 'igual igual *'
    [void]$xl.Run('Btn_Reset')
    # [bool] (T47): tras la sección 19, el enlace COM de PowerShell rechaza
    # («Specified cast is not valid») volver a escribir en Value2 el Boolean
    # leído de Excel, aunque B24 vale True igual que sin la 19; un Boolean
    # nuevo con el mismo valor sí se escribe
    $cpuHoja.Range('B24').Value2 = [bool]$animabaT24
    Comprobar 'T24 · RESET vacía los paneles' ("{0} || {1}" -f $xl.Run('Test_CachePanel', 'L1D'), $ws.Range('CACHE_RAM').Text) "- | $ceroT24 | H 0 . M 0 . - % || RAM: 0 lines read (0 B) · 0 bytes written · I/O frame 0 (no cache)"
    Comprobar 'T24 · ajuste de animación restaurado' ("{0} = {1}" -f $cpuHoja.Range('B24').Value2, $animabaT24) ("{0} = {0}" -f $animabaT24)

    Seccion "21. Instrucciones IN y OUT (T27)"
    # IN reg, [KBD] (B0h-B3h) y OUT [LCD], reg (B4h-B7h): 1 byte, ciclo de
    # bus con IO_R / IO_W y el puerto (KBD = 00h, LCD = 01h) en el bus de
    # direcciones. No tocan los flags ni la interfaz de memoria
    $resT27 = [string]$xl.Run('Test_Programa', 'IN AX, [KBD]|IN DX, [KBD]|OUT [LCD], BX|OUT [LCD], CX|HLT', 0)
    Comprobar 'T27 · ensamblado de IN y OUT' ("{0} | {1} {2} {3} {4} | {5} / {6}" -f ($resT27 -replace ' \|.*$', ''), $xl.Run('Test_Editor', 1), $xl.Run('Test_Editor', 2), $xl.Run('Test_Editor', 3), $xl.Run('Test_Editor', 4), $xl.Run('Test_Texto', 0xB0, 0), $xl.Run('Test_Texto', 0xB7, 0)) 'OK | 000 | B0 001 | B3 002 | B5 003 | B6 | IN AX, `[KBD`] / OUT `[LCD`], DX'
    $erroresT27 = @(
        @('IN AX, [LCD]',        'IN AX, [LCD]|HLT',      'ERR*no soportada*'),
        @('OUT [KBD], AX',       'OUT [KBD], AX|HLT',     'ERR*no soportada*'),
        @('KBD como etiqueta',   'KBD: DB 1|HLT',         'ERR*reservado*')
    )
    foreach ($er in $erroresT27) { Comprobar "T27 · error: $($er[0])" ([string]$xl.Run('Test_Programa', $er[1], 0)) $er[2] }
    # «HOLA» en la cola y cuatro IN: cada registro recibe un código
    [void]$xl.Run('Test_Programa', 'IN AX, [KBD]|IN BX, [KBD]|IN CX, [KBD]|IN DX, [KBD]|HLT', 0)
    [void]$xl.Run('TecladoEscribir', 'HOLA')
    [void]$xl.Run('Test_Correr', 20000)
    Comprobar 'T27 · HOLA con cuatro IN' ("{0} | {1} | {2}" -f $xl.Run('Test_Regs'), $xl.Run('TecladoEstado'), $xl.Run('Test_Accesos')) 'AX=72 BX=79 CX=76 DX=65 | H=4 T=4 N=0 | | I=5 D=0 W=0'
    # cola vacía: IN da 00h y los flags no cambian (con ZF = 0 y con ZF = 1)
    Comprobar 'T27 · cola vacía, flags 0000' ([string]$xl.Run('Test_Instr', 0xB0, 0, '9,9,9,9', '0000', 0x5A)) '0 9 9 9|0000|01h|5Ah|-'
    Comprobar 'T27 · cola vacía, flags 1111' ([string]$xl.Run('Test_Instr', 0xB2, 0, '9,9,9,9', '1111', 0x5A)) '9 9 0 9|1111|01h|5Ah|-'
    Comprobar 'T27 · OUT no toca los flags' ("{0} | «{1}»" -f $xl.Run('Test_Instr', 0xB5, 0, '0,65,0,0', '1010', 0x5A), $xl.Run('LcdTexto')) '0 65 0 0|1010|01h|5Ah|- | «A       »'
    # IN paso a paso: E1 pone el puerto en el MAR, E2 es el ciclo IO_R con
    # En_KBD = 1 y S1 lo pasa al registro (En_KBD vuelve a 0)
    [void]$xl.Run('Test_Programa', 'IN AX, [KBD]|HLT', 0)
    [void]$xl.Run('TecladoEscribir', 'Z')
    Comprobar 'T27 · IN: micro-operaciones' ([string]$xl.Run('Test_BusPasos', 8)) 'F1 -- | F2 MEM_R VA 000h PA 00h R B0h | F3 -- | F4 -- | F5 -- | D1 -- | E1 -- | E2 IO_R PA 00h R 5Ah'
    Comprobar 'T27 · IN: E2 en el mapa' ("{0} | {1} | {2}" -f $xl.Run('Test_BusMapa'), $ws.Range('KBD_BUFFER').Text, $xl.Run('Test_Reg', 'MAR', -1)) 'VA --- | Port 00h (on) | Read 5Ah (on) | MEM_R=0  MEM_W=0  IO_R=1  IO_W=0 (on) | en uso: DIR DATR CTL | Tri-state buffer: En_KBD = 1, drives the data bus | 0 | 000h'
    Comprobar 'T27 · IN: S1 y En_KBD a 0' ("{0} | {1} | {2}" -f $xl.Run('Test_BusPasos', 1), ([string]$xl.Run('Test_Regs') -replace ' BX=.*$', ''), $ws.Range('KBD_BUFFER').Text) 'S1 -- | AX=90 | Tri-state buffer: En_KBD = 0, Z (off the data bus)'
    # OUT paso a paso: S1 es el ciclo IO_W con Ld_LCD = 1
    [void]$xl.Run('Test_Programa', 'MOV AX, 4Bh|OUT [LCD], AX|HLT', 0)
    [void]$xl.Run('Test_BusPasos', 13)
    Comprobar 'T27 · OUT: micro-operaciones' ([string]$xl.Run('Test_BusPasos', 9)) 'F1 -- | F2 MEM_R VA 002h PA 02h R B4h | F3 -- | F4 -- | F5 -- | D1 -- | E1 -- | E2 -- | S1 IO_W PA 01h W 4Bh'
    Comprobar 'T27 · OUT: el LCD guarda el dato' ("{0} | «{1}» | {2}" -f ($ws.Range('LCD_LD').Text -replace "`n", ' '), $xl.Run('LcdTexto'), $xl.Run('LcdCursor')) 'Ld_LCD 1 | «K       » | 1'
    [void]$xl.Run('Test_BusPasos', 1)
    Comprobar 'T27 · OUT: Ld_LCD vuelve a 0' ($ws.Range('LCD_LD').Text -replace "`n", ' ') 'Ld_LCD 0'
    # cuatro OUT escriben «HOLA» en el LCD
    $resT27 = [string]$xl.Run('Test_Programa', 'MOV AX, 48h|OUT [LCD], AX|MOV AX, 4Fh|OUT [LCD], AX|MOV BX, 4Ch|OUT [LCD], BX|MOV CX, 41h|OUT [LCD], CX|HLT', 20000)
    Comprobar 'T27 · HOLA con cuatro OUT' ("{0} | «{1}» | {2}" -f ($resT27 -replace ' HLT$', ''), $xl.Run('LcdTexto'), $xl.Run('LcdCursor')) 'OK | AX=79 BX=76 CX=65 DX=0 ZF=0 CF=0 SF=0 OF=0 | «HOLA    » | 4'
    # sondeo: con la cola vacía el bucle IN / CMP / JZ sigue esperando; al
    # llegar una tecla sale y la guarda
    [void]$xl.Run('Test_Programa', 'espera: IN AX, [KBD]|CMP AX, 0|JZ espera|STORE [80h], AX|HLT', 0)
    $esperaT27 = [string]$xl.Run('Test_Correr', 120)
    [void]$xl.Run('TecladoEscribir', 'K')
    $finT27 = [string]$xl.Run('Test_Correr', 20000)
    Comprobar 'T27 · sondeo con CMP y JZ' ("{0} | {1} | M[80h] = {2}" -f ($esperaT27 -replace ' instr=.*$', ''), ($finT27 -replace ' micro=.*$', ''), $xl.Run('Test_MemV', 0x80)) 'CORRIENDO micro=120 | HALT | M?80h? = 75'
    # la hoja Teoria ya lista IN y OUT entre las instrucciones
    $teoriaT27 = $wb.Worksheets.Item('Teoria').UsedRange
    Comprobar 'T27 · IN y OUT en la hoja Teoria' ("{0} | {1}" -f ($null -ne $teoriaT27.Find('IN AX, [KBD]')), ($null -ne $teoriaT27.Find('OUT [LCD], DX'))) 'True | True'

    Seccion "22. Micro-palabra (T14)"
    # Test_ControlAccion da la palabra horizontal de 32 bits de una acción y
    # su vertical, en hex ("A0000000 1100"): la especificación del README
    $accionesT14 = @(
        @('F1 XFER PC>MAR',          'XFER', 'PC', 'MAR', $false, 'A0000000 1100'),
        @('F2 MEMREAD',              'MEMREAD', 'INSTR', '', $false, '14000000 0208'),
        @('F3 XFER MDR>IR',          'XFER', 'MDR', 'IROP', $false, '03000000 3300'),
        @('F4 ALU PC + 1',           'ALU', 'INCPC', '', $false, '000D4000 0090'),
        @('F5 XFER ALU>PC',          'XFER', 'ALU', 'PC', $false, '40001000 4500'),
        @('D4 XFER MDR>IR.op',       'XFER', 'MDR', 'IRARG', $false, '02800000 3400'),
        @('MEMWRITE (STORE)',        'MEMWRITE', '', '', $false, '0A000000 3004'),
        @('IOREAD (IN)',             'IOREAD', '', '', $false, '0400000A 9202'),
        @('IOWRITE (OUT)',           'IOWRITE', '', '', $false, '02000005 3C01'),
        @('ALU ADD',                 'ALU', 'ADD', '', $false, '00006000 0010'),
        @('ALU CMP (= SUB)',         'ALU', 'CMP', '', $false, '0000E000 0020'),
        @('ALU INC (Op2 = 1)',       'ALU', 'INC', '', $false, '00056000 0030'),
        @('ALU NOT (sin flags)',     'ALU', 'NOT', '', $false, '0003C000 0080'),
        @('XFER AX>TMP1',            'XFER', 'AX', 'REN1', $false, '00200400 5600'),
        @('XFER IR.op>AX (MOV)',     'XFER', 'IRARG', 'AX', $false, '00400800 2800'),
        @('JMPIF con salto',         'JMPIF', '', '', $true, '40400000 2500'),
        @('JMPIF sin salto',         'JMPIF', '', '', $false, '00000000 0000'),
        @('DECODE: solo el Sequencer', 'DECODE', '', '', $false, '00000000 0000')
    )
    foreach ($ac in $accionesT14) { Comprobar ("T14 · " + $ac[0]) ([string]$xl.Run('Test_ControlAccion', $ac[1], $ac[2], $ac[3], $ac[4])) $ac[5] }
    # controles de errores esperados: sin codificación vertical (dos
    # emisores, o una combinación de la ALU fuera de la tabla) y un código
    # vertical fuera de la tabla, que no activa nada
    $dosEmT14 = '1' + ('0' * 20) + '1' + ('0' * 10)                        # En_PC y En_AX
    $aluMalT14 = ('0' * 12) + '1' + ('0' * 4) + '1' + ('0' * 14)           # SEL_A y Ld_ALU sin INC
    Comprobar 'T14 · sin vertical: errores esperados' ("«{0}» «{1}» | {2}" -f $xl.Run('ControlCodificar', $dosEmT14), $xl.Run('ControlCodificar', $aluMalT14), $xl.Run('ControlDecodificar', '1111111111110000')) ("«» «» | {0}" -f ('0' * 32))
    # la búsqueda real del ejemplo 2: F1 a F5 y el panel tras F5
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    Comprobar 'T14 · F1 a F5 del ejemplo 2' ([string]$xl.Run('Test_ControlPasos', 5)) 'F1 A0000000 1100 | F2 14000000 0208 | F3 03000000 3300 | F4 000D4000 0090 | F5 40001000 4500'
    Comprobar 'T14 · panel tras F5' ([string]$xl.Run('Test_ControlPanel')) 'Ld_PC En_ALU | H 0x40001000 · 0100 0000 0000 0000 0001 0000 0000 0000 | V 0x4500 = EMISOR ALU, DESTINO PC, ALU -, MEM/IO 0000'
    Comprobar 'T14 · colores: En, Ld y apagado' ("{0} {1} {2}" -f $ws.Shapes.Item('CW_En_ALU').Fill.ForeColor.RGB, $ws.Shapes.Item('CW_Ld_PC').Fill.ForeColor.RGB, $ws.Shapes.Item('CW_MEM_R').Fill.ForeColor.RGB) '3243501 3506772 15921906'
    # control negativo de la comprobación con los buses: en D1 no hay bus, y
    # una palabra que no es la de F2 no coincide con lo que muestran en F2
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    [void]$xl.Run('Test_ControlPasos', 2)
    $obsT14 = [string]$xl.Run('ControlObservado')
    Comprobar 'T14 · F2: palabra = buses; otra no' ("{0} | {1}" -f ([string]$xl.Run('ControlComparable', [string]$xl.Run('ControlPalabra')) -eq $obsT14), ([string]$xl.Run('ControlComparable', [string]$xl.Run('ControlDerivar', 'MEMWRITE', '', '', $false)) -eq $obsT14)) 'True | False'
    # ida y vuelta horizontal -> vertical -> horizontal, palabra = buses
    # tri-estado (T13) y la fila del Log, en cada micro-operación del
    # ejemplo 1 y de un programa con memoria, ALU, E/S y saltos
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    Comprobar 'T14 · ejemplo 1 entero' ("{0} | colisiones {1}" -f $xl.Run('Test_ControlRevisar', 20000), $xl.Run('TriColisiones')) 'OK 470 pasos, * palabras distintas | colisiones 0'
    [void]$xl.Run('Test_Programa', 'MOV AX, 5|MOV BX, 3|STORE [90h], AX|LOAD CX, [90h]|ADD AX, BX|SUB AX, BX|AND AX, BX|OR AX, BX|XOR AX, BX|CMP AX, BX|NOT AX|INC CX|DEC DX|OUT [LCD], AX|IN BX, [KBD]|JZ fin|JMP fin|fin: HLT', 0)
    Comprobar 'T14 · memoria, ALU, E/S y saltos' ([string]$xl.Run('Test_ControlRevisar', 20000)) 'OK * pasos, * palabras distintas'
    # el Log: cabeceras y la primera fila (F1) en hex, binario y vertical
    $lgT14 = $wb.Worksheets.Item('Log')
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Test_Correr', 5)
    Comprobar 'T14 · Log: columnas T, U y V' ("{0} | {1} | {2} || {3} | {4} | {5}" -f $lgT14.Range('T1').Text, $lgT14.Range('U1').Text, $lgT14.Range('V1').Text, $lgT14.Range('T2').Text, $lgT14.Range('U2').Text, $lgT14.Range('V2').Text) 'Control (hex) | Control (binario) | Vertical || 0xA0000000 | 1010 0000 0000 0000 0000 0000 0000 0000 | 0x1100'
    # RESET deja el panel a cero
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T14 · RESET: panel a cero' ([string]$xl.Run('Test_ControlPanel')) '- | H 0x00000000 · 0000 0000 0000 0000 0000 0000 0000 0000 | V 0x0000 = EMISOR -, DESTINO -, ALU -, MEM/IO 0000'
    # la especificación del README es la de ModControl
    $readmeT14 = (Get-Content "$RaizProyecto\README.md" -Raw -Encoding UTF8) -replace "
", "`n"
    Comprobar 'T14 · especificación en el README' ($readmeT14.Contains([string]$xl.Run('Doc_ControlMarkdown'))) 'True'

    Seccion "23. Cargador en las páginas virtuales (T21)"
    # LOAD escribe cada byte en su dirección virtual del swap con su origen
    # (fila del editor y tipo I/O/D); la RAM queda vacía y todas las páginas
    # con P = 0. OrigenT21 compara el swap con las columnas Dir y Hex del
    # editor, byte a byte, y cuenta lo que no coincide (-SoloCodigo: sin las
    # líneas DB, que la ejecución puede cambiar)
    function OrigenT21([switch]$SoloCodigo) {
        $cod = $ws.Range('EDITOR_COD'); $dir = $ws.Range('EDITOR_DIR'); $hex = $ws.Range('EDITOR_HEX')
        $n = 0; $mal = @(); $suma = 0
        for ($f = 1; $f -le $cod.Rows.Count; $f++) {
            $h = [string]$hex.Cells($f, 1).Value2
            if (-not $h) { continue }
            $d0 = [Convert]::ToInt32([string]$dir.Cells($f, 1).Value2, 16)
            $esDato = ([string]$cod.Cells($f, 1).Value2) -match '\bDB\b'
            if ($SoloCodigo -and $esDato) { continue }
            $bytes = $h.Split(' ')
            for ($k = 0; $k -lt $bytes.Count; $k++) {
                $va = $d0 + $k; $b = [Convert]::ToInt32($bytes[$k], 16); $n++; $suma += $b
                $tipo = if ($esDato) { 'D' } elseif ($k -eq 0) { 'I' } else { 'O' }
                $obt = '{0:X2} {1} {2}' -f [int]$xl.Run('SwapLeer', $va), $xl.Run('SwapFilaEditor', $va), $xl.Run('SwapTipo', $va)
                if ($obt -ne ('{0:X2} {1} {2}' -f $b, $f, $tipo)) { $mal += ('{0:X3}h {1}' -f $va, $obt) }
            }
        }
        $resto = ($wb.Worksheets.Item('_Swap').Range('A1:A512').Value2 | Measure-Object -Sum).Sum - $suma
        return ('{0} bytes, {1} distintos{2}, resto del swap {3}' -f $n, $mal.Count, $(if ($mal) { ' (' + $mal[0] + ')' }), $resto)
    }
    function ResidentesT21 { @(0..15 | Where-Object { [int]$xl.Run('SwapResidente', $_) -ge 0 } | ForEach-Object { 'P{0}>M{1}' -f $_, $xl.Run('SwapResidente', $_) }) -join ' ' }
    $ramT21 = $wb.Worksheets.Item('_RAM')
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    $fila0T21 = [int]$xl.Run('SwapFilaEditor', 0)
    Comprobar 'T21 · LOAD: el swap es el ensamblado' (OrigenT21) '26 bytes, 0 distintos, resto del swap 0'
    Comprobar 'T21 · LOAD: RAM vacía y P = 0' ("RAM {0} | residentes «{1}» | celda de 000h {2} | tipo de 00h «{3}» | {4}" -f ($ramT21.Range('A1:A256').Value2 | Measure-Object -Sum).Sum, (ResidentesT21), $xl.Run('AccesoDireccionFisica', 0), $xl.Run('MemTipo', 0), $xl.Run('MmuPaginacion')) 'RAM 0 | residentes «» | celda de 000h -1 | tipo de 00h «» | F=0 E=0 W=0'
    Comprobar 'T21 · el editor resalta la línea de 000h' ("{0} | {1}" -f ($fila0T21 -gt 0), $ws.Range('EDITOR_COD').Cells($fila0T21, 1).Interior.Color) 'True | 10086143'
    # el primer fetch (F2) falla en la página 0, que entra en el marco 0; la
    # celda 00h toma el tipo de su dirección virtual (en negrita, I)
    [void]$xl.Run('Test_Correr', 2)
    Comprobar 'T21 · el primer fetch trae la página 0' ("{0} | {1} | {2} | 00h={3:X2} swap={4:X2} | tipo «{5}» negrita {6}" -f $ws.Range('MMU_AVISO').Text, $xl.Run('MmuPaginacion'), (ResidentesT21), [int]$xl.Run('Test_Mem', 0), [int]$xl.Run('SwapLeer', 0), $xl.Run('MemTipo', 0), $ws.Range('MEM_GRID').Cells(1, 1).Font.Bold) 'Page fault: page 0 -> free frame 0 | F=1 E=0 W=0 | P0>M0 | 00h=* swap=* | tipo «I» negrita True'
    Comprobar 'T21 · 00h: el byte del swap' (([int]$xl.Run('Test_Mem', 0)) -eq ([int]$xl.Run('SwapLeer', 0))) 'True'
    # el ejemplo 1 entero: PROD = 5 x 3; los datos (página 4) van al marco 1
    $finT21 = [string]$xl.Run('Test_Correr', 20000)
    [void]$xl.Run('MemInspeccionar', 0x20)
    Comprobar 'T21 · ejemplo 1 desde el swap' ("{0} | M[82h] = {1} | {2} | {3} | {4} | {5}" -f ($finT21 -replace ' micro=.*$', ''), $xl.Run('Test_MemV', 0x82), (ResidentesT21), $xl.Run('MmuPaginacion'), $ws.Range('INSP_MNEM').Text, ([string]$ws.Range('INSP_DIR').Value2 -replace '^.*  ', '')) 'HALT | M?82h? = 15 | P0>M0 P4>M1 | F=2 E=0 W=0 | Dato (DB) | VA 080h'
    # con la MMU, 0A0h y 1A0h son dos datos distintos (antes, error de
    # ensamblado por compartir celda); el solapamiento sigue siendo error
    $resT21 = [string]$xl.Run('Test_Programa', 'LOAD AX, [0A0h]|LOAD BX, [1A0h]|HLT|ORG 0A0h|DB 1|ORG 1A0h|DB 2', 20000)
    Comprobar 'T21 · 0A0h y 1A0h, dos datos' ("{0} | swap {1} {2} | tipos {3} {4}" -f ($resT21 -replace ' CX=.*$', ''), $xl.Run('SwapLeer', 0xA0), $xl.Run('SwapLeer', 0x1A0), $xl.Run('SwapTipo', 0xA0), $xl.Run('SwapTipo', 0x1A0)) 'OK | AX=1 BX=2 | swap 1 2 | tipos D D'
    Comprobar 'T21 · el solapamiento sigue fallando' ([string]$xl.Run('Test_Programa', 'ORG 10h|DB 1|ORG 10h|DB 2|HLT', 0)) 'ERR*Solapamiento*010h*'
    # RESET: el swap conserva el código y el origen de cada byte, y PROD = 15
    # tras el write-back; los marcos 0-6 quedan a 00h (T46) y todas las
    # páginas a P = 0, así que la celda 00h ya no tiene tipo
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Test_Correr', 20000)
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T21 · RESET conserva swap y origen' ("{0} | 082h={1} | tipo de 000h {2} fila {3} | RAM 00h-DFh {6} | celda 00h sin tipo «{4}» | residentes «{5}»" -f ((OrigenT21 -SoloCodigo) -replace ', resto.*$', ''), $xl.Run('SwapLeer', 0x82), $xl.Run('SwapTipo', 0), ([int]$xl.Run('SwapFilaEditor', 0) -eq $fila0T21), $xl.Run('MemTipo', 0), (ResidentesT21), ($ramT21.Range('A1:A224').Value2 | Measure-Object -Sum).Sum) '* bytes, 0 distintos | 082h=15 | tipo de 000h I fila True | RAM 00h-DFh 0 | celda 00h sin tipo «» | residentes «»'
    Comprobar 'T21 · tras RESET vuelve a ejecutarse' ("{0} | {1}" -f ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), $xl.Run('MmuPaginacion')) 'HALT | F=2 E=0 W=0'

    Seccion "24. Identidad del equipo en el libro (T31)"
    # la banda de cabecera (fila 1) en el fondo del logo, el logo entero con
    # su margen, los textos con la paleta de T02 y su contraste (WCAG), y la
    # leyenda única del mapa. Colores en BGR, como los da Excel
    function BgrT31([string]$hex) { return [Convert]::ToInt32($hex.Substring(4, 2) + $hex.Substring(2, 2) + $hex.Substring(0, 2), 16) }
    function LuzT31([int]$bgr) {
        $lum = 0.0; $pesos = @(0.2126, 0.7152, 0.0722)
        for ($k = 0; $k -lt 3; $k++) {
            $c = (($bgr -shr (8 * $k)) -band 0xFF) / 255.0
            $lin = if ($c -le 0.03928) { $c / 12.92 } else { [Math]::Pow(($c + 0.055) / 1.055, 2.4) }
            $lum += $pesos[$k] * $lin
        }
        return $lum
    }
    function ContrasteT31([int]$a, [int]$b) { $la = LuzT31 $a; $lb = LuzT31 $b; return ([Math]::Max($la, $lb) + 0.05) / ([Math]::Min($la, $lb) + 0.05) }
    $fondoT31 = BgrT31 '0E1B14'
    $ultimaColT31 = $ws.Range('MEM_GRID').Column + 60
    Comprobar 'T31 · banda en el fondo del logo' ("{0} | {1} | {2}" -f ($ws.Range('A1').Interior.Color -eq $fondoT31), ($ws.Cells(1, $ultimaColT31).Interior.Color -eq $fondoT31), [double]$ws.Rows(1).Height) 'True | True | 93'
    $logoT31 = $ws.Shapes.Item('IMG_LOGO')
    $pfT31 = $logoT31.PictureFormat
    $margenT31 = [Math]::Min([Math]::Min($logoT31.Top, $logoT31.Left), [double]$ws.Rows(1).Height - $logoT31.Top - $logoT31.Height)
    Comprobar 'T31 · logo entero, cuadrado y con margen' ("tipo {0} | {1:N0} x {2:N0} pt | recorte {3} {4} {5} {6} | margen >= 10 %: {7} | >= 2,5 cm: {8}" -f $logoT31.Type, $logoT31.Width, $logoT31.Height, $pfT31.CropLeft, $pfT31.CropTop, $pfT31.CropRight, $pfT31.CropBottom, ($margenT31 -ge 0.1 * $logoT31.Width), ($logoT31.Width -ge 70.9)) 'tipo 13 | 74 x 74 pt | recorte 0 0 0 0 | margen >= 10 %: True | >= 2,5 cm: True'
    # EF-26: la banda identifica el Examen Final y suma la línea de la cátedra
    $textosT31 = @(@('LBL_EQUIPO', 'EDEBDE', 'En mi compu sí le daba'), @('LBL_INTEGRANTES', 'BCBEB1', 'Leonardo Durán · Luna Gallego · Belén Mejía'),
        @('LBL_PROYECTO', '2DA865', 'Simulador de CPU de 8 bits · Von Neumann · Arquitectura de Computadoras (SIS-131) · Examen Final'),
        @('LBL_CATEDRA', 'BCBEB1', 'UCB «San Pablo» · Santa Cruz · Ing. Paulo César Loayza Carrasco · II-2026'))
    foreach ($tx in $textosT31) {
        $tr = $ws.Shapes.Item($tx[0]).TextFrame2.TextRange
        $colorT31 = [int]$tr.Font.Fill.ForeColor.RGB
        Comprobar ("T31 · {0}: paleta y contraste" -f $tx[0]) ("{0} | color {1} | {2:N2}:1 >= 4,5: {3}" -f $tr.Text, ($colorT31 -eq (BgrT31 $tx[1])), (ContrasteT31 $colorT31 $fondoT31), ((ContrasteT31 $colorT31 $fondoT31) -ge 4.5)) ("{0} | color True | *:1 >= 4,5: True" -f $tx[2])
    }
    Comprobar 'T31 · sin la reserva del logo' (@($ws.Shapes | ForEach-Object { $_.Name }) -contains 'RES_LOGO') 'False'
    # EF-26: ninguna celda de ninguna hoja ni ninguna forma de Simulador dice
    # «Segundo Parcial» o «Second Partial» (el libro es el del Examen Final).
    # Se leen los valores de golpe (UsedRange) para no recorrer celda a celda
    $parcialT31 = @()
    foreach ($hojaT31 in $wb.Worksheets) {
        foreach ($valT31 in @($hojaT31.UsedRange.Value2)) { if ($valT31 -is [string] -and $valT31 -match 'Segundo Parcial|Second Partial') { $parcialT31 += "$($hojaT31.Name): $valT31" } }
    }
    foreach ($formaT31 in $ws.Shapes) { try { $txtT31 = [string]$formaT31.TextFrame2.TextRange.Text } catch { $txtT31 = '' }; if ($txtT31 -match 'Segundo Parcial|Second Partial') { $parcialT31 += "forma $($formaT31.Name)" } }
    Comprobar 'T31 · el libro no dice «Segundo Parcial»' ("{0} apariciones" -f $parcialT31.Count) '0 apariciones'
    # una sola leyenda de buses y estados, con los colores del mapa, y la
    # de la matriz de RAM en el mismo idioma
    Comprobar 'T31 · leyenda única del mapa' ([string]$ws.Shapes.Item('LBL_LEYENDA_DIAG').TextFrame2.TextRange.Text) 'Legend · buses: blue address · light blue virtual address · green data · purple control · orange = path in use · dashed = idle or reserved · amber = register just changed · navy = current value · tri-state: value = En, Ld, Z, X = collision'
    # (EF-13: el origen de cada byte, lo libre, el marco 7 y el último acceso)
    $leyMemT31 = $ws.Range('MEM_GRID').Rows(16).Offset(1, 0)
    Comprobar 'T31 · leyenda de la matriz' ((2, 5, 8, 10, 12, 14, 16 | ForEach-Object { [string]$leyMemT31.Cells(1, $_).Value2 }) -join ' | ') 'opcode | operand | data | free | I/O | read | written'
    # la política de T43: al abrir, la vista general al 50 % desde A1 y el
    # seguimiento apagado. Con la aplicación minimizada Excel no da el valor
    # de los controles de formulario: se restaura un momento para leerlo (T36)
    $zoomT31 = $xl.ActiveWindow.Zoom; $filaT31 = $xl.ActiveWindow.ScrollRow
    $xl.WindowState = -4143; $seguirT31 = $ws.Shapes.Item('CTL_SEGUIR').ControlFormat.Value; $xl.WindowState = -4140
    Comprobar 'T31 · vista inicial de T43' ("{0} | fila {1} | seguir {2}" -f $zoomT31, $filaT31, $seguirT31) '50 | fila 1 | seguir -4146'

    Seccion "25. RESET: write-back y marcos vacíos (T46)"
    # el ejemplo 2 deja la página 4 sucia en la RAM (C = 8 en 082h, aún 00h
    # en el swap). RESET la devuelve al swap ANTES de poner a 00h los marcos
    # 0-6; el marco 7 lo reinician sus dispositivos (cola y búfer del LCD a
    # 00h) y su zona reservada F0h-FFh no se toca
    $ramT46 = $wb.Worksheets.Item('_RAM')
    function NoCeroT46 { @($ramT46.Range('A1:A224').Value2 | Where-Object { [int]$_ -ne 0 }).Count }
    function MarcosT46 {
        $m = @{}
        for ($q = 0; $q -lt 16; $q++) { $f = [int]$xl.Run('SwapResidente', $q); if ($f -ge 0) { $m[$f] = $q } }
        return (($m.Keys | Sort-Object | ForEach-Object { 'M{0} P{1}' -f $_, $m[$_] }) -join ' · ')
    }
    function SwapT46([int]$d, [int]$n) { (0..($n - 1) | ForEach-Object { '{0:X2}' -f [int]$xl.Run('SwapLeer', $d + $_) }) -join ' ' }
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    $codigoT46 = SwapT46 0 11
    [void]$xl.Run('Test_Correr', 20000)
    [void]$xl.Run('TecladoEscribir', 'AB')
    [void]$xl.Run('LcdEscribir', 0x4F)
    [void]$xl.Run('MemWrite', 0xF5, 0x77)
    Comprobar 'T46 · antes: página 4 sucia en la RAM' ("{0} | D={1} | swap 082h {2} | bytes no nulos en 000h-0DFh: {3}" -f (MarcosT46), $xl.Run('TablaSucia', 4), $xl.Run('SwapLeer', 0x82), ((NoCeroT46) -gt 0)) 'M0 P0 · M1 P4 | D=True | swap 082h 0 | bytes no nulos en 000h-0DFh: True'
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T46 · write-back antes de borrar' ("código {0} | datos {1}" -f ((SwapT46 0 11) -eq $codigoT46), (SwapT46 0x80 3)) 'código True | datos 05 03 08'
    Comprobar 'T46 · marcos 0-6 a 00h' ("{0} bytes no nulos | celda 00h «{1}» negrita {2}" -f (NoCeroT46), $ws.Range('MEM_GRID').Cells(1, 1).Text, $ws.Range('MEM_GRID').Cells(1, 1).Font.Bold) '0 bytes no nulos | celda 00h «00» negrita False'
    $flagsT46 = (0..15 | ForEach-Object { '{0}{1}{2}' -f [int]([int]$xl.Run('SwapResidente', $_) -ge 0), [int][bool]$xl.Run('TablaSucia', $_), [int][bool]$xl.Run('TablaReferida', $_) } | Sort-Object -Unique) -join ' '
    Comprobar 'T46 · todas las páginas P = D = R = 0' $flagsT46 '000'
    Comprobar 'T46 · caché, contadores y MMU a cero' ("{0} | {1} | {2} | {3}" -f $xl.Run('CacheEstado'), $xl.Run('Test_Accesos'), $xl.Run('MmuPaginacion'), $xl.Run('MmuContadores')) 'L1I -- | L1D -- | L2 -- -- -- -- | I=0 D=0 W=0 | F=0 E=0 W=0 | T=0 F=0'
    Comprobar 'T46 · marco 7: dispositivos y F0h-FFh' ("{0} | E0h {1:X2} E8h {2:X2} | F5h {3:X2}" -f $xl.Run('TecladoEstado'), [int]$xl.Run('Test_Mem', 0xE0), [int]$xl.Run('Test_Mem', 0xE8), [int]$xl.Run('Test_Mem', 0xF5)) 'H=0 T=0 N=0*| E0h 00 E8h 00 | F5h 77'
    Comprobar 'T46 · el swap conserva el origen' ("{0} {1}" -f $xl.Run('SwapTipo', 0), ([int]$xl.Run('SwapFilaEditor', 0) -gt 0)) 'I True'
    # tras RESET la primera búsqueda vuelve a traer la página 0 por un fallo
    # real, y el programa se repite con los datos del swap (C = 8 otra vez)
    [void]$xl.Run('Test_Correr', 2)
    Comprobar 'T46 · tras RESET, fallo en la página 0' ("{0} | {1} | 00h = swap: {2}" -f $ws.Range('MMU_AVISO').Text, $xl.Run('MmuPaginacion'), ([int]$xl.Run('Test_Mem', 0) -eq [int]$xl.Run('SwapLeer', 0))) 'Page fault: page 0 -> free frame 0 | F=1 E=0 W=0 | 00h = swap: True'
    Comprobar 'T46 · y el programa termina igual' ("{0} | M[82h] = {1} | {2}" -f ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), $xl.Run('Test_MemV', 0x82), $xl.Run('MmuPaginacion')) 'HALT | M?82h? = 8 | F=2 E=0 W=0'
    # LOAD sigue igual: RAM vacía, P = 0 y fallo en la primera búsqueda
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    [void]$xl.Run('Test_Correr', 2)
    Comprobar 'T46 · LOAD y primer fallo' ("{0} | {1}" -f $ws.Range('MMU_AVISO').Text, $xl.Run('MmuPaginacion')) 'Page fault: page 0 -> free frame 0 | F=1 E=0 W=0'

    Seccion "27. Reglas de los buses (T15)"
    # Test_ControlInyectar aplica las reglas a un pulso inyectado (cada En
    # pone su componente en su bus, cada Ld lo carga, MEM/IO van en la
    # palabra); una infracción detiene la CPU y dice qué señales chocan
    $cargaT15 = '2. c = a + b (diapositiva C++ y ASM)'
    [void]$xl.Run('Test_Cargar', $cargaT15)
    Comprobar 'T15 · En_AX + En_BX: colisión en INT' ([string]$xl.Run('Test_ControlInyectar', 'En_AX En_BX Ld_MDR')) 'bus INT: En_AX + En_BX | HALT'
    Comprobar 'T15 · aviso en estado, panel y cuenta' ("{0} || {1} || {2}" -f $ws.Range('ESTADO').Text, $ws.Shapes.Item('CW_VERT').TextFrame2.TextRange.Text, $xl.Run('ControlInfracciones')) 'Colisión de buses en 00h: bus INT: En_AX + En_BX. La CPU se detiene. || BUS COLLISION: bus INT: En_AX + En_BX || 1'
    Comprobar 'T15 · la CPU detenida no avanza' ([string]$xl.Run('Test_Correr', 5) -replace ' instr=.*$', '') 'HALT micro=0'
    [void]$xl.Run('Test_Cargar', $cargaT15)
    Comprobar 'T15 · MEM_R + IO_R: colisión de control' ([string]$xl.Run('Test_ControlInyectar', 'MEM_R IO_R Ld_MDR')) 'control: MEM_R + IO_R | HALT'
    [void]$xl.Run('Test_Cargar', $cargaT15)
    Comprobar 'T15 · un Enable y tres Load: válido' ("{0} | {1} | {2}" -f $xl.Run('Test_ControlInyectar', 'En_AX Ld_BX Ld_CX Ld_MDR'), $xl.Run('ControlInfracciones'), ([string]$xl.Run('Test_Correr', 0) -replace ' instr=.*$', '')) 'OK | 0 | CORRIENDO micro=0'
    Comprobar 'T15 · IO_W con En_MDR y Ld_LCD: válido' ([string]$xl.Run('Test_ControlInyectar', 'En_MDR Ld_LCD IO_W')) 'OK'
    # RESET quita la parada y la cuenta
    [void]$xl.Run('Test_ControlInyectar', 'En_AX En_BX')
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T15 · RESET: sin infracciones y en marcha' ("{0} | {1} | {2}" -f $xl.Run('ControlInfracciones'), $ws.Shapes.Item('CW_VERT').TextFrame2.TextRange.Text, ([string]$xl.Run('Test_Correr', 3) -replace ' instr=.*$', '')) '0 | V 0x0000 = EMISOR -, DESTINO -, ALU -, MEM/IO 0000 | CORRIENDO micro=3'
    # ningún programa real incumple las reglas: los ejemplos y uno de E/S con
    # sondeo, IN y OUT, de principio a fin (los programas del catálogo los
    # comprueban las secciones 29, 30 y 41-44). T57: quedan tres ejemplos
    $ejT15 = @('1. Multiplicación por sumas sucesivas', '2. c = a + b (diapositiva C++ y ASM)', '3. Mayor de dos números (CMP + JC)')
    $resT15 = foreach ($e in $ejT15) { [void]$xl.Run('Test_Cargar', $e); '{0}:{1}/{2}' -f $e.Substring(0, 1), ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), $xl.Run('ControlInfracciones') }
    Comprobar 'T15 · tres ejemplos sin infracciones' ($resT15 -join ' ') '1:HALT/0 2:HALT/0 3:HALT/0'
    [void]$xl.Run('Test_Programa', 'espera: IN AX, [KBD]|CMP AX, 0|JZ espera|OUT [LCD], AX|IN BX, [KBD]|OUT [LCD], BX|STORE [90h], BX|HLT', 0)
    [void]$xl.Run('TecladoEscribir', 'OK')
    Comprobar 'T15 · E/S sin infracciones' ("{0} | {1} | «{2}» | colisiones T13 {3}" -f ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), $xl.Run('ControlInfracciones'), $xl.Run('LcdTexto'), $xl.Run('TriColisiones')) 'HALT | 0 | «OK      » | colisiones T13 0'

    Seccion "28. Catálogo de programas (T28)"
    # las rutinas públicas del catálogo (ModCatalogo) y su panel del disco;
    # todas devuelven OK o ERR, sin diálogos. FotoT28 resume la RAM, el swap
    # y el origen de cada byte para ver que Verify no los toca
    $ramT28 = $wb.Worksheets.Item('_RAM'); $swpT28 = $wb.Worksheets.Item('_Swap')
    function FotoT28 { "{0}|{1}|{2}" -f (($ramT28.Range('A1:A256').Value2 | ForEach-Object { [int]$_ }) -join ','), (($swpT28.Range('A1:A512').Value2 | ForEach-Object { [int]$_ }) -join ','), (($swpT28.Range('J1:K512').Value2 | ForEach-Object { [string]$_ }) -join ',') }
    function EditorT28([string[]]$lineas) { $ws.Range('EDITOR_COD').ClearContents(); for ($k = 0; $k -lt $lineas.Count; $k++) { Set-Valor ($ws.Range('EDITOR_COD').Cells($k + 1, 1)) $lineas[$k] } }
    # el número de programas cambia con el catálogo: se comprueba que hay al
    # menos tres, que los ejemplos van primero y que están los tres que
    # pide el enunciado (programas 1-3), sin fijar cuántos hay (T57)
    $listaT28 = [string]$xl.Run('CatalogoListar')
    $nT28 = @($listaT28.Split('|')).Count
    $rubricaT28 = @('Programa 1 · A x B con CX y DX (desborde)', 'Programa 2 · Eco del teclado en el LCD', 'Programa 3 · Fallos de página y caché (FIFO/LRU)') | ForEach-Object { @($listaT28.Split('|')) -contains $_ }
    Comprobar 'T28 · al menos tres programas' ("{0} | {1} | rúbrica {2}" -f ($nT28 -ge 3), (@($listaT28.Split('|'))[0..2] -join '|'), ($rubricaT28 -join ' ')) 'True | 1. Multiplicación por sumas sucesivas|2. c = a + b (diapositiva C++ y ASM)|3. Mayor de dos números (CMP + JC) | rúbrica True True True'
    # con más programas que filas, la última fila del panel dice cuántos
    # quedan en el desplegable (T29)
    Comprobar 'T28 · panel: lista y elegido' ([string]$xl.Run('Test_CatalogoPanel')) '1 1. Multiplicación por sumas sucesivas * example | 2 2. c = a + b (diapositiva C++ y ASM) * example | 3 * example | 4 4. Suma de un arreglo con ?BX? * example | 5 Programa 1 * example | 6 Programa 2 * example | +* más en el desplegable Program || elegida 1'
    Comprobar 'T28 · Open: al editor y elegido' ("{0} | {1} | {2}" -f $xl.Run('CatalogoAbrir', '3. Mayor de dos números (CMP + JC)'), $ws.Range('EJEMPLO_SEL').Text, ([string]$xl.Run('Test_CatalogoPanel') -replace '^.*\|\| ', '')) 'OK 3. Mayor de dos números (CMP + JC) abierto en el editor: * líneas* | 3. Mayor de dos números (CMP + JC) | elegida 3'
    Comprobar 'T28 · Open de un programa que no existe' ([string]$xl.Run('CatalogoAbrir', 'no existe')) 'ERR no existe el programa no existe'
    # Verify con un error en la línea 5, con el ejemplo 1 cargado y a medias:
    # ni la RAM, ni el swap, ni el programa cargado cambian
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Test_Correr', 40)
    EditorT28 @('MOV AX, 1', 'MOV BX, 2', 'ADD AX, BX', 'STORE [90h], AX', 'MULT AX, BX', 'HLT')
    $antesT28 = FotoT28
    Comprobar 'T28 · Verify: error en la línea 5' ([string]$xl.Run('CatalogoVerificar')) 'ERR linea 5: *'
    Comprobar 'T28 · Verify no toca RAM ni swap' ("{0} | línea 5 marcada: {1} | aviso en rojo: {2}" -f ((FotoT28) -eq $antesT28), ($ws.Range('EDITOR_COD').Cells(5, 1).Interior.Color -eq 13551615), ($ws.Range('CATALOGO_AVISO').Font.Color -eq 192)) 'True | línea 5 marcada: True | aviso en rojo: True'
    $ws.Range('EDITOR_COD').Cells(5, 1).Value2 = 'SUB AX, BX'
    Comprobar 'T28 · Verify correcto, sin cargar' ("{0} | {1}" -f $xl.Run('CatalogoVerificar'), ((FotoT28) -eq $antesT28)) 'OK verificación correcta: * bytes, sin errores (no se ha cargado nada) | True'
    Comprobar 'T28 · el programa cargado sigue' ("{0} | M[82h] = {1}" -f ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), $xl.Run('Test_MemV', 0x82)) 'HALT | M?82h? = 15'
    # Load: abre el programa y lo carga en las páginas virtuales (T21)
    Comprobar 'T28 · Load: a las páginas virtuales' ("{0} | RAM {1} | residentes {2}" -f $xl.Run('CatalogoCargar', '2. c = a + b (diapositiva C++ y ASM)'), ($ramT28.Range('A1:A224').Value2 | Measure-Object -Sum).Sum, @(0..15 | Where-Object { [int]$xl.Run('SwapResidente', $_) -ge 0 }).Count) 'OK 11 bytes cargados en las páginas virtuales: STEP o RUN | RAM 0 | residentes 0'
    Comprobar 'T28 · y se ejecuta' ("{0} | M[82h] = {1}" -f ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), $xl.Run('Test_MemV', 0x82)) 'HALT | M?82h? = 8'
    # Save as: un programa editado, con nombre nuevo; un nombre que ya existe
    # pregunta antes y Cancel deja el ejemplo como estaba (EF-19)
    $nomT28 = 'Prueba T28'
    EditorT28 @('LOAD AX, [80h]', 'LOAD BX, [80h]', 'ADD AX, BX', 'STORE [81h], AX', 'HLT', 'ORG 80h', 'DB 21')
    Comprobar 'T28 · Save as: nombre nuevo' ([string]$xl.Run('CatalogoGuardar', $nomT28)) 'OK Prueba T28 guardado en el catálogo: 7 líneas'
    $fuenteT28 = [string]$xl.Run('CatalogoFuente', '1. Multiplicación por sumas sucesivas')
    Comprobar 'T28 · Save as sobre un ejemplo pregunta' ("{0} || {1} | sin cambios {2}" -f $xl.Run('CatalogoGuardar', '1. Multiplicación por sumas sucesivas'), $xl.Run('CatalogoCancelar'), ([string]$xl.Run('CatalogoFuente', '1. Multiplicación por sumas sucesivas') -ceq $fuenteT28)) 'ASK 1. Multiplicación por sumas sucesivas ya existe: Confirm lo reemplaza*|| OK cancelado: 1. Multiplicación por sumas sucesivas no ha cambiado | sin cambios True'
    Comprobar 'T28 · Save as sin nombre' ([string]$xl.Run('CatalogoGuardar', '  ')) 'ERR escribe un nombre*'
    $panelT28 = [string]$xl.Run('Test_CatalogoPanel')
    Comprobar 'T28 · el panel lo lista' ("{0} | {1}" -f ($panelT28 -match '\d+ Prueba T28 7 user'), ($panelT28 -notmatch 'elegida 0$')) 'True | True'
    # cerrar sin guardar y reabrir: el programa guardado sigue en el catálogo
    $wb.Close($false)
    $wb = $xl.Workbooks.Open($Libro)
    $ws = $wb.Worksheets.Item('Simulador')
    $ramT28 = $wb.Worksheets.Item('_RAM'); $swpT28 = $wb.Worksheets.Item('_Swap')
    Comprobar 'T28 · tras cerrar y reabrir sigue' ("{0} | {1}" -f ([string]$xl.Run('CatalogoListar') -replace '^.*\|', ''), $xl.Run('CatalogoCargar', $nomT28)) 'Prueba T28 | OK * bytes cargados en las páginas virtuales: STEP o RUN'
    Comprobar 'T28 · el programa guardado se ejecuta' ("{0} | M[81h] = {1}" -f ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), $xl.Run('Test_MemV', 0x81)) 'HALT | M?81h? = 42'
    # limpieza: el libro vuelve a su catálogo de ejemplos (Delete pregunta
    # y Confirm borra, EF-19)
    Comprobar 'T28 · Delete (limpieza)' ("{0} || {1} | {2}" -f $xl.Run('CatalogoBorrar', $nomT28), $xl.Run('CatalogoConfirmar'), @(([string]$xl.Run('CatalogoListar')).Split('|')).Count) ("ASK ¿borrar Prueba T28? Confirm lo quita del catálogo; Cancel lo deja || OK Prueba T28 borrado del catálogo | {0}" -f $nT28)
    Comprobar 'T28 · botones del panel' ((@('BTN_CAT_ABRIR', 'BTN_CAT_VERIFICAR', 'BTN_CAT_CARGAR', 'BTN_CAT_GUARDAR') | ForEach-Object { $ws.Shapes.Item($_).OnAction -replace '^.*!', '' }) -join ' ') 'Btn_CatAbrir Btn_CatVerificar Btn_CatCargar Btn_CatGuardar'
    # una marca de RUN huérfana (VBA detenido a mitad del bucle, p. ej. con
    # Esc) no bloquea los botones: el siguiente la limpia y hace su trabajo
    $cpuT28 = $wb.Worksheets.Item('_CPU')
    $progsT28 = @($listaT28.Split('|'))
    Set-Valor $ws.Range('EJEMPLO_SEL') $progsT28[3]
    Set-Valor $cpuT28.Range('B21') ([double]1)
    [void]$xl.Run('Btn_CatCargar')
    Comprobar 'T28 · marca de RUN huérfana' ("{0} | corriendo {1}" -f $ws.Range('CATALOGO_AVISO').Text, $cpuT28.Range('B21').Value2) 'OK * bytes cargados en las páginas virtuales: STEP o RUN | corriendo 0'
    # LOAD carga el programa recién elegido en el catálogo; si después se
    # edita el editor, ensambla lo escrito
    Set-Valor $ws.Range('EJEMPLO_SEL') $progsT28[1]
    [void]$xl.Run('Btn_Load')
    $elegidoT28 = "{0} | {1}" -f $ws.Range('CATALOGO_AVISO').Text, $ws.Range('EDITOR_COD').Cells(1, 1).Text
    Set-Valor $ws.Range('EJEMPLO_SEL') $progsT28[2]
    EditorT28 @('MOV AX, 7', 'HLT')
    [void]$xl.Run('Btn_Load')
    Comprobar 'T28 · LOAD: el elegido o lo editado' ("{0} || {1} | {2}" -f $elegidoT28, $ws.Range('ESTADO').Text, $ws.Range('EDITOR_COD').Cells(1, 1).Text) 'OK * bytes cargados en las páginas virtuales: STEP o RUN | ; int a=5; int b=3; int c=a+b; || Programa cargado: 3 bytes* | MOV AX, 7'
    # con un RUN vivo, un botón pide la pausa y queda pendiente: se ejecuta
    # en cuanto el bucle se detiene, sin segundo clic (Test_RunVivo hace de
    # bucle); la consola espera igual
    Set-Valor $ws.Range('EJEMPLO_SEL') $progsT28[0]
    [void]$xl.Run('Test_RunVivo', $true)
    [void]$xl.Run('Btn_CatCargar')
    $pendT28 = "{0} | corriendo/pausa {1}/{2} | {3}" -f $ws.Range('ESTADO').Text, $cpuT28.Range('B21').Value2, $cpuT28.Range('B22').Value2, $ws.Range('EDITOR_COD').Cells(1, 1).Text
    [void]$xl.Run('Test_RunVivo', $false)
    Comprobar 'T28 · botón durante un RUN' ("{0} || {1} | corriendo {2} | {3}" -f $pendT28, $ws.Range('CATALOGO_AVISO').Text, $cpuT28.Range('B21').Value2, $ws.Range('EDITOR_COD').Cells(1, 1).Text) 'Deteniendo la CPU al acabar la micro-operación en curso... | corriendo/pausa 1/1 | MOV AX, 7 || OK * bytes cargados en las páginas virtuales: STEP o RUN | corriendo 0 | ; PROD = NUM1 x NUM2 (sumas sucesivas)'
    [void]$xl.Run('Test_RunVivo', $true)
    $conT28 = [string]$xl.Run('Test_Consola', 'RESET')
    $cicloT28 = "{0}" -f $cpuT28.Range('B21').Value2
    [void]$xl.Run('Test_RunVivo', $false)
    Comprobar 'T28 · consola durante un RUN' ("{0} | corriendo {1} || después: {2}" -f $conT28, $cicloT28, ([string]$xl.Run('Test_ConsolaPantalla', 0) -match 'RESET: registros y PC a cero')) 'INFO: CPU en marcha: se detiene al acabar la micro-operación y después se ejecuta esta orden. | corriendo 1 || después: True'

    Seccion "29. Programas 1 y 2 del catálogo (T29)"
    # se cargan por su nombre (el número de catálogo cambia al integrar) con
    # LOAD del catálogo; los datos van en 080h-083h. En cada ejecución, las
    # reglas de los buses de #15: 0 infracciones y 0 colisiones tri-estado
    $p1T29 = 'Programa 1 · A x B con CX y DX (desborde)'
    $p2T29 = 'Programa 2 · Eco del teclado en el LCD'
    function FinT29 { "{0} | {1} | infracciones {2} | colisiones {3}" -f ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), ([string]$xl.Run('Test_Regs') -replace ' ZF=.*$', ''), $xl.Run('ControlInfracciones'), $xl.Run('TriColisiones') }
    $catT29 = @(([string]$xl.Run('CatalogoListar')).Split('|'))
    Comprobar 'T29 · los dos en el catálogo' ("{0} {1}" -f ($catT29 -contains $p1T29), ($catT29 -contains $p2T29)) 'True True'
    # EF-21: el programa 1 es el «aritmético con bucles decrecientes usando
    # CX y saltos JNZ» del Final (§2.6). Usa los cuatro registros (AX = A,
    # BX = B, CX cuenta hacia atrás, DX = producto). En su código, sin
    # comentarios, CX baja con DEC CX y el bucle cierra con JNZ; ya no hay
    # INC CX, CMP CX, BX ni un JMP hacia atrás
    [void]$xl.Run('CatalogoAbrir', $p1T29)
    $codT29 = (@($ws.Range('EDITOR_COD').Value2) | ForEach-Object { ([string]$_ -replace ';.*$', '').Trim() } | Where-Object { $_ }) -join "`n"
    Comprobar 'T29 · P1: bucle decreciente con CX' ("DEC CX {0} | JNZ bucle {1} | INC CX {2} | CMP CX, BX {3} | JMP bucle {4}" -f ($codT29 -match '(?m)\bDEC CX$'), ($codT29 -match '(?m)\bJNZ bucle$'), ($codT29 -match '\bINC CX\b'), ($codT29 -match 'CMP CX, BX'), ($codT29 -match '\bJMP bucle\b')) 'DEC CX True | JNZ bucle True | INC CX False | CMP CX, BX False | JMP bucle False'
    # programa 1, entrada 1: A = 12, B = 10 -> 120 sin desborde; CX termina en 0
    Comprobar 'T29 · P1: carga' ([string]$xl.Run('CatalogoCargar', $p1T29)) 'OK * bytes cargados en las páginas virtuales*'
    $finT29 = FinT29
    Comprobar 'T29 · P1 entrada 1 (12 x 10)' ("{0} | PROD {1} DESB {2} | CF {3}" -f $finT29, $xl.Run('Test_MemV', 0x82), $xl.Run('Test_MemV', 0x83), [int][bool]$xl.Run('FlagLeer', 'CF')) 'HALT | AX=12 BX=10 CX=0 DX=120 | infracciones 0 | colisiones 0 | PROD 120 DESB 0 | CF 0'
    # entrada 2 (documentada en el programa): A = 30 en el swap tras LOAD; la
    # novena suma da 270 -> PROD = 14, DESB = 1 y CF = 1 al terminar. Tras 8
    # sumas CX bajó de 10 a 2: quedaban 2 vueltas cuando saltó a desborde
    [void]$xl.Run('CatalogoCargar', $p1T29)
    [void]$xl.Run('SwapEscribir', 0x80, 30)
    $finT29 = FinT29
    Comprobar 'T29 · P1 entrada 2 (30 x 10, desborde)' ("{0} | PROD {1} DESB {2} | CF {3}" -f $finT29, $xl.Run('Test_MemV', 0x82), $xl.Run('Test_MemV', 0x83), [int][bool]$xl.Run('FlagLeer', 'CF')) 'HALT | AX=1 BX=10 CX=2 DX=14 | infracciones 0 | colisiones 0 | PROD 14 DESB 1 | CF 1'
    # entrada 3: B = 0. CMP CX, 0 salta a fin antes del bucle; sin la guarda,
    # DEC CX pasaría de 00h a FFh y daría 256 vueltas
    [void]$xl.Run('CatalogoCargar', $p1T29)
    [void]$xl.Run('SwapEscribir', 0x81, 0)
    $finT29 = FinT29
    Comprobar 'T29 · P1 entrada 3 (12 x 0, sin bucle)' ("{0} | PROD {1} DESB {2} | CF {3}" -f $finT29, $xl.Run('Test_MemV', 0x82), $xl.Run('Test_MemV', 0x83), [int][bool]$xl.Run('FlagLeer', 'CF')) 'HALT | AX=12 BX=0 CX=0 DX=0 | infracciones 0 | colisiones 0 | PROD 0 DESB 0 | CF 0'
    # programa 2 con 8 teclas: caben en la cola de 8 B y el LCD las repite
    Comprobar 'T29 · P2: carga' ([string]$xl.Run('CatalogoCargar', $p2T29)) 'OK * bytes cargados en las páginas virtuales*'
    [void]$xl.Run('TecladoEscribir', 'ABCDEFGH')
    $colaT29 = [string]$xl.Run('TecladoEstado')
    $finT29 = FinT29
    Comprobar 'T29 · P2 con 8 teclas' ("{0} || {1} | «{2}» cursor {3} | {4}" -f ($colaT29 -replace ' \|.*$', ''), $finT29, $xl.Run('LcdTexto'), $xl.Run('LcdCursor'), ([string]$xl.Run('TecladoEstado') -replace ' \|.*$', '')) 'H=0 T=0 N=8 || HALT | AX=72 BX=0 CX=0 DX=0 | infracciones 0 | colisiones 0 | «ABCDEFGH» cursor 0 | H=0 T=0 N=0'
    # con 9 (CANT = 9 en el swap): la cola solo admite 8 y rechaza la novena
    # a la vista; el programa consume las 8 y espera; la novena se teclea
    # entonces (segunda tanda) y va a la posición 0 del LCD
    [void]$xl.Run('CatalogoCargar', $p2T29)
    [void]$xl.Run('SwapEscribir', 0x80, 9)
    [void]$xl.Run('TecladoEscribir', 'ABCDEFGHI')
    Comprobar 'T29 · P2: la novena se rechaza a la vista' ("{0} | {1}" -f ([string]$xl.Run('TecladoEstado') -replace ' \|.*$', ''), $ws.Range('KBD_AVISO').Text) "H=0 T=0 N=8 | Queue full (8 of 8): key 'I' rejected"
    Comprobar 'T29 · P2: 8 eco y espera la novena' ("{0} | «{1}» | {2}" -f ([string]$xl.Run('Test_Correr', 2000) -replace ' micro=.*$', ''), $xl.Run('LcdTexto'), ([string]$xl.Run('TecladoEstado') -replace ' \|.*$', '')) 'CORRIENDO | «ABCDEFGH» | H=0 T=0 N=0'
    [void]$xl.Run('TecladoEscribir', 'I')
    $finT29 = FinT29
    Comprobar 'T29 · P2 con 9 teclas (dos tandas)' ("{0} | «{1}» cursor {2}" -f $finT29, $xl.Run('LcdTexto'), $xl.Run('LcdCursor')) 'HALT | AX=73 BX=0 CX=0 DX=0 | infracciones 0 | colisiones 0 | «IBCDEFGH» cursor 1'

    Seccion "30. Programa 3: fallos de página y caché con FIFO y LRU (T30)"
    # cada medida empieza con LOAD (CatalogoCargar), elige la política y
    # ejecuta hasta HLT; los contadores se comparan con la traza calculada en
    # el README (sección 7, programa 3). Se busca el programa por su nombre
    $p3T30 = 'Programa 3 · Fallos de página y caché (FIFO/LRU)'
    $esperadoT30 = @{
        FIFO = 'HALT | F=17 E=10 W=1 | T=57 F=17 | L1I 33/8 L1D 2/14 L2 0/22 RAM 20/2 E/S 0 | AX=119 BX=34 CX=0 | M[080h] = 34 | infracciones 0 | colisiones 0'
        LRU  = 'HALT | F=15 E=8 W=1 | T=57 F=15 | L1I 35/6 L1D 2/14 L2 0/20 RAM 18/2 E/S 0 | AX=119 BX=34 CX=0 | M[080h] = 34 | infracciones 0 | colisiones 0'
    }
    Comprobar 'T30 · en el catálogo' (@(([string]$xl.Run('CatalogoListar')).Split('|')) -contains $p3T30) 'True'
    foreach ($polT30 in 'FIFO', 'LRU') {
        $cargaT30 = [string]$xl.Run('CatalogoCargar', $p3T30)
        [void]$xl.Run('MmuFijarPolitica', $polT30)
        $finT30 = [string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''
        $obtT30 = "{0} | {1} | {2} | {3} | {4} | M[080h] = {5} | infracciones {6} | colisiones {7}" -f $finT30, $xl.Run('MmuPaginacion'), $xl.Run('MmuContadores'), ([string]$xl.Run('CacheContadores')).Trim(), ([string]$xl.Run('Test_Regs') -replace ' DX=.*$', ''), $xl.Run('Test_MemV', 0x80), $xl.Run('ControlInfracciones'), $xl.Run('TriColisiones')
        # Escape: los corchetes de M[080h] son comodines para -like
        Comprobar ("T30 · {0} tras LOAD ({1})" -f $polT30, ($cargaT30 -replace ' cargados.*$', '')) $obtT30 ([WildcardPattern]::Escape($esperadoT30[$polT30]))
    }
    # FIFO saca la página del código y la vuelve a traer: la búsqueda de
    # 012h (DEC CX) falla con FIFO y no con LRU
    [void]$xl.Run('CatalogoCargar', $p3T30)
    [void]$xl.Run('MmuFijarPolitica', 'FIFO')
    # MOV CX = 13 micro-operaciones y cada LOAD o STORE 14 (E2 es la 13.ª):
    # el E2 de LOAD [100h] es la 124 y la F2 de DEC CX, la 127
    [void]$xl.Run('Test_Correr', 124)
    Comprobar 'T30 · FIFO: la página 8 echa el código' ([string]$ws.Range('MMU_AVISO').Text) 'Page fault: page 8 -> frame 0, evicts page 0 (FIFO)'
    [void]$xl.Run('Test_Correr', 3)
    Comprobar 'T30 · FIFO: y la búsqueda de 012h falla' ("{0} | {1}" -f $ws.Range('MMU_AVISO').Text, $xl.Run('MmuEstado')) 'Page fault: page 0 -> frame 1, evicts page 1 (FIFO) | VA 012h VPN 0 off 18 PFN 1 PA 32h'

    Seccion "31. Consola del sistema (T44)"
    # Test_Consola ejecuta una orden y devuelve sus líneas («OK: …»,
    # «INFO: …», «AVISO: …» o «ERR: …», sin la de la orden); cada orden llama
    # a la rutina de su botón o panel. Test_ConsolaPantalla(0) da «líneas
    # del historial | filas | texto | color» de la última fila de la pantalla
    $cpuT44 = $wb.Worksheets.Item('_CPU')
    $animabaT44 = $cpuT44.Range('B24').Value2
    Set-Valor $cpuT44.Range('B24') $false
    function UltimaT44 { [string]$xl.Run('Test_ConsolaPantalla', 0) }
    # swap (A: bytes, K: origen I/O/D) y tabla de marcos (C:G)
    function FotoT44 { $sw = $wb.Worksheets.Item('_Swap'); "{0}|{1}|{2}" -f (($sw.Range('A1:A512').Value2 | ForEach-Object { [int]$_ }) -join ','), (($sw.Range('K1:K512').Value2 | ForEach-Object { [string]$_ }) -join ','), (($sw.Range('C1:G16').Value2 | ForEach-Object { [string]$_ }) -join ',') }
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    $ayudaT44 = [string]$xl.Run('Test_Consola', 'AYUDA')
    $faltanT44 = @('AYUDA / HELP', 'LIMPIAR / CLEAR', 'ESTADO / STATUS', 'CATALOGO / CATALOG', 'ABRIR / OPEN n', 'VERIFICAR / VERIFY', 'CARGAR / LOAD', 'PASO / STEP [n]', 'INSTR ', 'EJECUTAR / RUN', 'PAUSA / PAUSE', 'RESET ', 'REG / REGS', 'MEM dir [n]', 'PAGINAS / PAGES', 'CACHE ', 'TECLA / KEY texto') | Where-Object { -not $ayudaT44.Contains($_) }
    Comprobar 'T44 · AYUDA lista las 17 órdenes' ("{0} líneas | faltan «{1}»" -f @($ayudaT44.Split('|')).Count, ($faltanT44 -join ', ')) '18 líneas | faltan «»'
    Comprobar 'T44 · orden desconocida: rojo con AYUDA' ("{0} | color {1}" -f $xl.Run('Test_Consola', 'FOO 1'), ((UltimaT44) -replace '^.* \| ', '')) 'ERR: Orden desconocida: FOO. Escribe AYUDA para ver las órdenes. | color 5592575'
    [void]$xl.Run('Test_Consola', 'LIMPIAR')
    Comprobar 'T44 · LIMPIAR' (UltimaT44) '0 | 19 | *'
    Comprobar 'T44 · CATALOGO' ([string]$xl.Run('Test_Consola', 'CATALOGO')) 'INFO: ? ?1? 1. Multiplicación por sumas sucesivas | INFO: ? ?2? 2. c = a + b (diapositiva C++ y ASM) | *| INFO: ABRIR n lo abre en el editor; ver el panel del catálogo en el disco.'
    Comprobar 'T44 · ABRIR 2 (Open del catálogo)' ("{0} | {1}" -f $xl.Run('Test_Consola', 'ABRIR 2'), $ws.Range('EJEMPLO_SEL').Text) 'OK: 2. c = a + b (diapositiva C++ y ASM) abierto en el editor: 11 líneas. Verify lo comprueba y Load lo carga. | ver el editor y el catálogo | 2. c = a + b (diapositiva C++ y ASM)'
    Comprobar 'T44 · OPEN fuera de rango' ([string]$xl.Run('Test_Consola', 'OPEN 99')) 'ERR: No hay programa 99: CATALOGO lista *.'
    Comprobar 'T44 · VERIFY' ([string]$xl.Run('Test_Consola', 'VERIFY')) 'OK: verificación correcta: 11 bytes, sin errores (no se ha cargado nada) | ver el editor (línea marcada si hay error)'
    # CARGAR deja el mismo swap y la misma tabla de marcos que el botón Load
    [void]$xl.Run('Btn_CatCargar')
    $botonT44 = FotoT44
    $cargarT44 = [string]$xl.Run('Test_Consola', 'CARGAR')
    Comprobar 'T44 · CARGAR = Load del catálogo' ("{0} | {1}" -f ((FotoT44) -eq $botonT44), $cargarT44) 'True | OK: CARGAR → 11 bytes cargados en las páginas virtuales: STEP o RUN | páginas del swap: 0, 4 (P = 0); ver la tabla de marcos y el swap.'
    Comprobar 'T44 · PASO 3 (STEP ×3)' ([string]$xl.Run('Test_Consola', 'PASO 3')) 'OK: PASO → 3 micro-operación(es); la última: FETCH F3 IR ← MDR | PC=00h | ver el Log y el diagrama'
    Comprobar 'T44 · STEP 2 (alias)' ([string]$xl.Run('Test_Consola', 'STEP 2')) 'OK: PASO → 2 micro-operación(es); la última: FETCH F5 PC ← ALU | PC=01h | ver el Log y el diagrama'
    Comprobar 'T44 · INSTR (STEP INSTR)' ([string]$xl.Run('Test_Consola', 'INSTR')) 'OK: INSTR → 9 micro-operación(es); la última: STORE S1 AX ← MDR | PC=02h | ver el Log y el diagrama'
    Comprobar 'T44 · RUN hasta HLT' ("{0} | M[82h] = {1}" -f $xl.Run('Test_Consola', 'RUN'), $xl.Run('Test_MemV', 0x82)) 'OK: EJECUTAR → * micro-operación(es); la última: * | PC=* | ver el Log y el diagrama | INFO: CPU detenida: * | M?82h? = 8'
    Comprobar 'T44 · PAUSA sin RUN en marcha' ([string]$xl.Run('Test_Consola', 'PAUSE')) 'AVISO: PAUSA → no hay un RUN en marcha; solo detiene un RUN (como el botón PAUSE).'
    Comprobar 'T44 · RESET (botón RESET), en verde' ("{0} | color {1}" -f $xl.Run('Test_Consola', 'RESET'), ((UltimaT44) -replace '^.* \| ', '')) 'OK: RESET: registros y PC a cero; las páginas modificadas vuelven al swap y los marcos 0-6 a 00h. Ver la CPU y la tabla de marcos. | color 5163342'
    Comprobar 'T44 · REG' ([string]$xl.Run('Test_Consola', 'REGS')) 'INFO: AX=00h BX=00h CX=00h DX=00h | PC=00h IR=00 -- MAR=000h MDR=00h | INFO: ZF=0 CF=0 SF=0 OF=0 | ver los registros y los flags de la CPU'
    Comprobar 'T44 · ESTADO' ([string]$xl.Run('Test_Consola', 'STATUS')) 'INFO: PC=00h IR=00 -- MAR=000h | fase READY | instr 0 | ciclos 0 | INFO: Programa elegido: 2. c = a + b (diapositiva C++ y ASM) | hay un programa cargado | ver la CPU y la barra de estado'
    Comprobar 'T44 · MEM (el write-back de RESET)' ([string]$xl.Run('Test_Consola', 'MEM 80h 3')) 'INFO: MEM 080h: 05 03 08 | INFO: página 4 solo en el swap (ver el panel del swap)'
    Comprobar 'T44 · MEM con error' ([string]$xl.Run('Test_Consola', 'MEM 2FFh')) "ERR: MEM: dirección inválida '2FFh' (000h-1FFh)."
    Comprobar 'T44 · PAGINAS' ([string]$xl.Run('Test_Consola', 'PAGES')) 'INFO: ninguna página en RAM | INFO: F=0 E=0 W=0 T=0 F=0 | política * | ver la tabla de marcos'
    Comprobar 'T44 · CACHE' ([string]$xl.Run('Test_Consola', 'CACHE')) 'INFO: L1I * | L1D * | L2 * | INFO: L1I 0/0 L1D 0/0 L2 0/0 RAM 0/0 E/S 0 (aciertos/fallos) | ver los paneles de caché'
    # TECLA pasa por la cola de 8 B del teclado (T25): «abc» son 61 62 63 y
    # la cola avanza 3; con 9 en la cola vacía entran 8 y la novena se
    # rechaza en rojo
    Comprobar 'T44 · TECLA abc' ("{0} | E0h-E2h {1:X2} {2:X2} {3:X2}" -f $xl.Run('Test_Consola', 'TECLA abc'), [int]$xl.Run('Test_Mem', 0xE0), [int]$xl.Run('Test_Mem', 0xE1), [int]$xl.Run('Test_Mem', 0xE2)) 'OK: TECLA → 3 de 3 en la cola (E0h-E7h): H=0 T=3 N=3 | 61 62 63 | ver el teclado | E0h-E2h 61 62 63'
    [void]$xl.Run('Test_Consola', 'RESET')
    Comprobar 'T44 · KEY con 9 en la cola vacía' ("{0} | color {1}" -f $xl.Run('Test_Consola', 'KEY ABCDEFGHI'), ((UltimaT44) -replace '^.* \| ', '')) "OK: TECLA → 8 de 9 en la cola (E0h-E7h): H=0 T=0 N=8 | 41 42 43 44 45 46 47 48 | ver el teclado | ERR: TECLA → 1 rechazada(s): Queue full (8 of 8): key 'I' rejected | color 5592575"
    # Enter (evento de la hoja) y Send ejecutan lo escrito y vacían la entrada
    $ws.Range('CONSOLA_ENTRADA').Value2 = 'CACHE'
    Comprobar 'T44 · Enter ejecuta y vacía la entrada' ("«{0}» | {1}" -f $ws.Range('CONSOLA_ENTRADA').Text, ((UltimaT44) -replace ' \| \d+$', '')) '«» | * | 19 | L1I * (aciertos/fallos) | ver los paneles de caché'
    $xl.EnableEvents = $false
    $ws.Range('CONSOLA_ENTRADA').Value2 = 'REG'
    $xl.EnableEvents = $true
    [void]$xl.Run('Btn_ConsolaEnviar')
    Comprobar 'T44 · Send' ("«{0}» | {1}" -f $ws.Range('CONSOLA_ENTRADA').Text, ((UltimaT44) -replace ' \| \d+$', '')) '«» | * | 19 | ZF=0 CF=0 SF=0 OF=0 | ver los registros y los flags de la CPU'
    Comprobar 'T44 · 19 líneas a la vista y más en el historial' ([bool]([int](((UltimaT44) -split ' \| ')[0]) -gt 19)) 'True'
    # los eventos del editor, la matriz y el catálogo siguen funcionando
    $ws.Range('EDITOR_COD').Cells(1, 1).Value2 = '; editado'
    $editorT44 = [string]$ws.Range('ESTADO').Text
    $ws.Range('MEM_GRID').Cells(1, 2).Value2 = 'A5'
    $ws.Range('EJEMPLO_SEL').Value2 = '3. Mayor de dos números (CMP + JC)'
    Comprobar 'T44 · eventos de editor, matriz y catálogo' ("{0} | M[01h] {1:X2} | {2}" -f $editorT44, [int]$xl.Run('Test_Mem', 1), ([string]$xl.Run('Test_CatalogoPanel') -replace '^.*\|\| ', '')) 'Programa modificado*| M?01h? A5 | elegida 3'
    $docT44 = [string]$xl.Run('Doc_ConsolaMarkdown')
    Comprobar 'T44 · referencia para el manual (T38)' ("{0} filas | {1}" -f (@($docT44.Split("`n") | Where-Object { $_.StartsWith('| `') }).Count), ($docT44.Split("`n")[0])) '17 filas | | Orden | Alias | Argumentos | Qué hace |'
    $cpuT44.Range('B24').Value2 = [bool]$animabaT44

    Seccion "32. Formatos de la matriz (T32)"
    # los botones del inspector pasan toda la matriz a hexadecimal, binario,
    # decimal o mnemónico. Ejemplo 1 tras MOV AX, 0 y STORE [PROD], AX
    # (13 + 14 micro-operaciones): la página 0 en el marco 0 (00h-03h =
    # 10 00 28 82), la 4 en el marco 1 (20h = NUM1 = 5) y el PC en 04h.
    # Test_MatrizFormato pulsa el botón y da «formato | 00h-03h | 20h |
    # líneas y letra | botón oscuro»; Test_MatrizFoto, lo que no depende del
    # formato (tinte, bordes y letra de las 256 celdas y la columna de marcos)
    Comprobar 'T32 · botones del inspector' ((@('BTN_FMT_HEX', 'BTN_FMT_BIN', 'BTN_FMT_DEC', 'BTN_FMT_MNEM') | ForEach-Object { "{0}={1}" -f ($ws.Shapes.Item($_).OnAction -replace '^.*!', ''), $ws.Shapes.Item($_).TextFrame2.TextRange.Text }) -join ' ') 'Btn_FormatoHex=Hexadecimal Btn_FormatoBin=Binario Btn_FormatoDec=Decimal Btn_FormatoMnem=Mnemónico'
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    $corridaT32 = [string]$xl.Run('Test_Correr', 27)
    Comprobar 'T32 · hexadecimal por defecto' ("{0} | {1}" -f ($corridaT32 -replace '^.*(instr=\d+ PC=\w+).*$', '$1'), $xl.Run('Test_MatrizFormato', '')) 'instr=2 PC=04h | HEX | 10 00 28 82 | 05 | 1 línea letra 9.5 | boton HEX'
    # la foto de referencia, tras repintar en hexadecimal (sin los resaltes
    # pasajeros de la MMU y la caché, que cualquier repintado quita)
    [void]$xl.Run('Test_MatrizFormato', 'Hex')
    $fotoT32 = [string]$xl.Run('Test_MatrizFoto')
    Comprobar 'T32 · binario (8 cifras en 2 líneas)' ([string]$xl.Run('Test_MatrizFormato', 'Bin')) 'BIN | 0001/0000 0000/0000 0010/1000 1000/0010 | 0000/0101 | 2 líneas letra 4.5 | boton BIN'
    $fotosT32 = @([string]$xl.Run('Test_MatrizFoto'))
    Comprobar 'T32 · decimal' ([string]$xl.Run('Test_MatrizFormato', 'Dec')) 'DEC | 16 0 40 130 | 5 | 1 línea letra 9.5 | boton DEC'
    $fotosT32 += [string]$xl.Run('Test_MatrizFoto')
    Comprobar 'T32 · mnemónico' ([string]$xl.Run('Test_MatrizFormato', 'Mnem')) 'MNEM | MOV/AX 00h STORE/AX ?82h? | DB/05h | 2 líneas letra 4.5 | boton MNEM'
    $fotosT32 += [string]$xl.Run('Test_MatrizFoto')
    Comprobar 'T32 · marcos, E/S, páginas y PC iguales' ("{0} | PC 04h borde {1} | {2} / {3} / {4}" -f (@($fotosT32 | Where-Object { $_ -ne $fotoT32 }).Count), $ws.Range('MEM_GRID').Cells(1, 5).Borders.Item(8).Weight, ($ws.Range('MEM_MARCOS').Cells(1, 1).Text -replace "`n", ' '), ($ws.Range('MEM_MARCOS').Cells(3, 1).Text -replace "`n", ' '), ($ws.Range('MEM_MARCOS').Cells(15, 1).Text -replace "`n", ' ')) '0 | PC 04h borde 4 | M0 P0 / M1 P4 / M7 E/S'
    # cabe sin ###: lo que Excel necesita (AutoFit en una celda libre de
    # _RAM, con la letra que tiene ahora la matriz y su ancho) para
    # «0010↵1010» y para las celdas más anchas del mnemónico, «[182h]» y
    # «STORE». AutoFit mide en pasos (el alto de 0,75 pt en 0,75 pt y el
    # ancho en caracteres de la letra normal): es una cota por arriba
    $mgT32 = $ws.Range('MEM_GRID').Cells(1, 1)
    $pruebaT32 = $wb.Worksheets.Item('_RAM').Range('Z1')
    $pruebaT32.Font.Name = 'Consolas'; $pruebaT32.Font.Size = [double]$mgT32.Font.Size; $pruebaT32.WrapText = $true
    $pruebaT32.ColumnWidth = [double]$mgT32.ColumnWidth
    $pruebaT32.Value2 = "0010`n1010"; [void]$pruebaT32.EntireRow.AutoFit()
    $altoT32 = [double]$pruebaT32.RowHeight
    $pruebaT32.WrapText = $false
    $anchoT32 = 0
    foreach ($txtT32 in "'[182h]", "'STORE") { Set-Valor $pruebaT32 $txtT32; [void]$pruebaT32.EntireColumn.AutoFit(); $anchoT32 = [Math]::Max([double]$anchoT32, [double]$pruebaT32.Width) }
    $pruebaT32.Clear(); $pruebaT32.EntireRow.RowHeight = [double]$wb.Worksheets.Item('_RAM').StandardHeight; $pruebaT32.EntireColumn.ColumnWidth = [double]$wb.Worksheets.Item('_RAM').StandardWidth
    Comprobar 'T32 · binario y mnemónico caben' ("{0} {1} | letra {2} | alto {3} de {4} pt, ancho {5} de {6} pt | sin # {7}" -f ($altoT32 -le [double]$mgT32.Height), ($anchoT32 -le [double]$mgT32.Width), $mgT32.Font.Size, $altoT32, $mgT32.Height, $anchoT32, $mgT32.Width, (-not ($ws.Range('MEM_GRID').Cells(1, 1).Text).Contains('#'))) 'True True | letra 4.5 | * | sin # True'
    # editar sigue pasando por el analizador y la invalidación (EDIT en el
    # Log): 00101010b en binario es 2Ah; sin sufijo manda el formato
    [void]$xl.Run('Test_MatrizFormato', 'Bin')
    $celdaT32 = $ws.Range('MEM_GRID').Cells(9, 1)
    $celdaT32.Value2 = '00101010b'
    $nLogT32 = [int]$wb.Worksheets.Item('_CPU').Range('B27').Value2
    Comprobar 'T32 · 00101010b en binario = 2Ah' ("M[80h] = {0:X2}h | «{1}» | {2} {3}" -f [int]$xl.Run('Test_Mem', 0x80), ($celdaT32.Text -replace "`n", '/'), $wb.Worksheets.Item('Log').Cells($nLogT32 + 1, 3).Text, $wb.Worksheets.Item('Log').Cells($nLogT32 + 1, 6).Text) 'M?80h? = 2Ah | «0010/1010» | EDIT RAM?0x80? <- 0x2A'
    # sin b: Excel guarda 01010101 como el número 1010101 (sin el cero de
    # la izquierda), que en binario sigue siendo 55h; 102 no es binario ni
    # cabe como hexadecimal
    $celdaT32.Value2 = '01010101'
    $binT32 = [int]$xl.Run('Test_Mem', 0x80)
    $celdaT32.Value2 = '102'
    Comprobar 'T32 · binario sin b y error' ("{0:X2}h | {1:X2}h | {2}" -f $binT32, [int]$xl.Run('Test_Mem', 0x80), $ws.Range('ESTADO').Text) "55h | 55h | Valor inválido '102'*(con la matriz en binario, hasta 8 cifras 0/1 sin b)."
    [void]$xl.Run('Test_MatrizFormato', 'Dec')
    $celdaT32.Value2 = '42'
    $decT32 = [int]$xl.Run('Test_Mem', 0x80)
    [void]$xl.Run('Test_MatrizFormato', 'Hex')
    $celdaT32.Value2 = '42'
    Comprobar 'T32 · 42 en decimal y en hexadecimal' ("{0:X2}h | {1:X2}h | «{2}»" -f $decT32, [int]$xl.Run('Test_Mem', 0x80), $celdaT32.Text) '2Ah | 42h | «42»'
    # LOAD (el botón y el Load del catálogo) y RESET vuelven a hexadecimal
    [void]$xl.Run('Test_MatrizFormato', 'Bin')
    [void]$xl.Run('Btn_Reset')
    $resetT32 = [string]$xl.Run('Test_MatrizFormato', '')
    [void]$xl.Run('Test_MatrizFormato', 'Mnem')
    [void]$xl.Run('Btn_Load')
    $loadT32 = [string]$xl.Run('Test_MatrizFormato', '')
    [void]$xl.Run('Test_MatrizFormato', 'Dec')
    [void]$xl.Run('Btn_CatCargar')
    Comprobar 'T32 · hexadecimal tras RESET y LOAD' ("{0} || {1} || {2}" -f $resetT32, $loadT32, $xl.Run('Test_MatrizFormato', '')) 'HEX | 00 00 00 00 | 00 | 1 línea letra 9.5 | boton HEX || HEX | 00 00 00 00 | 00 | 1 línea letra 9.5 | boton HEX || HEX | 00 00 00 00 | 00 | 1 línea letra 9.5 | boton HEX'

    Seccion "33. Pulido de la matriz (T33)"
    # Test_MatrizRotulos: rótulos de fila (la columna a la izquierda de
    # MEM_GRID) con el aviso de número como texto ignorado y la alineación
    # de los bytes (-4108 = centrado); Test_AvisosTexto: celdas con el
    # triangulito verde (aviso no ignorado). Son medidas por COM, no una
    # revisión visual
    Comprobar 'T33 · rótulos de fila sin aviso' ([string]$xl.Run('Test_MatrizRotulos')) '16 de 16 | 00 10 20 30 40 50 60 70 80 90 A0 B0 C0 D0 E0 F0 | -4108 -4108'
    # control negativo: sin Ignore, el rótulo «00» sí tendría el aviso
    $rotT33 = $ws.Range('MEM_GRID').Cells(1, 1).Offset(0, -1)
    $rotT33.Errors.Item(3).Ignore = $false
    $sinIgnoreT33 = $rotT33.Errors.Item(3).Value
    $rotT33.Errors.Item(3).Ignore = $true
    Comprobar 'T33 · control: sin Ignore hay aviso' ("{0} | {1}" -f $sinIgnoreT33, $rotT33.Errors.Item(3).Ignore) 'True | True'
    Comprobar 'T33 · ningún triangulito en la matriz' ([string]$xl.Run('Test_AvisosTexto', $true)) '0'
    # informativo: los que quedan en la hoja, fuera de la matriz (los bytes
    # de los paneles de caché, que ModCache reescribe sin Ignore)
    Write-Host ("  INFO  triangulitos en toda la hoja: {0}" -f $xl.Run('Test_AvisosTexto', $false))
    Comprobar 'T33 · cabecera y rótulos centrados' ("{0} {1} | {2} {3}" -f $ws.Range('MEM_GRID').Rows(1).Offset(-1, 0).HorizontalAlignment, $ws.Range('MEM_GRID').Rows(1).Offset(-1, 0).VerticalAlignment, $rotT33.HorizontalAlignment, $rotT33.VerticalAlignment) '-4108 -4108 | -4108 -4108'
    # título del log: el ancho que Excel necesita para el texto con su letra
    # (AutoFit en una celda libre de _RAM) frente al de su celda combinada
    $titT33 = $ws.Cells.Find('Log de micro-operaciones')
    $pruebaT33 = $wb.Worksheets.Item('_RAM').Range('Z1')
    $pruebaT33.Font.Name = $titT33.Font.Name; $pruebaT33.Font.Size = [double]$titT33.Font.Size; $pruebaT33.Font.Bold = [bool]$titT33.Font.Bold
    $pruebaT33.Value2 = [string]$titT33.Value2; [void]$pruebaT33.EntireColumn.AutoFit()
    $anchoT33 = [double]$pruebaT33.Width
    $pruebaT33.Clear(); $pruebaT33.EntireColumn.ColumnWidth = [double]$wb.Worksheets.Item('_RAM').StandardWidth
    Comprobar 'T33 · título del log completo' ("{0} | ancho {1} de {2} pt | {3}" -f ($anchoT33 -le [double]$titT33.MergeArea.Width), $anchoT33, $titT33.MergeArea.Width, $titT33.Value2) 'True | * | Log de micro-operaciones · lo último arriba · todo en la hoja Log'

    Seccion "34. Hoja Teoria (T35)"
    # la tabla de la ISA sigue saliendo de ModISA: Test_TeoriaIsa la compara
    # fila a fila con Doc_IsaMarkdown, la que exporta el README
    $te = $wb.Worksheets.Item('Teoria')
    $isaT35 = [string]$xl.Run('Test_TeoriaIsa')
    Comprobar 'T35 · tabla ISA = Doc_IsaMarkdown' ("{0} | {1} opcodes" -f $isaT35, @($xl.Run('IsaListaOpcodes')).Count) ("OK {0} filas | {0} opcodes" -f @($xl.Run('IsaListaOpcodes')).Count)
    # el texto (columna A hasta la tabla): un apartado por módulo, en orden,
    # y la tabla al final
    $filaIsaT35 = $te.Range('ISA_INICIO').Row
    $textoT35 = @($te.Range("A1:A$($filaIsaT35 - 1)").Value2 | ForEach-Object { [string]$_ })
    $apartadosT35 = @($textoT35 | Where-Object { $_ -match '^\d+\. ' } | ForEach-Object { ($_ -split ' ')[0] + ' ' + ($_ -split ' ')[1] })
    Comprobar 'T35 · apartados en orden' ($apartadosT35 -join ' | ') '1. Componentes | 2. Ciclo | 3. Flags | 4. Buses | 5. Micro-palabra | 6. Memoria | 7. Fallos | 8. Jerarquía | 9. Entrada | 10. LOAD | 11. Sintaxis | 12. Codificación | 13. Nomenclatura | 14. Tabla'
    Comprobar 'T35 · la tabla, lo último' ("{0} | {1}" -f ($textoT35[-2] -like '14. Tabla completa de la ISA*'), $te.Cells($filaIsaT35, 1).Text) 'True | Opcode'
    # lo nuevo, con su nomenclatura
    $claveT35 = @('Buffer tri-estado', 'Enable = 1', 'alta impedancia (Z', 'como mucho un emisor', 'Horizontal (32 bits', 'Vertical (16 bits', 'ALU_OP: 000 ADD', 'VPN = bits 8–5', 'PA = PFN × 32 + offset',
        'Tabla de marcos: por página, P (presente)', 'marco libre de número más bajo', 'write-back', 'FIFO (por defecto)', 'LRU: sale la usada hace más tiempo', 'L1I (1 línea', 'L2 común (4 líneas',
        'write-through sin write-allocate', 'Inclusiva', 'IO_R o IO_W', 'IN reg, [KBD]: E1', 'OUT [LCD], reg: E1', 'cola circular de 8 B en E0h–E7h', 'LCD 8×1', 'LOAD: registros y PC a 0', 'RESET: registros y PC a 0', 'D = 1 vuelven antes al swap')
    $faltanT35 = @($claveT35 | Where-Object { $c = $_; -not ($textoT35 | Where-Object { $_.Contains($c) }) })
    Comprobar 'T35 · buses, micro-palabra, MMU, caché, E/S, LOAD/RESET' ("faltan «{0}»" -f ($faltanT35 -join ', ')) 'faltan «»'
    # lo que la arquitectura ya no hace: 1A0h y 0A0h no comparten celda
    $viejoT35 = @($textoT35 | Where-Object { $_.Contains('Hasta la MMU') -or $_.Contains('el ensamblador avisa') -or $_.Contains('comparten A0h') })
    Comprobar 'T35 · sin el mapa del Primer Parcial' ("{0} líneas viejas" -f $viejoT35.Count) '0 líneas viejas'

    Seccion "35. Avisos de texto en los paneles de caché (T48)"
    # Test_CacheAvisosTexto cuenta, en las 72 celdas de las líneas de L1I,
    # L1D y L2, los avisos de número como texto que existen Y no están
    # ignorados (Value solo dice que existen). PanelLineas reescribe las
    # líneas en cada fallo o escritura y ahora vuelve a ignorar el aviso
    Comprobar 'T48 · tras generar y abrir' ([string]$xl.Run('Test_CacheAvisosTexto')) '0 de 72'
    # control negativo: sin Ignore, un byte «00» sí tiene el aviso; un
    # repintado del panel lo vuelve a ignorar
    $byteT48 = $ws.Range('CACHE_L1I_LIN').Cells(1, 4)
    $byteT48.Errors.Item(3).Ignore = $false
    $negT48 = [string]$xl.Run('Test_CacheAvisosTexto')
    [void]$xl.Run('CachePanelPintar')
    Comprobar 'T48 · control negativo y repintado' ("{0} | {1} | «{2}»" -f $negT48, $xl.Run('Test_CacheAvisosTexto'), $byteT48.Text) '1 de 72 | 0 de 72 | «00»'
    # fallo y llenado: la búsqueda de 00h trae la línea 00h (ejemplo 1) a L2
    # y a L1I; los bytes conservan sus ceros
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Test_Correr', 3)
    Comprobar 'T48 · llenado de L1I' ("{0} | {1}" -f $xl.Run('Test_CacheAvisosTexto'), ([string]$xl.Run('Test_CachePanel', 'L1I') -replace ' \| H .*$', '' -replace '^[^|]*\| ', '')) '0 de 72 | 1 00 00 10 00 28 82 21 81 51 00 -'
    # repintar tres veces no cambia líneas ni contadores
    $estadoT48 = "{0} | {1}" -f $xl.Run('CacheEstado'), $xl.Run('CacheContadores')
    $lineasT48 = @('L1I', 'L1D', 'L2' | ForEach-Object { [string]$xl.Run('Test_CachePanel', $_) -replace '^[^|]*\| ', '' }) -join ' || '
    1..3 | ForEach-Object { [void]$xl.Run('CachePanelPintar') }
    Comprobar 'T48 · repintados sin cambios' ("{0} | {1} | {2}" -f ($estadoT48 -eq ("{0} | {1}" -f $xl.Run('CacheEstado'), $xl.Run('CacheContadores'))), ($lineasT48 -eq (@('L1I', 'L1D', 'L2' | ForEach-Object { [string]$xl.Run('Test_CachePanel', $_) -replace '^[^|]*\| ', '' }) -join ' || ')), $xl.Run('Test_CacheAvisosTexto')) 'True | True | 0 de 72'
    # hasta HLT: muchos fallos, llenados y escrituras (write-through)
    $finT48 = [string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''
    Comprobar 'T48 · tras ejecutar hasta HLT' ("{0} | {1} | {2}" -f $finT48, ([string]$xl.Run('CacheContadores')).Trim(), $xl.Run('Test_CacheAvisosTexto')) 'HALT | L1I * | 0 de 72'
    [void]$xl.Run('Btn_Load')
    $loadT48 = [string]$xl.Run('Test_CacheAvisosTexto')
    [void]$xl.Run('Test_Correr', 40)
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T48 · tras LOAD y tras RESET' ("{0} | {1} | {2}" -f $loadT48, $xl.Run('Test_CacheAvisosTexto'), ([string]$xl.Run('CacheContadores')).Trim()) '0 de 72 | 0 de 72 | L1I 0/0 L1D 0/0 L2 0/0 RAM 0/0 E/S 0'
    # informativo: los avisos activos que quedan en toda la hoja Simulador
    Write-Host ("  INFO  triangulitos en toda la hoja: {0}" -f $xl.Run('Test_AvisosTexto', $false))

    Seccion "36. Vista Memoria y leyenda del mapa (T49)"
    # La matriz sigue siendo la de T32: 16 × 16 bytes en celdas de 24 ×
    # 15,75 pt, sin combinar, con binario y mnemónico en dos líneas. La vista
    # Memoria encuadra solo la matriz y VistaIr la acerca todo lo que cabe.
    # El zoom de lectura se calcula con el área útil medida en esta pantalla
    # (1360×768, Excel maximizado con la cinta: 1004 × 446 pt, 2026-10-24);
    # VistaIr se comprueba con la ventana de esta instancia. Una matriz de
    # dos columnas por byte se descartó: con ese layout Excel se cerraba al
    # dibujar (#93)
    $mgT49 = $ws.Range('MEM_GRID')
    Comprobar 'T49 · la matriz de T32, sin combinar' ("{0}x{1} | combinadas {2} | byte {3} x {4} pt" -f $mgT49.Rows.Count, $mgT49.Columns.Count, $mgT49.MergeCells, $mgT49.Cells(1, 1).Width, $mgT49.Cells(1, 1).Height) '16x16 | combinadas False | byte 24 x 15.75 pt'
    $vmT49 = $ws.Range('VISTA_MEMORIA')
    $finColT49 = $vmT49.Column + $vmT49.Columns.Count - 1; $finFilT49 = $vmT49.Row + $vmT49.Rows.Count - 1
    $matrizT49 = ($vmT49.Column -le $mgT49.Column - 1) -and ($finColT49 -ge $ws.Range('MEM_MARCOS').Column) -and ($vmT49.Row -le $mgT49.Row - 2) -and ($finFilT49 -ge $mgT49.Row + 17)
    $soloT49 = ($vmT49.Column -eq $mgT49.Column - 1) -and ($finColT49 -eq $ws.Range('MEM_MARCOS').Column) -and ($finFilT49 -eq $mgT49.Row + 17)
    # la misma cuenta que VistaIr (100 * 0,97 en coma flotante, Int, entre 25
    # y 400); el 400 en double: con un entero, [Math]::Min redondearía antes
    function ZoomT49($r, [double]$ancho, [double]$alto) { [Math]::Floor([Math]::Max([double]25, [Math]::Min([double]400, [Math]::Min(100 * 0.97 * $ancho / [double]$r.Width, 100 * 0.97 * $alto / [double]$r.Height)))) }
    $zoomT49 = ZoomT49 $vmT49 1004 446
    [void]$xl.Run('Test_MatrizFormato', 'Bin'); $binT49 = [double]$mgT49.Font.Size
    [void]$xl.Run('Test_MatrizFormato', 'Hex'); $hexT49 = [double]$mgT49.Font.Size
    Comprobar 'T49 · vista Memoria: solo la matriz' ("contiene {0} | solo {1} | {2:N0} x {3:N0} pt | zoom {4} % | hexadecimal {5:N2} pt | binario y mnemónico {6:N2} pt, 2 líneas" -f $matrizT49, $soloT49, $vmT49.Width, $vmT49.Height, $zoomT49, ($hexT49 * $zoomT49 / 100), ($binT49 * $zoomT49 / 100)) 'contiene True | solo True | 432 x 331 pt | zoom 130 % | hexadecimal 12.35 pt | binario y mnemónico 5.85 pt, 2 líneas'
    # las demás vistas son mayores que la ventana: siguen por debajo del 100 %.
    # E/S baja del 74 al 65 % desde que llega al teclado en pantalla (T51)
    $otrasT49 = @('VISTA_TODO', 'VISTA_CPU', 'VISTA_DISCO', 'VISTA_ES' | ForEach-Object { '{0} {1}' -f ($_ -replace 'VISTA_', ''), (ZoomT49 $ws.Range($_) 1004 446) }) -join ' | '
    Comprobar 'T49 · las demás vistas, bajo el 100 %' $otrasT49 'TODO 35 | CPU 65 | DISCO 51 | ES 65'
    # el botón Memoria aplica ese cálculo con la ventana de esta instancia
    $uwT49 = [double]$xl.ActiveWindow.UsableWidth; $uhT49 = [double]$xl.ActiveWindow.UsableHeight
    [void]$xl.Run('Btn_VistaMemoria')
    $esperaT49 = ZoomT49 $vmT49 $uwT49 $uhT49
    Comprobar 'T49 · Btn_VistaMemoria' ("zoom {0} | fila {1} | columna {2}" -f $xl.ActiveWindow.Zoom, $xl.ActiveWindow.ScrollRow, $xl.ActiveWindow.ScrollColumn) ("zoom {0} | fila {1} | columna {2}" -f $esperaT49, $vmT49.Row, $vmT49.Column)
    $xl.ActiveWindow.Zoom = 50; $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1
    # la leyenda del mapa: 8 pt y su texto cabe (una copia con el alto
    # ajustado al texto), entre la narración y el borde de la zona de traza
    $leyT49 = $ws.Shapes.Item('LBL_LEYENDA_DIAG')
    $copiaT49 = $leyT49.Duplicate(); $copiaT49.TextFrame2.AutoSize = 1
    $altoLeyT49 = [double]$copiaT49.Height; $copiaT49.Delete()
    $narT49 = $ws.Shapes.Item('PANEL_NARRA'); $trT49 = $ws.Shapes.Item('ZONA_TRAZA')
    Comprobar 'T49 · leyenda del mapa a 8 pt' ("{0:N1} pt | cabe {1} | {2} | {3}" -f $leyT49.TextFrame2.TextRange.Font.Size, ($altoLeyT49 -le [double]$leyT49.Height), ([double]$narT49.Top + [double]$narT49.Height -le [double]$leyT49.Top), ([double]$leyT49.Top + [double]$leyT49.Height -le [double]$trT49.Top + [double]$trT49.Height)) '8.0 pt | cabe True | True | True'
    # control de la caída al dibujar que tenía la matriz ancha: 40
    # repintados seguidos de la matriz entera, sin excepción
    $repT49 = 0
    try { for ($k = 1; $k -le 10; $k++) { foreach ($f in 'Bin', 'Hex', 'Mnem', 'Dec') { [void]$xl.Run('Test_MatrizFormato', $f); $repT49++ } } } catch { }
    [void]$xl.Run('Test_MatrizFormato', 'Hex')
    Comprobar 'T49 · 40 repintados seguidos' ("{0} repintados" -f $repT49) '40 repintados'


    Seccion "37. Rendimiento: RUN de cada programa del catálogo (T36)"
    # cada programa con el Load del catálogo, sin animación y a velocidad 10,
    # pulsando RUN (Btn_Run) hasta HLT; el programa 2 con sus 8 teclas ya en
    # la cola y el 5 con una (T55). Sin animación RUN espera 40 ms entre micro-operaciones; el
    # resto es el repintado de los paneles. El 2026-10-25 se midieron de 74
    # a 78 ms por micro-operación con este Excel minimizado, que apenas
    # dibuja, y de 212 a 272 ms con uno oculto, más cerca de una ventana
    # visible. La cota, 400 ms, es una alarma de regresión, no un objetivo
    $cpuT36 = $wb.Worksheets.Item('_CPU')
    $animabaT36 = $cpuT36.Range('B24').Value2; $velocidadT36 = $cpuT36.Range('B23').Value2
    $programasT36 = @(([string]$xl.Run('CatalogoListar')).Split('|'))
    $totalT36 = 0.0
    foreach ($pT36 in $programasT36) {
        [void]$xl.Run('CatalogoCargar', $pT36)
        Set-Valor $cpuT36.Range('B24') $false
        Set-Valor $cpuT36.Range('B23') 10
        if ($pT36 -like 'Programa 2*') { [void]$xl.Run('TecladoEscribir', 'ABCDEFGH') }
        if ($pT36 -like 'Programa 5*') { [void]$xl.Run('TecladoEscribir', 'A') }    # T55: espera una tecla
        if ($pT36 -like 'Programa 7*') { [void]$xl.Run('TecladoEscribir', 'AB') }   # T57: espera dos teclas
        $relojT36 = [Diagnostics.Stopwatch]::StartNew()
        [void]$xl.Run('Btn_Run')
        $sT36 = $relojT36.Elapsed.TotalSeconds; $totalT36 += $sT36
        $microT36 = [int]$cpuT36.Range('B18').Value2
        $msT36 = 1000 * $sT36 / [Math]::Max(1, $microT36)
        $finT36 = if ([int]$cpuT36.Range('B20').Value2 -eq 1) { 'HALT' } else { 'sin HLT' }
        Comprobar ('T36 · RUN ' + ($pT36 -replace ' \(.*$', '')) ("{0} | {1} micro | {2:N1} s | {3:N0} ms/micro | <= 400: {4}" -f $finT36, $microT36, $sT36, $msT36, ($msT36 -le 400)) 'HALT | * micro | * s | * ms/micro | <= 400: True'
    }
    Write-Host ("  INFO  RUN de los {0} programas del catálogo: {1:N0} s" -f $programasT36.Count, $totalT36)
    Set-Valor $cpuT36.Range('B23') $velocidadT36
    $cpuT36.Range('B24').Value2 = [bool]$animabaT36

    Seccion "38. Teclado en pantalla (T51)"
    # 43 formas KEY_<nombre> en TECLADO_PANEL, bajo el LCD y la consola, todas
    # con la macro Btn_Tecla: 40 encolan su carácter, Backspace borra la
    # última de la cola y Caps y Shift cambian lo que dan las demás. Cada clic se hace ejecutando la macro que la tecla
    # tiene asignada (su OnAction), con el nombre que daría Application.Caller
    # puesto antes por Test_TeclaCaller. Los bytes entran por TecladoEncolar
    # (T25), con las reglas de la celda Type y de TECLA
    $p2T51 = 'Programa 2 · Eco del teclado en el LCD'
    $ordenT51 = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ ,.-'
    $especialesT51 = @{ ' ' = 'KEY_SPACE'; ',' = 'KEY_COMMA'; '.' = 'KEY_PERIOD'; '-' = 'KEY_MINUS'; '^' = 'KEY_SHIFT'; '~' = 'KEY_CAPS' }
    function PulsarT51([string]$nombre) { [void]$xl.Run('Test_TeclaCaller', $nombre); [void]$xl.Run($ws.Shapes.Item($nombre).OnAction) }
    # cada carácter, con su tecla (una letra, con la suya en cualquier caso);
    # ^ pulsa Shift y ~ pulsa Caps
    function ClicT51([string]$texto) { foreach ($c in $texto.ToCharArray()) { PulsarT51 $(if ($especialesT51.ContainsKey([string]$c)) { $especialesT51[[string]$c] } else { 'KEY_' + ([string]$c).ToUpper() }) } }
    function ColaT51 { [string]$xl.Run('TecladoEstado') }
    function RotuloT51([string]$nombre) { [string]$ws.Shapes.Item($nombre).TextFrame2.TextRange.Text }
    $teclasT51 = @($ws.Shapes | Where-Object { $_.Name -like 'KEY_*' })
    $macrosT51 = @($teclasT51 | ForEach-Object { $_.OnAction -replace '^.*!', '' } | Sort-Object -Unique) -join ' '
    Comprobar 'T51 · 43 teclas, todas con Btn_Tecla' ("{0} teclas | {1}" -f $teclasT51.Count, $macrosT51) '43 teclas | Btn_Tecla'
    # filas de arriba abajo y, en cada una, de izquierda a derecha; Espacio,
    # centrado bajo las demás, y el teclado, centrado en el panel
    $geoT51 = @($teclasT51 | ForEach-Object { [pscustomobject]@{ n = $_.Name; x = [double]$_.Left; y = [double]$_.Top; w = [double]$_.Width; h = [double]$_.Height; tr = $_.TextFrame2.TextRange } })
    $filasT51 = @($geoT51 | Group-Object { [Math]::Round($_.y) } | Sort-Object { [double]$_.Name } | ForEach-Object { ($_.Group | Sort-Object x | ForEach-Object { $_.tr.Text }) -join ' ' })
    $izqT51 = ($geoT51 | Measure-Object x -Minimum).Minimum; $derT51 = ($geoT51 | ForEach-Object { $_.x + $_.w } | Measure-Object -Maximum).Maximum
    $espT51 = @($geoT51 | Where-Object { $_.n -eq 'KEY_SPACE' })[0]; $panT51 = $ws.Range('TECLADO_PANEL')
    $espCentroT51 = [Math]::Abs($espT51.x + $espT51.w / 2 - ($izqT51 + $derT51) / 2) -le 1
    $tecCentroT51 = [Math]::Abs(($izqT51 + $derT51) / 2 - [double]$panT51.Left - [double]$panT51.Width / 2) -le 1
    Comprobar 'T51 · distribución latinoamericana' ("{0} | Space centrado {1} | teclado centrado {2}" -f ($filasT51 -join ' | '), $espCentroT51, $tecCentroT51) '1 2 3 4 5 6 7 8 9 0 Backspace | Q W E R T Y U I O P | Caps A S D F G H J K L | Shift Z X C V B N M , . - | Space | Space centrado True | teclado centrado True'
    # dentro del panel y bajo su título, sin solaparse, y cada rótulo cabe en
    # su tecla (2 pt de margen a cada lado)
    $pT51 = $ws.Range('TECLADO_PANEL')
    $x0T51 = [double]$pT51.Left; $x1T51 = $x0T51 + [double]$pT51.Width
    $y0T51 = [double]$pT51.Top + [double]$pT51.Rows(1).Height; $y1T51 = [double]$pT51.Top + [double]$pT51.Height
    $fueraT51 = @($geoT51 | Where-Object { $_.x -lt $x0T51 -or $_.y -lt $y0T51 -or $_.x + $_.w -gt $x1T51 -or $_.y + $_.h -gt $y1T51 }).Count
    $solapesT51 = 0
    for ($i = 0; $i -lt $geoT51.Count; $i++) {
        for ($j = $i + 1; $j -lt $geoT51.Count; $j++) {
            $a = $geoT51[$i]; $b = $geoT51[$j]
            if ($a.x -lt $b.x + $b.w -and $b.x -lt $a.x + $a.w -and $a.y -lt $b.y + $b.h -and $b.y -lt $a.y + $a.h) { $solapesT51++ }
        }
    }
    $cortadasT51 = @($geoT51 | Where-Object { [double]$_.tr.BoundWidth -gt $_.w - 4 -or [double]$_.tr.BoundHeight -gt $_.h }).Count
    $tamT51 = @($geoT51 | ForEach-Object { '{0:N0}x{1:N0}' -f $_.w, $_.h } | Sort-Object -Unique) -join ' '
    $letraT51 = @($geoT51 | ForEach-Object { [double]$_.tr.Font.Size } | Sort-Object -Unique) -join ' '
    Comprobar 'T51 · en el panel, sin solapes, legibles' ("fuera {0} | solapes {1} | cortadas {2} | {3} pt | letra {4} pt" -f $fueraT51, $solapesT51, $cortadasT51, $tamT51, $letraT51) 'fuera 0 | solapes 0 | cortadas 0 | 236x22 36x22 66x22 76x22 86x22 pt | letra 11 pt'
    # la vista E/S llega hasta el teclado, y la flecha sube del borde del
    # panel al aviso de la cola, como la de la consola
    $vT51 = $ws.Range('VISTA_ES')
    $enVistaT51 = ($pT51.Row -ge $vT51.Row) -and ($pT51.Row + $pT51.Rows.Count -le $vT51.Row + $vT51.Rows.Count) -and ($pT51.Column -ge $vT51.Column) -and ($pT51.Column + $pT51.Columns.Count -le $vT51.Column + $vT51.Columns.Count)
    $flT51 = $ws.Shapes.Item('G_TECLADO_KBD'); $avT51 = $ws.Range('KBD_AVISO').MergeArea
    $saleT51 = [Math]::Abs([double]$flT51.Top + [double]$flT51.Height - [double]$pT51.Top) -le 2
    $llegaT51 = ([double]$flT51.Top -ge [double]$avT51.Top) -and ([double]$flT51.Top -le [double]$avT51.Top + [double]$avT51.Height) -and ([Math]::Abs([double]$flT51.Left - [double]$avT51.Left - [double]$avT51.Width) -le 3)
    Comprobar 'T51 · en la vista E/S, con flecha a la cola' ("vista E/S {0} | flecha: sale del panel {1}, llega al aviso de la cola {2}" -f $enVistaT51, $saleT51, $llegaT51) 'vista E/S True | flecha: sale del panel True, llega al aviso de la cola True'
    # lo que da cada tecla según Caps y Shift (TeclaCaracterCon, sin
    # pulsarla): una letra va en mayúscula con Caps o con Shift, no con los
    # dos; con Shift, cifras y , . - dan su segundo carácter; Caps, una
    # minúscula o una forma que no es tecla no dan nada
    $casosT51 = @(@('KEY_Q', $true, $false), @('KEY_Q', $false, $false), @('KEY_Q', $true, $true), @('KEY_Q', $false, $true), @('KEY_1', $true, $false), @('KEY_1', $false, $true), @('KEY_0', $true, $true), @('KEY_MINUS', $true, $true), @('KEY_SPACE', $true, $true), @('KEY_CAPS', $true, $false), @('KEY_q', $true, $false), @('BTN_RUN', $true, $true))
    $danT51 = @($casosT51 | ForEach-Object { '«{0}»' -f $xl.Run('TeclaCaracterCon', $_[0], $_[1], $_[2]) }) -join ' '
    Comprobar 'T51 · qué da cada tecla con Caps y Shift' $danT51 '«Q» «q» «q» «Q» «1» «!» «=» «_» « » «» «» «»'
    # al empezar, mayúsculas (Caps en verde) y sin Shift; Btn_Tecla sin un
    # clic (desde aquí Application.Caller no es una forma) no encola nada
    [void]$xl.Run('CatalogoCargar', $p2T51)
    [void]$xl.Run('Btn_Tecla')
    $verdeT51 = 2779967
    Comprobar 'T51 · al empezar: Caps, sin Shift; sin clic, nada' ("Caps {0} verde {1} | Shift {2} verde {3} | {4}" -f $xl.Run('TecladoMayus'), ($ws.Shapes.Item('KEY_CAPS').Fill.ForeColor.RGB -eq $verdeT51), $xl.Run('TecladoShift'), ($ws.Shapes.Item('KEY_SHIFT').Fill.ForeColor.RGB -eq $verdeT51), (ColaT51)) 'Caps True verde True | Shift False verde False | H=0 T=0 N=0 |'
    # cada tecla por su macro: un clic, un byte, su ASCII (Espacio 20h). Tras
    # cada clic se saca el byte: cabeza y cola dan varias vueltas a la cola
    $bytesT51 = @(); $nMalT51 = 0
    foreach ($c in $ordenT51.ToCharArray()) {
        ClicT51 ([string]$c)
        if ([int]$xl.Run('TecladoCuenta') -ne 1) { $nMalT51++ }
        $bytesT51 += '{0:X2}' -f [int]$xl.Run('TecladoDesencolar')
    }
    Comprobar 'T51 · cada tecla, un byte: su ASCII' ("{0} | clics que no dejan 1 byte: {1} | {2}" -f ($bytesT51 -join ' '), $nMalT51, ((ColaT51) -replace ' \|.*$', '')) '30 31 32 33 34 35 36 37 38 39 41 42 43 44 45 46 47 48 49 4A 4B 4C 4D 4E 4F 50 51 52 53 54 55 56 57 58 59 5A 20 2C 2E 2D | clics que no dejan 1 byte: 0 | H=0 T=0 N=0'
    # Caps pasa a minúsculas, rótulos incluidos, y vuelve; Caps no encola
    [void]$xl.Run('CatalogoCargar', $p2T51)
    ClicT51 '~'
    $minT51 = "Caps {0} verde {1} | rótulos {2}{3} | {4}" -f $xl.Run('TecladoMayus'), ($ws.Shapes.Item('KEY_CAPS').Fill.ForeColor.RGB -eq $verdeT51), (RotuloT51 'KEY_A'), (RotuloT51 'KEY_Z'), (ColaT51)
    ClicT51 'hola~'
    Comprobar 'T51 · Caps: minúsculas y vuelta' ("{0} || {1} | Caps {2} | rótulo {3}" -f $minT51, (ColaT51), $xl.Run('TecladoMayus'), (RotuloT51 'KEY_A')) 'Caps False verde False | rótulos az | H=0 T=0 N=0 | || H=0 T=4 N=4 | 68 6F 6C 61 | Caps True | rótulo A'
    # Shift vale para la tecla siguiente: los rótulos dicen qué darán, la
    # tecla da su segundo carácter y Shift se suelta solo; no encola nada
    [void]$xl.Run('CatalogoCargar', $p2T51)
    ClicT51 '^'
    $conShiftT51 = "{0} | Shift verde {1} | {2}" -f ((@('KEY_1', 'KEY_2', 'KEY_3', 'KEY_4', 'KEY_5', 'KEY_6', 'KEY_7', 'KEY_8', 'KEY_9', 'KEY_0', 'KEY_COMMA', 'KEY_PERIOD', 'KEY_MINUS', 'KEY_A') | ForEach-Object { RotuloT51 $_ }) -join ''), ($ws.Shapes.Item('KEY_SHIFT').Fill.ForeColor.RGB -eq $verdeT51), (ColaT51)
    ClicT51 '1'
    Comprobar 'T51 · Shift: rótulos, una tecla y se suelta' ("{0} || {1} | Shift {2} verde {3} | rótulo {4}" -f $conShiftT51, (ColaT51), $xl.Run('TecladoShift'), ($ws.Shapes.Item('KEY_SHIFT').Fill.ForeColor.RGB -eq $verdeT51), (RotuloT51 'KEY_1')) '!"#$%&/()=;:_a | Shift verde True | H=0 T=0 N=0 | || H=0 T=1 N=1 | 21 | Shift False verde False | rótulo 1'
    # cada cifra y , . - con Shift; Shift dos veces se anula
    [void]$xl.Run('CatalogoCargar', $p2T51)
    $simT51 = @()
    foreach ($c in '1234567890,.-'.ToCharArray()) { ClicT51 ('^' + $c); $simT51 += '{0:X2}' -f [int]$xl.Run('TecladoDesencolar') }
    ClicT51 '^^1'
    Comprobar 'T51 · Shift con cada cifra y , . -; doble Shift' ("{0} | doble Shift: {1}" -f ($simT51 -join ' '), ((ColaT51) -replace '^.*\| ', '')) '21 22 23 24 25 26 2F 28 29 3D 3B 3A 5F | doble Shift: 31'
    # ocho clics llenan la cola en orden, sin mover la vista ni la selección;
    # el noveno se rechaza a la vista y no pisa nada
    [void]$xl.Run('CatalogoCargar', $p2T51)
    $vistaAntesT51 = '{0} {1} {2} {3}' -f $xl.ActiveWindow.ScrollRow, $xl.ActiveWindow.ScrollColumn, $xl.ActiveWindow.Zoom, $xl.ActiveCell.Address()
    ClicT51 'HOLA 202'
    $vistaT51 = '{0} {1} {2} {3}' -f $xl.ActiveWindow.ScrollRow, $xl.ActiveWindow.ScrollColumn, $xl.ActiveWindow.Zoom, $xl.ActiveCell.Address()
    Comprobar 'T51 · 8 clics: cola llena, en orden' ("{0} | {1} | vista igual {2}" -f (ColaT51), $xl.Run('Test_TecladoPanel'), ($vistaT51 -eq $vistaAntesT51)) 'H=0 T=0 N=8 | 48 4F 4C 41 20 32 30 32 | H+ O+ L+ A+ ␣+ 2+ 0+ 2+ | HT . . . . . . . | 8 / 8 | FULL | vista igual True'
    ClicT51 '6'
    Comprobar 'T51 · el noveno clic se rechaza' ("{0} | {1} | {2}" -f $ws.Range('KBD_AVISO').Text, $ws.Range('KBD_AVISO').Font.Color, (ColaT51)) "Queue full (8 of 8): key '6' rejected | 192 | H=0 T=0 N=8 | 48 4F 4C 41 20 32 30 32"
    # IN libera un hueco (TecladoDesencolar es lo que hace IN) y el clic
    # siguiente entra en E0h: la cola da la vuelta
    $inT51 = '{0:X2}' -f [int]$xl.Run('TecladoDesencolar')
    ClicT51 '6'
    Comprobar 'T51 · tras IN, otro clic entra (vuelta)' ("IN {0} | {1} | E0h {2:X2} | aviso «{3}»" -f $inT51, (ColaT51), [int]$xl.Run('Test_Mem', 0xE0), $ws.Range('KBD_AVISO').Text) 'IN 48 | H=1 T=1 N=8 | 4F 4C 41 20 32 30 32 36 | E0h 36 | aviso «»'
    # con la cola dada la vuelta, Backspace la hace retroceder de E1h a E0h
    # y el clic siguiente vuelve a entrar ahí
    PulsarT51 'KEY_BACK'
    $atrasT51 = ColaT51
    ClicT51 '7'
    Comprobar 'T51 · Backspace tras la vuelta' ("{0} || {1}" -f $atrasT51, (ColaT51)) 'H=1 T=0 N=7 | 4F 4C 41 20 32 30 32 || H=1 T=1 N=8 | 4F 4C 41 20 32 30 32 37'
    # Backspace borra la última tecla sin leer (su byte vuelve a 00h) y no
    # suelta Shift; con la cola vacía avisa en rojo y no borra nada
    [void]$xl.Run('CatalogoCargar', $p2T51)
    ClicT51 'AB^'
    PulsarT51 'KEY_BACK'
    $unaT51 = "{0} | E1h {1:X2} | aviso «{2}» | Shift {3}" -f (ColaT51), [int]$xl.Run('Test_Mem', 0xE1), $ws.Range('KBD_AVISO').Text, $xl.Run('TecladoShift')
    ClicT51 '^'
    PulsarT51 'KEY_BACK'; PulsarT51 'KEY_BACK'
    Comprobar 'T51 · Backspace' ("{0} || {1} | aviso «{2}» {3}" -f $unaT51, (ColaT51), $ws.Range('KBD_AVISO').Text, $ws.Range('KBD_AVISO').Font.Color) "H=0 T=1 N=1 | 41 | E1h 00 | aviso «Deleted 'B' (42h) from E1h» | Shift True || H=0 T=0 N=0 | | aviso «Nothing to delete: the queue is empty» 192"
    # el programa 2 recibe por IN lo pulsado (mayúsculas, minúsculas, signos y
    # espacio) y lo repite en el LCD; sin infracciones de bus ni colisiones
    # tri-estado
    [void]$xl.Run('CatalogoCargar', $p2T51)
    ClicT51 'H~ola~, 2^1'
    $finT51 = "{0} | {1} | infracciones {2} | colisiones {3}" -f ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), ([string]$xl.Run('Test_Regs') -replace ' ZF=.*$', ''), $xl.Run('ControlInfracciones'), $xl.Run('TriColisiones')
    Comprobar 'T51 · programa 2: eco de lo pulsado' ("{0} | «{1}» cursor {2} | {3}" -f $finT51, $xl.Run('LcdTexto'), $xl.Run('LcdCursor'), ((ColaT51) -replace ' \|.*$', '')) 'HALT | AX=33 BX=0 CX=0 DX=0 | infracciones 0 | colisiones 0 | «Hola, 2!» cursor 0 | H=0 T=0 N=0'
    # la celda Type, el teclado en pantalla y TECLA llenan la misma cola; RESET
    # la vacía como siempre y no toca Caps ni Shift
    [void]$xl.Run('CatalogoCargar', $p2T51)
    $ws.Range('KBD_ENTRADA').Value2 = 'AB'
    ClicT51 'C'
    [void]$xl.Run('Test_Consola', 'TECLA D')
    $mixT51 = ColaT51
    ClicT51 '~'
    [void]$xl.Run('Btn_Reset')
    $trasResetT51 = 'Caps {0} Shift {1}' -f $xl.Run('TecladoMayus'), $xl.Run('TecladoShift')
    ClicT51 '~'
    Comprobar 'T51 · Type, clic y TECLA; RESET' ("{0} || {1} | {2} | {3}" -f $mixT51, (ColaT51), $xl.Run('Test_TecladoPanel'), $trasResetT51) 'H=0 T=4 N=4 | 41 42 43 44 || H=0 T=0 N=0 | | . . . . . . . . | HT . . . . . . . | 0 / 8 | EMPTY | Caps False Shift False'

    Seccion "39. Encendido y apagado (T53)"
    # Power, junto al título; el libro se abre encendido. Apagar es un
    # apagado ordenado: con un RUN en marcha espera al final de la
    # micro-operación, sustituye al botón pendiente y, como RESET, devuelve
    # al swap las páginas con D = 1 antes de dejar a cero la CPU, la RAM, las
    # cachés, el teclado y el LCD. Encender es un arranque en frío. Apagado,
    # los mandos que cambian la CPU, la consola, el teclado y la matriz no
    # hacen nada; el catálogo (Open, Verify, Save as) y las vistas, sí
    $p1T53 = '1. Multiplicación por sumas sucesivas'
    $cpuT53 = $wb.Worksheets.Item('_CPU')
    function EstadoT53 { [string]$ws.Range('ESTADO').Text }
    function TextoT53([string]$forma) { [string]$ws.Shapes.Item($forma).TextFrame2.TextRange.Text }
    function PowerT53 { "{0} | {1} | color {2} | SEC {3} | reloj {4}" -f $xl.Run('SimEncendido'), (TextoT53 'BTN_POWER'), $ws.Shapes.Item('BTN_POWER').Fill.ForeColor.RGB, (TextoT53 'SEC_TXT'), (TextoT53 'VAL_RELOJ') }
    function PresentesT53 { @(0..15 | Where-Object { $xl.Run('TablaPresente', $_) }).Count }
    [void]$xl.Run('Test_Cargar', $p1T53)
    Comprobar 'T53 · botón Power; encendido al empezar' ("{0} | {1}" -f ($ws.Shapes.Item('BTN_POWER').OnAction -replace '^.*!', ''), (PowerT53)) 'Btn_Power | True | Power: ON | color 3506772 | SEC READY | reloj T 0'
    # apagar en reposo: OFF en el botón, el Sequencer y el reloj; el programa
    # sigue en el swap (PROG_OK se conserva, como con RESET)
    [void]$xl.Run('Btn_Power')
    Comprobar 'T53 · apagar en reposo' ("{0} | PROG_OK {1} | {2}" -f (PowerT53), $cpuT53.Range('B26').Value2, ((EstadoT53) -replace ':.*$', '')) 'False | Power: OFF | color 8355711 | SEC OFF | reloj OFF | PROG_OK 1 | Apagado'
    # apagado, los mandos que cambian la CPU no hacen nada y lo dicen
    $avisosT53 = foreach ($m in 'Btn_Step', 'Btn_StepInstr', 'Btn_Run', 'Btn_Load', 'Btn_Reset', 'Btn_CatCargar', 'Btn_Ejemplo') { [void]$xl.Run($m); (EstadoT53) -replace '^Simulador apagado: (.*) no hace nada\..*$', '$1' }
    Comprobar 'T53 · apagado: los mandos no hacen nada' ("{0} | ciclos {1} PC {2} | corriendo {3} | P {4}" -f ($avisosT53 -join ', '), $cpuT53.Range('B18').Value2, $cpuT53.Range('B1').Value2, $cpuT53.Range('B21').Value2, (PresentesT53)) 'STEP, STEP INSTR, RUN, LOAD, RESET, Load, Load | ciclos 0 PC 0 | corriendo 0 | P 0'
    $conT53 = foreach ($o in 'PASO 2', 'EJECUTAR', 'CARGAR', 'RESET', 'TECLA ab') { ([string]$xl.Run('Test_Consola', $o)) -replace ' no hace nada.*$', '' }
    $consultaT53 = '{0} || {1}' -f (([string]$xl.Run('Test_Consola', 'ESTADO')) -replace ' \| INFO.*$', ''), (([string]$xl.Run('Test_Consola', 'REG')) -replace ' \| PC=.*$', '')
    Comprobar 'T53 · apagado: consola' ("{0} || {1}" -f ($conT53 -join ' / '), $consultaT53) 'AVISO: Simulador apagado: PASO / AVISO: Simulador apagado: EJECUTAR / AVISO: Simulador apagado: CARGAR / AVISO: Simulador apagado: RESET / AVISO: Simulador apagado: TECLA || AVISO: Simulador apagado: Power lo enciende (arranque en frío, como RESET). || INFO: AX=00h BX=00h CX=00h DX=00h'
    # apagado, ni el teclado (función, tecla en pantalla y celda Type) ni la
    # matriz cambian la memoria
    $tecT53 = '{0} | {1}' -f $xl.Run('TecladoEncolar', 'A'), $ws.Range('KBD_AVISO').Text
    [void]$xl.Run('Test_TeclaCaller', 'KEY_B'); [void]$xl.Run('Btn_Tecla')
    $ws.Range('KBD_ENTRADA').Value2 = 'CD'
    $ws.Range('MEM_GRID').Cells(1, 1).Value2 = '55'
    Comprobar 'T53 · apagado: teclado y matriz' ("{0} || {1} | byte 00h {2} | celda {3} | {4}" -f $tecT53, ([string]$xl.Run('TecladoEstado')), $xl.Run('Test_Mem', 0), $ws.Range('MEM_GRID').Cells(1, 1).Text, ((EstadoT53) -replace ':.*$', '')) 'False | Power is off: key rejected || H=0 T=0 N=0 | | byte 00h 0 | celda 00 | Simulador apagado'
    # apagado siguen el catálogo (Open, Verify) y las vistas
    $catT53 = '{0} | {1}' -f (([string]$xl.Run('CatalogoAbrir', $p1T53)) -replace ' abierto.*$', ''), (([string]$xl.Run('CatalogoVerificar')) -replace ':.*$', '')
    [void]$xl.Run('Btn_VistaCPU'); [void]$xl.Run('Btn_VistaTodo')
    Comprobar 'T53 · apagado: catálogo y vistas' $catT53 'OK 1. Multiplicación por sumas sucesivas | OK verificación correcta'
    # encender: arranque en frío; el programa sigue en el swap y se ejecuta
    [void]$xl.Run('Btn_Power')
    Comprobar 'T53 · encender: arranque en frío' ("{0} | PC {1} | HLT {2} | PROG_OK {3} | P {4} | {5}" -f (PowerT53), $cpuT53.Range('B1').Value2, $cpuT53.Range('B20').Value2, $cpuT53.Range('B26').Value2, (PresentesT53), ((EstadoT53) -replace ':.*$', '')) 'True | Power: ON | color 3506772 | SEC READY | reloj T 0 | PC 0 | HLT 0 | PROG_OK 1 | P 0 | Encendido'
    Comprobar 'T53 · el programa del swap se ejecuta' ("{0} | PROD {1}" -f (([string]$xl.Run('Test_Correr', 20000)) -replace ' micro=.*$', ''), $xl.Run('Test_MemV', 0x82)) 'HALT | PROD 15'
    # apagar tras HLT con la página 4 modificada: su write-back llega al swap
    # antes de vaciar la RAM; encendido otra vez, el swap lo conserva
    $antesT53 = 'D {0} | swap 081h {1} 082h {2}' -f $xl.Run('TablaSucia', 4), $xl.Run('SwapLeer', 0x81), $xl.Run('SwapLeer', 0x82)
    [void]$xl.Run('Btn_Power')
    $ramT53 = @(0..0xDF | Where-Object { [int]$xl.Run('Test_Mem', $_) -ne 0 }).Count
    $apagadoT53 = 'swap 081h {0} 082h {1} | P {2} | RAM 00h-DFh distintos de 0: {3} | HLT {4} PC {5}' -f $xl.Run('SwapLeer', 0x81), $xl.Run('SwapLeer', 0x82), (PresentesT53), $ramT53, $cpuT53.Range('B20').Value2, $cpuT53.Range('B1').Value2
    [void]$xl.Run('Btn_Power')
    Comprobar 'T53 · apagar guarda las páginas modificadas' ("{0} || {1} || encendido: swap 082h {2}" -f $antesT53, $apagadoT53, $xl.Run('SwapLeer', 0x82)) 'D True | swap 081h 3 082h 0 || swap 081h 0 082h 15 | P 0 | RAM 00h-DFh distintos de 0: 0 | HLT 0 PC 0 || encendido: swap 082h 15'
    # con un RUN en marcha (Test_RunVivo hace de bucle), Power pide la parada
    # y se apaga al acabar la micro-operación; un LOAD pulsado entretanto no
    # sustituye al apagado, y después no queda nada pendiente
    [void]$xl.Run('Test_Cargar', $p1T53)
    [void]$xl.Run('Test_RunVivo', $true)
    [void]$xl.Run('Btn_Power')
    $pidiendoT53 = '{0} | pausa {1} | {2}' -f $xl.Run('SimEncendido'), $cpuT53.Range('B22').Value2, ((EstadoT53) -replace ':.*$', '')
    [void]$xl.Run('Btn_Load')
    $loadT53 = (EstadoT53) -replace ':.*$', ''
    [void]$xl.Run('Test_RunVivo', $false)
    $trasT53 = '{0} | corriendo {1} pausa {2}' -f (PowerT53), $cpuT53.Range('B21').Value2, $cpuT53.Range('B22').Value2
    [void]$xl.Run('Test_RunVivo', $false)
    Comprobar 'T53 · apagar con RUN en marcha' ("{0} | LOAD: {1} || {2} || otra vez: {3}" -f $pidiendoT53, $loadT53, $trasT53, $xl.Run('SimEncendido')) 'True | pausa 1 | Apagando | LOAD: Apagando || False | Power: OFF | color 8355711 | SEC OFF | reloj OFF | corriendo 0 pausa 0 || otra vez: False'
    # un botón ya pendiente lo sustituye el apagado
    [void]$xl.Run('Btn_Power')
    [void]$xl.Run('Test_Cargar', $p1T53)
    [void]$xl.Run('Test_RunVivo', $true)
    [void]$xl.Run('Btn_Step')
    [void]$xl.Run('Btn_Power')
    [void]$xl.Run('Test_RunVivo', $false)
    Comprobar 'T53 · el apagado sustituye al pendiente' ("{0} | ciclos {1}" -f $xl.Run('SimEncendido'), $cpuT53.Range('B18').Value2) 'False | ciclos 0'
    # una marca de RUN huérfana (sin bucle vivo) no impide apagar
    [void]$xl.Run('Btn_Power')
    Set-Valor $cpuT53.Range('B21') ([double]1)
    [void]$xl.Run('Btn_Power')
    Comprobar 'T53 · marca de RUN huérfana' ('{0} | corriendo {1}' -f $xl.Run('SimEncendido'), $cpuT53.Range('B21').Value2) 'False | corriendo 0'
    # seis cambios seguidos: termina encendido; un programa guardado en el
    # catálogo se conserva y se abre; la consola vuelve a ejecutar
    [void]$xl.Run('Btn_Power')
    [void]$xl.Run('CatalogoAbrir', $p1T53)
    $nomT53 = 'Prueba T53'
    $guardaT53 = ([string]$xl.Run('CatalogoGuardar', $nomT53)) -replace ' guardado.*$', ''
    1..6 | ForEach-Object { [void]$xl.Run('Btn_Power') }
    $sigueT53 = '{0} | en la lista {1} | {2}' -f $guardaT53, (@(([string]$xl.Run('CatalogoListar')).Split('|')) -contains $nomT53), (([string]$xl.Run('CatalogoAbrir', $nomT53)) -replace ' abierto.*$', '')
    [void]$xl.Run('Test_Cargar', $p1T53)
    $pasoT53 = ([string]$xl.Run('Test_Consola', 'PASO 2')) -replace ' micro-operaci.*$', ''
    # limpieza: Delete pregunta y Confirm borra (EF-19)
    [void]$xl.Run('CatalogoBorrar', $nomT53); [void]$xl.Run('CatalogoConfirmar')
    Comprobar 'T53 · 6 cambios; catálogo y consola' ("{0} | {1} | {2}" -f (PowerT53), $sigueT53, $pasoT53) 'True | Power: ON | color 3506772 | SEC * | reloj T * | OK Prueba T53 | en la lista True | OK Prueba T53 | OK: PASO → 2'

    Seccion "40. Subconjunto C/C++ (T42)"
    # La hoja «C++ (subconjunto)»: ModCSubset traduce el código C a ASM de la
    # ISA; «Compilar y cargar» lo copia al editor del simulador y pulsa LOAD,
    # y la CPU real lo ejecuta (Test_Correr). Los valores esperados están
    # calculados a mano, módulo 256; no salen del traductor
    $c8T42 = $wb.Worksheets.Item('C++ (subconjunto)')
    $ejT42 = $wb.Worksheets.Item('_EjemplosC')
    function C8T42([string[]]$lineas) { [string]$xl.Run('Test_Cpp', ($lineas -join '|'), 20000) }
    function TradT42([string[]]$lineas) { [string]$xl.Run('Test_CppTraducir', ($lineas -join '|')) }
    $botonesT42 = @('BTN_CPP_ABRIR', 'BTN_CPP_COMPILAR', 'BTN_CPP_CARGAR', 'BTN_CPP_VARIABLES') | ForEach-Object { $c8T42.Shapes.Item($_).OnAction -replace '^.*!', '' }
    $listaT42 = @(2..4 | ForEach-Object { $ejT42.Cells($_, 4).Text }) -join ' | '
    Comprobar 'T42 · hoja, botones y ejemplos' ("{0} | {1} | al abrir: {2}" -f ($botonesT42 -join ' '), $listaT42, ($c8T42.Range('CPP_MENSAJE').Text -replace ' instrucciones.*$', '')) 'Btn_CppAbrir Btn_CppCompilar Btn_CppCargar Btn_CppVariables | Aritmética: a + b - c | if / else: el mayor de dos | while: suma de 1 a n | al abrir: OK *'
    # los tres ejemplos por su camino real: Abrir, Compilar y cargar (editor
    # del simulador + LOAD), RUN hasta HLT y Variables
    $casosT42 = @(
        @('Aritmética: a + b - c', 'a=200 b=100 c=50 r=4'),
        @('if / else: el mayor de dos', 'x=37 y=52 mayor=52'),
        @('while: suma de 1 a n', 'n=5 i=6 suma=15')
    )
    foreach ($c in $casosT42) {
        [void]$xl.Run('CppAbrir', $c[0])
        $cargaT42 = ([string]$xl.Run('CppCargar')) -replace ':.*$', ''
        $mismoT42 = $ws.Range('EDITOR_COD').Cells(1, 1).Text -eq $c8T42.Range('CPP_ASM').Cells(1, 1).Text
        $finT42 = ([string]$xl.Run('Test_Correr', 20000)) -replace ' micro=.*$', ''
        Comprobar ('T42 · ' + $c[0]) ("{0} | editor = ASM {1} | {2} | {3}" -f $cargaT42, $mismoT42, $finT42, $xl.Run('CppVariables')) ("OK Programa cargado | editor = ASM True | HALT | {0}" -f $c[1])
    }
    # el ASM pasó por el ensamblador de siempre: el primer ejemplo empieza
    # por MOV AX, 200 (10 C8) y STORE [100h], AX (28h con A8 = 2Ch, 00)
    [void]$xl.Run('CppAbrir', 'Aritmética: a + b - c')
    [void]$xl.Run('CppCargar')
    Comprobar 'T42 · bytes del ensamblador y del swap' ("{0} || {1} || swap {2:X2} {3:X2} {4:X2} {5:X2}" -f $xl.Run('Test_Editor', 1), $xl.Run('Test_Editor', 2), [int]$xl.Run('SwapLeer', 0), [int]$xl.Run('SwapLeer', 1), [int]$xl.Run('SwapLeer', 2), [int]$xl.Run('SwapLeer', 3)) '000 | 10 C8 || 002 | 2C 00 || swap 10 C8 2C 00'
    # límites de 8 bits: módulo 256 en ++, --, + y -
    Comprobar 'T42 · aritmética módulo 256' (C8T42 @('int a = 255;', 'a++;', 'int b = 0;', 'b--;', 'int c = 200 + 100;', 'int d = 10 - 20;')) 'HALT | a=0 b=255 c=44 d=246'
    # comparaciones sin signo (200 > 100 aunque con signo 200 sería -56),
    # con variables y con números a cada lado
    Comprobar 'T42 · comparaciones > < ==' (C8T42 @('int x = 200;', 'int y = 100;', 'int r = 0;', 'if (x > y) {', 'r += 1;', '}', 'if (x < y) {', 'r += 2;', '}', 'if (x == y) {', 'r += 4;', '}')) 'HALT | x=200 y=100 r=1'
    Comprobar 'T42 · comparaciones != <= >=' (C8T42 @('int x = 200;', 'int y = 100;', 'int r = 0;', 'if (x != y) {', 'r += 1;', '}', 'if (x <= y) {', 'r += 2;', '}', 'if (x >= y) {', 'r += 4;', '}')) 'HALT | x=200 y=100 r=5'
    Comprobar 'T42 · comparaciones con números' (C8T42 @('int x = 7;', 'int r = 0;', 'if (x == 7) {', 'r += 1;', '}', 'if (8 > x) {', 'r += 2;', '}', 'if (x <= 6) {', 'r += 4;', '}', 'if (x >= 7) {', 'r += 8;', '}')) 'HALT | x=7 r=11'
    # bloques anidados: if / else dentro de un while, con el else en la
    # línea siguiente a su }; y un return en medio, que salta al HLT final
    Comprobar 'T42 · while con if / else dentro' (C8T42 @('int main(void) {', 'int k = 0;', 'int a = 0;', 'int b = 0;', 'int t = 0;', 'while (k != 4) {', 'if (t == 0) {', 'a++;', 't = 1;', '}', 'else {', 'b += 2;', 't = 0;', '}', 'k++;', '}', 'return 0;', '}')) 'HALT | k=4 a=2 b=4 t=0'
    Comprobar 'T42 · return en medio' (C8T42 @('int a = 1;', 'if (a == 1) {', 'return 0;', '}', 'a = 9;')) 'HALT | a=1'
    # errores: cada uno con su línea, marcada en rojo en el código C
    $erroresT42 = @(
        @(@('int x = 300;'), 'ERR línea 1: el número 300 no cabe en 8 bits (0-255)'),
        @(@('int x;', 'y = 1;'), 'ERR línea 2: la variable y no está declarada'),
        @(@('int a;', 'int a;'), 'ERR línea 2: la variable a ya está declarada en la línea 1'),
        @(@('int a;', 'int b;', 'a = a * b;'), 'ERR línea 3: solo se admiten + y -'),
        @(@('for (int i = 0; i < 3; i++) {'), 'ERR línea 1: for no está admitido: usa while'),
        @(@('int a = 1'), 'ERR línea 1: falta ; al final'),
        @(@('int a = 0;', 'while (a < 3) {', 'a++;'), 'ERR línea 2: falta la } que cierra el while de esta línea'),
        @(@('int a;', 'if (a) {', '}'), 'ERR línea 2: la condición compara dos valores: (a OP b), con OP = == != < > <= >='),
        @(@('#include <iostream>'), 'ERR línea 1: #include y las directivas no están admitidas (no hacen falta)'),
        @(@('int a = -1;'), 'ERR línea 1: un valor negativo no cabe en 8 bits sin signo: escribe 255 en vez de -1'),
        @(@('int a;', 'cout << a;'), 'ERR línea 2: << y >> no están admitidos (tampoco cin ni cout)'),
        @(@('int a;', 'if (a > 1) {', '} else if (a < 1) {', '}'), 'ERR línea 3: else if no está admitido: pon el if dentro del else'),
        @(@('int a;', 'if (a > 1) {', 'int b;', '}'), 'ERR línea 3: declara las variables fuera de if y while (al principio)'),
        @(@(1..21 | ForEach-Object { "int v$_;" }), 'ERR línea 21: el ASM generado ocupa 43 líneas y el editor del simulador tiene 40: hay que acortar el programa')
    )
    $malT42 = @()
    foreach ($e in $erroresT42) {
        $resT42 = TradT42 $e[0]
        $linT42 = [int](($resT42 -replace '^ERR línea (\d+):.*$', '$1'))
        $rojaT42 = $c8T42.Range('CPP_FUENTE').Cells($linT42, 1).Interior.Color -eq 13551615
        if ($resT42 -ne $e[1] -or -not $rojaT42) { $malT42 += "[$resT42 | roja $rojaT42]" }
    }
    Comprobar 'T42 · 14 errores con su línea, en rojo' ("{0} de {1} distintos{2}" -f $malT42.Count, $erroresT42.Count, $(if ($malT42) { ': ' + ($malT42 -join ' ') })) '0 de 14 distintos'
    # un error no toca el programa cargado en el simulador
    [void]$xl.Run('CatalogoCargar', '1. Multiplicación por sumas sucesivas')
    $antesT42 = '{0} | PROG_OK {1} | swap 000h {2:X2}' -f $ws.Range('EDITOR_COD').Cells(1, 1).Text, $wb.Worksheets.Item('_CPU').Range('B26').Value2, [int]$xl.Run('SwapLeer', 0)
    $errT42 = C8T42 @('int a = 1;', 'b = 2;')
    $despuesT42 = '{0} | PROG_OK {1} | swap 000h {2:X2}' -f $ws.Range('EDITOR_COD').Cells(1, 1).Text, $wb.Worksheets.Item('_CPU').Range('B26').Value2, [int]$xl.Run('SwapLeer', 0)
    Comprobar 'T42 · un error no toca el programa cargado' ("{0} || igual {1}" -f $errT42, ($antesT42 -eq $despuesT42)) 'ERR línea 2: la variable b no está declarada || igual True'

    Seccion "41. Presión del swap (T54)"
    # Programa 4: escribe un byte en cada página 2-15 (k·11h en la página k)
    # con el código en las páginas 0 y 1: las 16 páginas del swap para 7
    # marcos paginables (el 7 es de E/S). Los contadores, las páginas que
    # quedan en RAM y los bytes del swap están calculados a mano en el README
    # (programa 4), no ajustados a lo observado; cada medida empieza con LOAD
    $p4T54 = 'Programa 4 · Presión del swap (16 páginas)'
    function SwapT54 { @(2..15 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('SwapLeer', 32 * $_) }) -join ' ' }
    # páginas presentes, con D si están modificadas
    function ResidentesT54 { @(0..15 | Where-Object { $xl.Run('TablaPresente', $_) } | ForEach-Object { '{0}{1}' -f $_, $(if ($xl.Run('TablaSucia', $_)) { 'D' } else { '' }) }) -join ' ' }
    Comprobar 'T54 · en el catálogo' (@(([string]$xl.Run('CatalogoListar')).Split('|')) -contains $p4T54) 'True'
    $esperadoT54 = @{
        FIFO = 'HALT | F=20 E=13 W=10 | T=77 F=20 | AX=255 BX=34 CX=136 DX=0 | en RAM 1 2 8 12D 13D 14D 15D'
        LRU  = 'HALT | F=18 E=11 W=10 | T=77 F=18 | AX=255 BX=34 CX=136 DX=0 | en RAM 1 2 8 12D 13D 14D 15D'
    }
    foreach ($polT54 in 'FIFO', 'LRU') {
        [void]$xl.Run('CatalogoCargar', $p4T54)
        [void]$xl.Run('MmuFijarPolitica', $polT54)
        $finT54 = [string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''
        Comprobar ("T54 · {0}: fallos, expulsiones y write-back" -f $polT54) ("{0} | {1} | {2} | {3} | en RAM {4}" -f $finT54, $xl.Run('MmuPaginacion'), $xl.Run('MmuContadores'), $xl.Run('Test_Regs'), (ResidentesT54)) $esperadoT54[$polT54]
    }
    # al llegar a HLT, el swap tiene lo que volvió con un write-back (páginas
    # 2-11); 12-15 están en RAM, modificadas, y el swap aún guarda su 00h
    $ramT54 = @(12..15 | ForEach-Object { '{0:X2}' -f [int]$xl.Run('MmuLeerVirtual', 32 * $_) }) -join ' '
    Comprobar 'T54 · en HLT: swap y RAM' ("swap {0} | 12-15 en RAM {1}" -f (SwapT54), $ramT54) 'swap 22 33 44 55 66 77 88 99 AA BB 00 00 00 00 | 12-15 en RAM CC DD EE FF'
    # RESET devuelve antes al swap las páginas con D = 1: las 16 páginas del
    # swap quedan con datos (el código en la 0 y la 1) y la RAM, vacía
    [void]$xl.Run('Btn_Reset')
    $codigoT54 = '{0:X2} {1:X2} | {2:X2} {3:X2}' -f [int]$xl.Run('SwapLeer', 0), [int]$xl.Run('SwapLeer', 1), [int]$xl.Run('SwapLeer', 0x20), [int]$xl.Run('SwapLeer', 0x21)
    Comprobar 'T54 · RESET: el swap, lleno' ("swap {0} | código 000h {1} | páginas en RAM {2} | marcos 0-6 distintos de 0: {3}" -f (SwapT54), $codigoT54, @(0..15 | Where-Object { $xl.Run('TablaPresente', $_) }).Count, @(0..0xDF | Where-Object { [int]$xl.Run('Test_Mem', $_) -ne 0 }).Count) 'swap 22 33 44 55 66 77 88 99 AA BB CC DD EE FF | código 000h 10 22 | 10 AA | páginas en RAM 0 | marcos 0-6 distintos de 0: 0'
    # el espacio virtual acaba en 1FFh (no hay página 16): el ensamblador
    # rechaza una dirección o un ORG más allá y el código fuera de 000h-0FFh,
    # y un LOAD que falla no deja ningún programa cargado
    $limT54 = @('STORE [200h], AX', 'ORG 200h') | ForEach-Object { [string]$xl.Run('Test_Linea', $_) -replace ' \| bytes:.*$', '' }
    $codT54 = [string]$xl.Run('Test_Programa', 'ORG 0FFh|MOV AX, 1|HLT', 100)
    Comprobar 'T54 · límites: 1FFh y código en 000h-0FFh' ("{0} || {1} || {2} | PROG_OK {3}" -f $limT54[0], $limT54[1], $codT54, $wb.Worksheets.Item('_CPU').Range('B26').Value2) 'ERR linea 1: Dirección fuera del espacio virtual (máxima 1FFh): 200h || ERR linea 1: Dirección de ORG inválida (000h-1FFh): 200h || ERR linea 2: El código debe ir en 000h-0FFh (páginas 0-7); esta instrucción queda en 0FFh | PROG_OK 0'

    Seccion "42. Recorrido de una tecla hasta el swap (T55)"
    # Programa 5: IN saca la tecla de la cola, STORE la deja en la página 2
    # (solo en la RAM: D = 1 y el swap sigue con 00h) y la presión de T54
    # expulsa la página; su write-back lleva la tecla al swap y LOAD CX la
    # vuelve a traer. Contadores, etapas (con la instrucción de cada una) y
    # bytes calculados a mano en el README (programa 5), no ajustados a lo
    # observado. ModRecorrido solo observa: con y sin "Animar datos", y con
    # el RUN partido en dos (como tras PAUSE), todo sale igual. Cada medida
    # empieza con el Load del catálogo y la tecla A (41h) en la cola
    $p5T55 = 'Programa 5 · Del teclado al swap (write-back)'
    $cpuT55 = $wb.Worksheets.Item('_CPU')
    function CargarT55([string]$pol) {
        [void]$xl.Run('CatalogoCargar', $p5T55)
        [void]$xl.Run('MmuFijarPolitica', $pol)
        [void]$xl.Run('TecladoEscribir', 'A')
    }
    function ResidentesT55 { @(0..15 | Where-Object { $xl.Run('TablaPresente', $_) } | ForEach-Object { '{0}{1}' -f $_, $(if ($xl.Run('TablaSucia', $_)) { 'D' } else { '' }) }) -join ' ' }
    # lo que se compara entre ejecuciones: contadores, registros, páginas,
    # swap, el recorrido y el panel, y el fondo de las celdas que destella
    function FotoT55 {
        "{0} | {1} | {2} | {3} | ciclos {4} instr {5} | en RAM {6} | swap 040h {7:X2} 060h {8:X2} | {9} || {10} || fondos {11} {12}" -f $xl.Run('MmuPaginacion'), $xl.Run('MmuContadores'), $xl.Run('AccesoContadores'), $xl.Run('Test_Regs'),
            $cpuT55.Range('B18').Value2, $cpuT55.Range('B19').Value2, (ResidentesT55), [int]$xl.Run('SwapLeer', 0x40), [int]$xl.Run('SwapLeer', 0x60),
            $xl.Run('Test_Recorrido'), $xl.Run('Test_RecorridoPanel'), $ws.Range('SWAP_GRID').Cells(5, 1).Interior.Color, $ws.Range('KBD_BYTES').Cells(1, 1).Interior.Color
    }
    function FilaT55([int]$k) { $g = $ws.Range('RASTRO_ETAPAS'); '{0} | {1} | {2}' -f $g.Cells($k, 9).Text, $g.Cells($k, 15).Text, $g.Cells($k, 17).Text }
    [void]$xl.Run('CatalogoCargar', $p5T55)
    Comprobar 'T55 · en el catálogo; panel en espera' ("{0} | {1} | {2} | {3}" -f (@(([string]$xl.Run('CatalogoListar')).Split('|')) -contains $p5T55), $xl.Run('Test_Recorrido'), $ws.Range('RASTRO_BYTE').Text, $ws.Range('RASTRO_AHORA').Text) 'True | etapa 0 | -- |  | RAM 0 swap 0 | -- -- -- -- -- -- -- -- | waiting for IN | Type a key, then run a program with IN: Programa 5 takes it to the swap'
    # hasta la etapa 6, en el S1 del STORE [040h] (9 + 15 + 14 + 14 = 52
    # micro-operaciones): la tecla está en la RAM y el swap aún tiene 00h
    CargarT55 'FIFO'
    $hastaT55 = [string]$xl.Run('Test_RecorridoHasta', 6, 500, $false)
    Comprobar 'T55 · etapa 6: IN, AX y STORE [040h]' ("{0} | {1}" -f $hastaT55, $xl.Run('Test_Recorrido')) 'CORRIENDO micro=52 instr=4 PC=07h | etapa 6 | 41h | AX REN1 MDR | RAM 1 swap 0 | 00h 00h 00h 05h 05h 05h -- --'
    Comprobar 'T55 · etapa 6: las etapas en el panel' ((1..8 | ForEach-Object { FilaT55 $_ }) -join ' / ') 'queue E0h (I/O frame 7) | 41h | done / IO_R port 00h → MDR | 41h | done / AX ← MDR | 41h | done / VA 040h → PA 20h (page 2, frame 1) | 41h | done / RAM 20h (L1D write-through) | 41h | done / page 2 D = 1, swap 040h = 00h | 41h | now /  |  |  /  |  | '
    Comprobar 'T55 · etapa 6: RAM y swap distintos' ("{0} || {1} || {2} | rojo {3} | ambar {4} || RAM {5:X2} swap {6:X2} D {7}" -f $ws.Range('RASTRO_BYTE').Text, $ws.Range('RASTRO_DUENOS').Text, $ws.Range('RASTRO_COMPARA').Text, ($ws.Range('RASTRO_COMPARA').Font.Color -eq 192), ($ws.Range('RASTRO_ETAPAS').Rows(6).Interior.Color -eq 10086143), [int]$xl.Run('MmuLeerVirtual', 0x40), [int]$xl.Run('SwapLeer', 0x40), $xl.Run('TablaSucia', 2)) '41h ''A'' || AX, TMP1, MDR · RAM 20h (page 2, frame 1) || RAM 20h = 41h · swap 040h = 00h  differ: page 2 D = 1, not written back yet | rojo True | ambar True || RAM 41 swap 00 D True'
    # el resto, como un RUN que sigue tras PAUSE. FIFO saca primero la
    # página 0 (limpia) en STORE [100h]; el fetch de LOAD (15h) la vuelve a
    # pedir y sale la 2, sucia: su write-back lleva la tecla al swap. El dato
    # de LOAD trae la 2 al marco 2 en lugar de la 3 (sucia: 33h al swap)
    [void]$xl.Run('Test_Correr', 20000)
    $fifoT55 = FotoT55
    Comprobar 'T55 · FIFO: write-back en el fetch de LOAD' ($fifoT55 -replace ' \|\| .*$', '') 'F=10 E=3 W=2 | T=32 F=10 | I=24 D=1 W=7 | AX=65 BX=51 CX=65 DX=0 | ciclos 170 instr 13 | en RAM 0 2 4D 5D 6D 7D 8D | swap 040h 41 060h 33 | etapa 8 | 41h | AX REN1 CX | RAM 1 swap 1 | 00h 00h 00h 05h 05h 05h 15h 15h'
    Comprobar 'T55 · FIFO: etapas 7 y 8, RAM = swap' ("{0} / {1} || {2} || {3} | verde {4} || {5}" -f (FilaT55 7), (FilaT55 8), $ws.Range('RASTRO_DUENOS').Text, $ws.Range('RASTRO_COMPARA').Text, ($ws.Range('RASTRO_COMPARA').Font.Color -eq 2779967), $ws.Range('RASTRO_AHORA').Text) 'FIFO evicts page 2 (frame 1) → swap 040h | 41h | done / page 2 swap → frame 2 → MDR | 41h | now || AX, TMP1, CX · RAM 40h (page 2, frame 2) · swap 040h || RAM 40h = 41h · swap 040h = 41h  same byte | verde True || 15h: page 2 came back from the swap (page-in) and the read brings the key to the MDR'
    # LRU guarda la página 0 (cada fetch la usa) y saca la 2 en el mismo
    # STORE [100h] (13h); LOAD [040h] saca la 3
    CargarT55 'LRU'
    [void]$xl.Run('Test_Correr', 20000)
    Comprobar 'T55 · LRU: write-back en STORE [100h]' ("{0} | {1}" -f ((FotoT55) -replace ' \|\| .*$', ''), (FilaT55 7)) 'F=9 E=2 W=2 | T=32 F=9 | I=24 D=1 W=7 | AX=65 BX=51 CX=65 DX=0 | ciclos 170 instr 13 | en RAM 0 2 4D 5D 6D 7D 8D | swap 040h 41 060h 33 | etapa 8 | 41h | AX REN1 CX | RAM 1 swap 1 | 00h 00h 00h 05h 05h 05h 13h 15h | LRU evicts page 2 (frame 1) → swap 040h | 41h | done'
    # FIFO entero con "Animar datos" a velocidad 10: el mismo resultado,
    # contadores, panel y fondos que partido en dos y sin animar
    $velocidadT55 = $cpuT55.Range('B23').Value2; $animabaT55 = $cpuT55.Range('B24').Value2
    Set-Valor $cpuT55.Range('B23') 10
    CargarT55 'FIFO'
    $relojT55 = [Diagnostics.Stopwatch]::StartNew()
    $animadoT55 = [string]$xl.Run('Test_RecorridoHasta', 99, 20000, $true)
    $sT55 = $relojT55.Elapsed.TotalSeconds
    Set-Valor $cpuT55.Range('B23') $velocidadT55
    $cpuT55.Range('B24').Value2 = [bool]$animabaT55
    Comprobar 'T55 · animado = sin animar' ("{0} | igual {1}" -f $animadoT55, ((FotoT55) -ceq $fifoT55)) 'HALT micro=170 instr=13 PC=18h | igual True'
    Write-Host ("  INFO  Programa 5 animado (FIFO, velocidad 10): {0:N0} s" -f $sT55)
    # RESET pulsado con un RUN en marcha (Test_RunVivo hace de bucle) y la
    # tecla en la RAM: queda pendiente hasta acabar la micro-operación;
    # entonces devuelve la página 2 al swap (write-back) y vacía la RAM
    CargarT55 'FIFO'
    [void]$xl.Run('Test_RecorridoHasta', 6, 500, $false)
    [void]$xl.Run('Test_RunVivo', $true)
    [void]$xl.Run('Btn_Reset')
    $pendienteT55 = '{0} | pausa {1}' -f $xl.Run('Test_Recorrido'), $cpuT55.Range('B22').Value2
    [void]$xl.Run('Test_RunVivo', $false)
    Comprobar 'T55 · RESET pendiente: write-back' ("{0} || {1} || {2} || {3} || {4} || swap {5:X2} | P {6}" -f $pendienteT55, $xl.Run('Test_Recorrido'), (FilaT55 7), $ws.Range('RASTRO_DUENOS').Text, $ws.Range('RASTRO_COMPARA').Text, [int]$xl.Run('SwapLeer', 0x40), @(0..15 | Where-Object { $xl.Run('TablaPresente', $_) }).Count) 'etapa 6 | 41h | AX REN1 MDR | RAM 1 swap 0 | 00h 00h 00h 05h 05h 05h -- -- | pausa 1 || etapa 7 | 41h |  | RAM 0 swap 1 | 00h 00h 00h 05h 05h 05h RS -- || RESET/Power: page 2 (frame 1) → swap 040h | 41h | now || swap 040h || page 2 not in RAM · swap 040h = 41h || swap 41 | P 0'
    # Power: apagar también devuelve la página al swap; encender la conserva
    CargarT55 'LRU'
    [void]$xl.Run('Test_RecorridoHasta', 6, 500, $false)
    [void]$xl.Run('Btn_Power')
    $apagadoT55 = '{0} | {1} | swap {2:X2}' -f $xl.Run('SimEncendido'), $xl.Run('Test_Recorrido'), [int]$xl.Run('SwapLeer', 0x40)
    [void]$xl.Run('Btn_Power')
    Comprobar 'T55 · Power: write-back y swap conservado' ("{0} || {1} | {2} | swap {3:X2}" -f $apagadoT55, $xl.Run('SimEncendido'), $ws.Range('RASTRO_AHORA').Text, [int]$xl.Run('SwapLeer', 0x40)) 'False | etapa 7 | 41h |  | RAM 0 swap 1 | 00h 00h 00h 05h 05h 05h RS -- | swap 41 || True | RESET/Power: CPU and RAM cleared; the key stays in the swap at 040h | swap 41'
    # el eco del programa 2 no cambia; cada IN sigue la tecla nueva, que no
    # pasa de un registro (OUT no escribe en la memoria)
    [void]$xl.Run('CatalogoCargar', 'Programa 2 · Eco del teclado en el LCD')
    [void]$xl.Run('TecladoEscribir', 'ABCDEFGH')
    $ecoT55 = ([string]$xl.Run('Test_Correr', 20000)) -replace ' micro=.*$', ''
    Comprobar 'T55 · programa 2: eco y última tecla' ("{0} | «{1}» | {2}" -f $ecoT55, $xl.Run('LcdTexto'), $xl.Run('Test_Recorrido')) 'HALT | «ABCDEFGH» | etapa 3 | 48h | AX | RAM 0 swap 0 | 02h 02h 02h -- -- -- -- --'

    Seccion "43. Recorridos de la caché (T56)"
    # Programa 6: cada acceso a la caché (CacheEvento) frente a la secuencia
    # razonada a mano en el README (programa 6) con L1I y L1D de 1 línea, L2
    # de 4 (LRU, inclusiva) y write-through sin write-allocate, no ajustada a
    # lo observado. Las rutas del MEMREAD siguen al nivel que atendió el
    # acceso, y con y sin "Animar datos" todo sale igual. Cada medida
    # empieza con el Load del catálogo
    $p6T56 = 'Programa 6 · Recorridos de la caché (L1/L2/RAM)'
    $cpuT56 = $wb.Worksheets.Item('_CPU')
    # los 18 accesos que no son un acierto en L1I (los 31 aciertos se cuentan aparte)
    $eventosT56 = 'I 00h: L1I MISS, L2 MISS -> RAM l0 / D 20h: L1D MISS, L2 MISS -> RAM l1 / D 21h: L1D HIT / W 21h: L1D HIT, L2 HIT l1 -> RAM / D 28h: L1D MISS, L2 MISS -> RAM l2 / I 08h: L1I MISS, L2 MISS -> RAM l3 / W 21h: L1D MISS, L2 HIT l1 -> RAM / I 00h: L1I MISS, L2 HIT l0 / D 20h: L1D MISS, L2 HIT l1 / D 21h: L1D HIT / W 21h: L1D HIT, L2 HIT l1 -> RAM / D 28h: L1D MISS, L2 HIT l2 / I 08h: L1I MISS, L2 HIT l3 / W 21h: L1D MISS, L2 HIT l1 -> RAM / I 10h: L1I MISS, L2 MISS -> RAM l0, vict 00h / W 30h: L1D MISS, L2 MISS -> RAM / I 18h: L1I MISS, L2 MISS -> RAM l2, vict 28h L1D / D 28h: L1D MISS, L2 MISS -> RAM l3, vict 08h'
    function EventosT56([string]$traza) {
        $ev = @(($traza -replace '^[^|]*\| ', '') -split ' / ')
        $aciertosI = @($ev | Where-Object { $_ -match '^I ..h: L1I HIT$' }).Count
        '{0} | {1} accesos, {2} aciertos en L1I | {3}' -f ($traza -replace ' \|.*$', ''), $ev.Count, $aciertosI, (@($ev | Where-Object { $_ -notmatch '^I ..h: L1I HIT$' }) -join ' / ')
    }
    # el estado al llegar a HLT: contadores, líneas, registros, memoria,
    # reglas de los buses, el panel Cache path y el reposo de la animación
    function FotoT56 {
        $lineasT56 = @('L1I', 'L1D' | ForEach-Object { $xl.Run('CacheLinea', $_, 0) }) + @(0..3 | ForEach-Object { $xl.Run('CacheLinea', 'L2', $_) })
        $fondosT56 = @('L1I', 'L1D', 'L2' | ForEach-Object { $ws.Range("CACHE_$($_)_LIN").Interior.Color }) -join ' '
        "{0} | {1} | {2} | {3} | {4} | {5} | ciclos {6} instr {7} | B {8:X2} D {9:X2} | infracciones {10} colisiones {11} | {12} || {13} || fondos {14} guías {15} {16}" -f $xl.Run('CacheContadores'), $xl.Run('CacheEstado'), $xl.Run('Test_CacheIgualRam'), $xl.Run('Test_Regs'), $xl.Run('Test_Accesos'), $xl.Run('MmuContadores'),
            $cpuT56.Range('B18').Value2, $cpuT56.Range('B19').Value2, [int]$xl.Run('Test_MemV', 0x41), [int]$xl.Run('Test_MemV', 0x50), $xl.Run('ControlInfracciones'), $xl.Run('TriColisiones'),
            ($lineasT56 -join ' / '), $xl.Run('Test_CacheRuta'), $fondosT56, $ws.Shapes.Item('G_CACHE_D').Line.DashStyle, $ws.Shapes.Item('G_L2_L1D').Line.DashStyle
    }
    function NarraT56 { [string]$ws.Shapes.Item('NARRA_TXT').TextFrame2.TextRange.Text }
    function RutasT56 { @('E_MAR_SEL', 'E_SEL_MEM', 'E_MEM_MDR' | ForEach-Object { '{0} {1}' -f $_, $(if ($ws.Shapes.Item($_).Line.ForeColor.RGB -eq 3243501) { 'on' } else { 'off' }) }) -join ', ' }
    [void]$xl.Run('CatalogoCargar', $p6T56)
    Comprobar 'T56 · en el catálogo; panel vacío' ("{0} | {1}" -f (@(([string]$xl.Run('CatalogoListar')).Split('|')) -contains $p6T56), $xl.Run('Test_CacheRuta')) 'True |  /  /  /  || No access yet: L1I, L1D and L2 start empty'
    # sin animar, hasta la búsqueda de 018h (micro 245 = 2 × 108 + 14 + 13 +
    # F1 y F2): la L2 está llena y la línea de C (28h), la de uso más
    # antiguo, sale de L2 y por inclusión de L1D; la RAM se lee (rutas del
    # Selector y de la RAM al MDR encendidas)
    $hastaT56 = [string]$xl.Run('Test_CacheTraza', 245, $false)
    Comprobar 'T56 · 018h: víctima e inclusión' ("{0} | {1} | {2} | {3}" -f ($hastaT56 -replace ' \|.*$', ''), $xl.Run('CacheEstado'), $xl.Run('CacheEvento'), (RutasT56)) 'CORRIENDO micro=245 | L1I 18h | L1D -- | L2 10h@42 20h@35 18h@46 08h@33 | I 18h: L1I MISS, L2 MISS -> RAM l2, vict 28h L1D | E_MAR_SEL on, E_SEL_MEM on, E_MEM_MDR on'
    Comprobar 'T56 · 018h: panel y narración' ("{0} || {1}" -f $xl.Run('Test_CacheRuta'), (NarraT56)) 'I 18h: L1I MISS → L2 MISS → RAM 18h–1Fh → L2 line 2 → L1I → MDR / I 12h: L1I HIT → MDR / I 11h: L1I HIT → MDR / W 30h: MDR → L1D MISS, L2 MISS → RAM 30h only (no write-allocate) || Last access: L2 was full: line 28h–2Fh (LRU) left L2 and L1D (inclusion); the new line took L2 line 2 || *Read(18h): L1I MISS y L2 MISS: el Selector lee de la RAM la línea 18h-1Fh, que pasa a la L2 (línea 2) y a la L1I. La L2 estaba llena: sale la línea 28h-2Fh, la de uso más antiguo, y por inclusión también de la L1D. El byte (20h) llega al MDR*'
    # D3 de LOAD AX, [C] (micro 251): acierto en L1I; la RAM no se lee y sus
    # rutas no se encienden
    [void]$xl.Run('Test_CacheTraza', 6, $false)
    Comprobar 'T56 · 019h: L1I HIT sin la RAM' ("{0} | {1} || {2}" -f $xl.Run('CacheEvento'), (RutasT56), (NarraT56)) 'I 19h: L1I HIT | E_MAR_SEL on, E_SEL_MEM off, E_MEM_MDR off || *Read(19h): L1I HIT: el byte sale de la L1I; ni la L2 ni la RAM se usan. El byte (48h) llega al MDR*'
    # el programa entero, sin animar: la secuencia de los 49 accesos
    [void]$xl.Run('CatalogoCargar', $p6T56)
    $trazaT56 = [string]$xl.Run('Test_CacheTraza', 20000, $false)
    Comprobar 'T56 · secuencia de accesos' (EventosT56 $trazaT56) "HALT micro=264 | 49 accesos, 31 aciertos en L1I | $eventosT56"
    $fotoT56 = FotoT56
    Comprobar 'T56 · al llegar a HLT' ($fotoT56 -replace ' \| [0-9A-F]{2}h: .*$', '') 'L1I 31/6 L1D 4/8 L2 8/8 RAM 7/5 E/S 0 | L1I 18h | L1D 28h | L2 10h@42 20h@35 18h@46 28h@48 | OK 6 lineas | AX=51 BX=51 CX=2 DX=51 | I=37 D=7 W=5 | T=49 F=2 | ciclos 264 instr 20 | B 33 D 33 | infracciones 0 colisiones 0'
    Comprobar 'T56 · panel Cache path en HLT' ($xl.Run('Test_CacheRuta')) "I 1Ah: L1I HIT → MDR / D 28h: L1D MISS → L2 MISS → RAM 28h–2Fh → L2 line 3 → L1D → MDR / I 19h: L1I HIT → MDR / I 18h: L1I MISS → L2 MISS → RAM 18h–1Fh → L2 line 2 → L1I → MDR || Last access: L1 hit: neither L2 nor RAM is used, and L2's LRU order does not change"
    # con "Animar datos" a velocidad 10: la misma secuencia y el mismo estado,
    # y la animación vuelve al reposo (fondos blancos, guías discontinuas)
    $velocidadT56 = $cpuT56.Range('B23').Value2; $animabaT56 = $cpuT56.Range('B24').Value2
    Set-Valor $cpuT56.Range('B23') 10
    [void]$xl.Run('CatalogoCargar', $p6T56)
    $relojT56 = [Diagnostics.Stopwatch]::StartNew()
    $animadoT56 = [string]$xl.Run('Test_CacheTraza', 20000, $true)
    $sT56 = $relojT56.Elapsed.TotalSeconds
    Set-Valor $cpuT56.Range('B23') $velocidadT56
    $cpuT56.Range('B24').Value2 = [bool]$animabaT56
    Comprobar 'T56 · animado = sin animar' ("secuencia {0} | estado {1} | {2}" -f ($animadoT56 -ceq $trazaT56), ((FotoT56) -ceq $fotoT56), ($fotoT56 -replace '^.*\|\| fondos ', 'fondos ')) 'secuencia True | estado True | fondos 16777215 16777215 16777215 guías 4 4'
    Write-Host ("  INFO  Programa 6 animado (velocidad 10): {0:N0} s" -f $sT56)
    # editar la RAM en la matriz invalida la línea en cada nivel que la tiene
    # (L1D y L2 tienen 28h-2Fh), y entra en el panel
    $ws.Range('MEM_GRID').Cells(3, 11).Value2 = '55'
    Comprobar 'T56 · editar 2Ah invalida su línea' ("{0} | {1}" -f $xl.Run('CacheEstado'), (([string]$xl.Run('Test_CacheRuta')) -replace ' / .*$', '')) 'L1I 18h | L1D -- | L2 10h@42 20h@35 18h@46 -- | RAM 2Ah edited: 2 line(s) invalidated in L1D, L2'
    # un fallo de página que reutiliza un marco con líneas en caché: en el
    # programa 5 (T55) con FIFO, STORE [100h] lleva la página 8 al marco 0 y
    # sus tres líneas de código salen de L2 y de L1I; después la búsqueda de
    # 015h trae la página 0 al marco 1 (sin líneas en caché)
    [void]$xl.Run('CatalogoCargar', 'Programa 5 · Del teclado al swap (write-back)')
    [void]$xl.Run('MmuFijarPolitica', 'FIFO')
    [void]$xl.Run('TecladoEscribir', 'A')
    [void]$xl.Run('Test_RecorridoHasta', 7, 500, $false)
    Comprobar 'T56 · marco reutilizado: líneas fuera' ("{0} || {1}" -f $xl.Run('Test_CacheRuta'), $xl.Run('Test_Recorrido')) 'I 35h: L1I MISS → L2 MISS → RAM 30h–37h → L2 line 0 → L1I → MDR / W 00h: MDR → L1D MISS, L2 MISS → RAM 00h only (no write-allocate) / Frame 0 reused by a page fault: 4 line(s) invalidated in L1I, L2 / I 14h: L1I HIT → MDR || Last access: Line filled from RAM into free L2 line 0 and L1I || etapa 7 | 41h | AX REN1 | RAM 0 swap 1 | 00h 00h 00h 05h 05h 05h 15h --'
    # RESET y Power vacían las cachés y el panel; el programa sigue en el swap
    [void]$xl.Run('Btn_Reset')
    $resetT56 = '{0} | {1}' -f $xl.Run('CacheContadores'), $xl.Run('Test_CacheRuta')
    [void]$xl.Run('Btn_Power'); [void]$xl.Run('Btn_Power')
    Comprobar 'T56 · RESET y Power: cachés vacías' ("{0} || {1} | {2} | {3}" -f $resetT56, $xl.Run('SimEncendido'), $xl.Run('CacheEstado'), $xl.Run('Test_CacheRuta')) 'L1I 0/0 L1D 0/0 L2 0/0 RAM 0/0 E/S 0 |  /  /  /  || No access yet: L1I, L1D and L2 start empty || True | L1I -- | L1D -- | L2 -- -- -- -- |  /  /  /  || No access yet: L1I, L1D and L2 start empty'

    Seccion "44. Demostración de todos los componentes (T57)"
    # Programa 7 con las teclas AB: una pasada corta por cada bloque, con lo
    # esperado calculado a mano en el README (programa 7, matriz de
    # cobertura). La evidencia son los registros, contadores y paneles que
    # la CPU deja de verdad, no colores: flags, LCD y cola, la micro-palabra
    # contra los buses en cada paso, un solo emisor por bus, MMU, cachés,
    # swap y Byte trace; después, RESET, Power y el paso de C/C++
    $p7T57 = 'Programa 7 · Demostración de todos los componentes'
    $cpuT57 = $wb.Worksheets.Item('_CPU')
    # sin animar (B24 = R_ANIMAR), salvo en la comparación del final
    $velocidadT57 = $cpuT57.Range('B23').Value2; $animabaT57 = $cpuT57.Range('B24').Value2
    Set-Valor $cpuT57.Range('B24') $false
    function CargarT57 { [void]$xl.Run('CatalogoCargar', $p7T57); [void]$xl.Run('TecladoEscribir', 'AB') }
    function FlagsT57 { 'ZF={0} CF={1} SF={2} OF={3}' -f $cpuT57.Range('B11').Value2, $cpuT57.Range('B12').Value2, $cpuT57.Range('B13').Value2, $cpuT57.Range('B14').Value2 }
    function FotoT57 {
        "{0} | {1} | «{2}» | {3} | {4} | {5} | {6} | {7} | {8} | ciclos {9} instr {10} | SUMA {11:X2} TECLA {12:X2} | swap {13:X2} {14:X2} | infracciones {15} colisiones {16} || {17} || {18}" -f $xl.Run('Test_Regs'), (FlagsT57), $xl.Run('LcdTexto'), $xl.Run('TecladoEstado'), $xl.Run('MmuPaginacion'), $xl.Run('MmuContadores'), $xl.Run('Test_Accesos'), $xl.Run('CacheContadores'), $xl.Run('CacheEstado'),
            $cpuT57.Range('B18').Value2, $cpuT57.Range('B19').Value2, [int]$xl.Run('Test_MemV', 0x40), [int]$xl.Run('Test_MemV', 0x41), [int]$xl.Run('SwapLeer', 0x40), [int]$xl.Run('SwapLeer', 0x41), $xl.Run('ControlInfracciones'), $xl.Run('TriColisiones'),
            $xl.Run('Test_Recorrido'), $xl.Run('Test_CacheRuta')
    }
    # el catálogo final: la demo está, los ejemplos 4 y 5 salieron y siguen
    # los tres ejemplos, los tres de la rúbrica y las demos 4-6
    $listaT57 = @(([string]$xl.Run('CatalogoListar')).Split('|'))
    $siguenT57 = @('1. Multiplicación por sumas sucesivas', '2. c = a + b (diapositiva C++ y ASM)', '3. Mayor de dos números (CMP + JC)', 'Programa 1 · A x B con CX y DX (desborde)', 'Programa 2 · Eco del teclado en el LCD', 'Programa 3 · Fallos de página y caché (FIFO/LRU)', 'Programa 4 · Presión del swap (16 páginas)', 'Programa 5 · Del teclado al swap (write-back)', 'Programa 6 · Recorridos de la caché (L1/L2/RAM)') | ForEach-Object { $listaT57 -contains $_ }
    Comprobar 'T57 · catálogo: lo que sigue y lo que sale' ("demo {0} | siguen {1} | salen {2} {3} | {4}" -f ($listaT57 -contains $p7T57), (@($siguenT57 | Where-Object { $_ }).Count), ($listaT57 -contains '4. Cuenta regresiva (bucle con JNZ)'), ($listaT57 -contains '5. Fibonacci hasta desbordar 8 bits (CF)'), $xl.Run('CatalogoCargar', $p7T57)) 'demo True | siguen 9 | salen False False | OK 21 bytes cargados en las páginas virtuales: STEP o RUN'
    # tras ADD CX, BX (micro 83 = 9 + 15 + 14 + 9 + 9 + 9 + 8 + 10): las dos
    # teclas leídas de la cola, el eco en el LCD y 41h + 42h = 83h con SF y OF
    CargarT57
    $mitadT57 = [string]$xl.Run('Test_Correr', 83)
    Comprobar 'T57 · ADD CX, BX: SF = 1, OF = 1' ("{0} | CX {1} | «{2}» | {3}" -f $mitadT57, $cpuT57.Range('B34').Value2, $xl.Run('LcdTexto'), $xl.Run('TecladoEstado')) 'CORRIENDO micro=83 instr=8 PC=0Ah AX=65 BX=66 ZF=0 CF=0 SF=1 OF=1 | CX 131 | «AB      » | H=2 T=2 N=0 |'
    # el programa entero: cada acceso a la caché (los que no son un acierto
    # en L1I) y el estado al llegar a HLT, con la segunda tecla (42h) en la
    # RAM y el swap aún con 00h
    CargarT57
    $trazaT57 = [string]$xl.Run('Test_CacheTraza', 20000, $false)
    $eventosT57 = @(($trazaT57 -replace '^[^|]*\| ', '') -split ' / ')
    Comprobar 'T57 · accesos a la caché' ("{0} | {1} accesos, {2} aciertos en L1I | {3}" -f ($trazaT57 -replace ' \|.*$', ''), $eventosT57.Count, @($eventosT57 | Where-Object { $_ -match '^I ..h: L1I HIT$' }).Count, (@($eventosT57 | Where-Object { $_ -notmatch '^I ..h: L1I HIT$' }) -join ' / ')) 'HALT micro=147 | 22 accesos, 16 aciertos en L1I | I 00h: L1I MISS, L2 MISS -> RAM l0 / I 08h: L1I MISS, L2 MISS -> RAM l1 / W 20h: L1D MISS, L2 MISS -> RAM / D 20h: L1D MISS, L2 MISS -> RAM l2 / W 21h: L1D HIT, L2 HIT l2 -> RAM / I 10h: L1I MISS, L2 MISS -> RAM l3'
    $fotoT57 = FotoT57
    Comprobar 'T57 · al llegar a HLT' $fotoT57 'AX=65 BX=66 CX=131 DX=0 | ZF=1 CF=1 SF=0 OF=0 | «AB      » | H=2 T=2 N=0 | | F=2 E=0 W=0 | T=22 F=2 | I=19 D=1 W=2 | L1I 16/3 L1D 1/2 L2 1/5 RAM 4/2 E/S 0 | L1I 10h | L1D 20h | L2 00h@1 08h@9 20h@19 10h@20 | ciclos 147 instr 13 | SUMA 83 TECLA 42 | swap 00 00 | infracciones 0 colisiones 0 || etapa 6 | 42h | BX | RAM 1 swap 0 | 06h 06h 06h 0Eh 0Eh 0Eh -- -- || I 12h: L1I HIT → MDR / I 11h: L1I HIT → MDR / I 10h: L1I MISS → L2 MISS → RAM 10h–17h → L2 line 3 → L1I → MDR / W 21h: MDR → L1D HIT, L2 HIT (line 2) → RAM 21h (write-through) || Last access: L1 hit: neither L2 nor RAM is used, and L2''s LRU order does not change'
    # RESET: la página 2, sucia, vuelve al swap (write-back) y el Byte trace
    # lo anota; el programa sigue cargado
    [void]$xl.Run('Btn_Reset')
    Comprobar 'T57 · RESET: write-back al swap' ("swap {0:X2} {1:X2} | {2} | PROG_OK {3} | {4}" -f [int]$xl.Run('SwapLeer', 0x40), [int]$xl.Run('SwapLeer', 0x41), $xl.Run('Test_Recorrido'), $cpuT57.Range('B26').Value2, $xl.Run('CacheContadores')) 'swap 83 42 | etapa 7 | 42h |  | RAM 0 swap 1 | 06h 06h 06h 0Eh 0Eh 0Eh RS -- | PROG_OK 1 | L1I 0/0 L1D 0/0 L2 0/0 RAM 0/0 E/S 0'
    # Power: apagar y encender conserva el programa en el swap; con CD
    # vuelve a correr desde el PC 0 (43h + 44h = 87h; 87h + 7Dh = 04h, CF = 1)
    [void]$xl.Run('Btn_Power'); [void]$xl.Run('Btn_Power')
    [void]$xl.Run('TecladoEscribir', 'CD')
    $powerT57 = ([string]$xl.Run('Test_Correr', 20000)) -replace ' micro=.*$', ''
    Comprobar 'T57 · Power conserva el programa' ("{0} | {1} | {2} | {3} | «{4}»" -f $xl.Run('SimEncendido'), $powerT57, $xl.Run('Test_Regs'), (FlagsT57), $xl.Run('LcdTexto')) 'True | HALT | AX=67 BX=68 CX=135 DX=4 | ZF=0 CF=1 SF=0 OF=0 | «CD      »'
    # la micro-palabra derivada coincide con lo que muestran los buses en
    # cada paso, y cada bus activo tiene un solo emisor
    CargarT57
    $controlT57 = [string]$xl.Run('Test_ControlRevisar', 20000)
    $infT57 = '{0} {1}' -f $xl.Run('ControlInfracciones'), $xl.Run('TriColisiones')
    CargarT57
    Comprobar 'T57 · micro-palabra y tri-estado' ("{0} | {1} | infracciones y colisiones {2}" -f $controlT57, $xl.Run('Test_TriRevisar', 20000), $infT57) 'OK 147 pasos, * palabras distintas | OK 147 pasos, * con algun bus activo | infracciones y colisiones 0 0'
    # el paso de C/C++ de la guía: la hoja traduce su primer ejemplo, lo
    # carga por el editor y la CPU lo ejecuta
    [void]$xl.Run('CppAbrir', 'Aritmética: a + b - c')
    $cppT57 = ([string]$xl.Run('CppCargar')) -replace ':.*$', ''
    Comprobar 'T57 · paso C/C++' ("{0} | {1} | {2}" -f $cppT57, (([string]$xl.Run('Test_Correr', 20000)) -replace ' micro=.*$', ''), $xl.Run('CppVariables')) 'OK Programa cargado | HALT | a=200 b=100 c=50 r=4'
    # con "Animar datos" a velocidad 10: la misma secuencia y el mismo estado
    Set-Valor $cpuT57.Range('B23') 10
    CargarT57
    $relojT57 = [Diagnostics.Stopwatch]::StartNew()
    $animadoT57 = [string]$xl.Run('Test_CacheTraza', 20000, $true)
    $sT57 = $relojT57.Elapsed.TotalSeconds
    Set-Valor $cpuT57.Range('B23') $velocidadT57
    $cpuT57.Range('B24').Value2 = [bool]$animabaT57
    Comprobar 'T57 · animado = sin animar' ("secuencia {0} | estado {1}" -f ($animadoT57 -ceq $trazaT57), ((FotoT57) -ceq $fotoT57)) 'secuencia True | estado True'
    Write-Host ("  INFO  Programa 7 animado (velocidad 10): {0:N0} s" -f $sT57)

    Seccion "45. Dato viajero sobre los cables (EF-10)"
    # Con otra escala de pantalla las columnas miden distinto y los cables,
    # anclados a las celdas, se mueven con ellas; el dato seguía la polilínea
    # que _Rutas guardó al generar el libro e iba corrido a la izquierda
    # (2026-11-09). Ahora Viajar recorre los vértices actuales de los cables de
    # su ruta (PuntosCables) y, si no puede leerlos, la polilínea guardada
    # llevada al recuadro de los cables (AjustarAlCable, el respaldo). Para
    # cada ruta se mide la distancia de cada punto a sus cables con los anchos
    # generados y con las columnas del mapa un 25 % más anchas. Nada se anima:
    # Test_ViajePuntos devuelve los puntos que recorre Viajar. Los puntos
    # guardados sin ajustar son el control negativo, y el marco de cada forma
    # confirma que sus vértices siguen a lo dibujado.
    $rutasEF10 = $wb.Worksheets.Item('_Rutas')
    $invEF10 = [Globalization.CultureInfo]::InvariantCulture
    function VerticesEF10([string]$nombre) {
        $v = $ws.Shapes.Item($nombre).Vertices
        $a = $v.GetLowerBound(0); $b = $v.GetLowerBound(1)
        $lista = New-Object System.Collections.Generic.List[double[]]
        for ($i = $a; $i -le $v.GetUpperBound(0); $i++) { $lista.Add([double[]]@([double]$v[$i, $b], [double]$v[$i, ($b + 1)])) }
        return , $lista
    }
    # distancia de un punto al tramo más cercano de la lista (ax, ay, bx, by)
    function DistanciaEF10([double[]]$p, $tramos) {
        $min = [double]::MaxValue
        foreach ($s in $tramos) {
            $dx = $s[2] - $s[0]; $dy = $s[3] - $s[1]; $l2 = $dx * $dx + $dy * $dy
            $t = 0.0
            if ($l2 -gt 0) { $t = [Math]::Max(0.0, [Math]::Min(1.0, (($p[0] - $s[0]) * $dx + ($p[1] - $s[1]) * $dy) / $l2)) }
            $ex = $p[0] - ($s[0] + $t * $dx); $ey = $p[1] - ($s[1] + $t * $dy)
            $d = [Math]::Sqrt($ex * $ex + $ey * $ey)
            if ($d -lt $min) { $min = $d }
        }
        return $min
    }
    # el mayor desajuste entre el recuadro de los vértices de cada cable y el
    # marco de su forma (Left, Top, Width, Height): 0 si Vertices sigue al dibujo
    function MarcosEF10 {
        $max = 0.0; $n = 0
        $ult = $rutasEF10.Cells($rutasEF10.Rows.Count, 1).End(-4162).Row
        $nombres = @(for ($f = 2; $f -le $ult; $f++) { foreach ($parte in ([string]$rutasEF10.Cells($f, 2).Value2).Split(';')) { if ($parte.IndexOf(':') -gt 0) { $parte.Substring(0, $parte.IndexOf(':')) } } }) | Sort-Object -Unique
        foreach ($nom in $nombres) {
            $s = $ws.Shapes.Item($nom)
            $vs = VerticesEF10 $nom
            $xs = @($vs | ForEach-Object { $_[0] }); $ys = @($vs | ForEach-Object { $_[1] })
            $d = @([Math]::Abs(($xs | Measure-Object -Minimum).Minimum - $s.Left), [Math]::Abs(($xs | Measure-Object -Maximum).Maximum - ($s.Left + $s.Width)),
                   [Math]::Abs(($ys | Measure-Object -Minimum).Minimum - $s.Top), [Math]::Abs(($ys | Measure-Object -Maximum).Maximum - ($s.Top + $s.Height))) | Measure-Object -Maximum
            if ($d.Maximum -gt $max) { $max = $d.Maximum }
            $n++
        }
        return @{ n = $n; max = $max }
    }
    # los puntos de la ruta de la fila f de _Rutas: los guardados sin ajustar
    # (-Guardados) o los que recorre Viajar (con -Respaldo, los del respaldo)
    function PuntosEF10([int]$f, [string]$id, [switch]$Guardados, [switch]$Respaldo) {
        $puntos = New-Object System.Collections.Generic.List[double[]]
        if ($Guardados) {
            $np = [int]$rutasEF10.Cells($f, 3).Value2
            $fila = $rutasEF10.Range($rutasEF10.Cells($f, 4), $rutasEF10.Cells($f, 3 + 2 * $np)).Value2
            for ($k = 0; $k -lt $np; $k++) { $puntos.Add([double[]]@([double]$fila[1, (1 + 2 * $k)], [double]$fila[1, (2 + 2 * $k)])) }
        } else {
            foreach ($par in ([string]$xl.Run('Test_ViajePuntos', $id, [bool]$Respaldo)).Split(';')) {
                $xy = $par.Split(' ')
                $puntos.Add([double[]]@([double]::Parse($xy[0], $invEF10), [double]::Parse($xy[1], $invEF10)))
            }
        }
        return , $puntos
    }
    function SinRepetirEF10($puntos) {
        $r = New-Object System.Collections.Generic.List[double[]]
        foreach ($p in $puntos) {
            if ($r.Count -eq 0 -or ([Math]::Abs($p[0] - $r[$r.Count - 1][0]) + [Math]::Abs($p[1] - $r[$r.Count - 1][1])) -gt 0.5) { $r.Add($p) }
        }
        return , $r
    }
    # el orden: con los anchos generados, Viajar pasa por los mismos puntos y
    # en el mismo orden que la polilínea guardada. Un cable recorrido al revés
    # lo cambiaría aunque todos sus puntos sigan sobre los cables.
    function OrdenEF10 {
        $ult = $rutasEF10.Cells($rutasEF10.Rows.Count, 1).End(-4162).Row
        $n = 0; $iguales = 0; $peor = ''
        for ($f = 2; $f -le $ult; $f++) {
            $id = [string]$rutasEF10.Cells($f, 1).Value2
            if (-not [string]$rutasEF10.Cells($f, 2).Value2) { continue }
            $a = SinRepetirEF10 (PuntosEF10 $f $id -Guardados)
            $b = SinRepetirEF10 (PuntosEF10 $f $id)
            $ok = $a.Count -eq $b.Count
            for ($k = 0; $ok -and $k -lt $a.Count; $k++) { $ok = ([Math]::Abs($a[$k][0] - $b[$k][0]) + [Math]::Abs($a[$k][1] - $b[$k][1])) -le 1 }
            if ($ok) { $iguales++ } elseif (-not $peor) { $peor = "$id ($($a.Count) frente a $($b.Count) puntos)" }
            $n++
        }
        return @{ n = $n; iguales = $iguales; peor = $peor }
    }
    # desvío máximo de los puntos de cada ruta respecto de sus cables: los que
    # recorre Viajar, los del respaldo (-Respaldo) o los de _Rutas sin ajustar
    # (-Guardados)
    function DesvioEF10([switch]$Guardados, [switch]$Respaldo) {
        $ult = $rutasEF10.Cells($rutasEF10.Rows.Count, 1).End(-4162).Row
        $cache = @{}; $max = 0.0; $peor = ''; $n = 0; $nPuntos = 0
        for ($f = 2; $f -le $ult; $f++) {
            $id = [string]$rutasEF10.Cells($f, 1).Value2
            $aristas = [string]$rutasEF10.Cells($f, 2).Value2
            if (-not $aristas) { continue }
            $tramos = New-Object System.Collections.Generic.List[double[]]
            foreach ($parte in $aristas.Split(';')) {
                $nom = $parte.Substring(0, $parte.IndexOf(':'))
                if (-not $cache.ContainsKey($nom)) { $cache[$nom] = VerticesEF10 $nom }
                $vs = $cache[$nom]
                for ($i = 0; $i -lt $vs.Count - 1; $i++) { $tramos.Add([double[]]@($vs[$i][0], $vs[$i][1], $vs[$i + 1][0], $vs[$i + 1][1])) }
            }
            $puntos = PuntosEF10 $f $id -Guardados:$Guardados -Respaldo:$Respaldo
            foreach ($p in $puntos) {
                $d = DistanciaEF10 $p $tramos
                if ($d -gt $max) { $max = $d; $peor = $id }
            }
            $n++; $nPuntos += $puntos.Count
        }
        return @{ n = $n; puntos = $nPuntos; max = $max; peor = $peor }
    }
    # columnas de la rejilla del mapa: de la F en adelante, todas del mismo ancho
    $anchoEF10 = [double]$ws.Columns(6).ColumnWidth
    $ultColEF10 = 6
    while ($ultColEF10 -lt 1000 -and [double]$ws.Columns($ultColEF10 + 1).ColumnWidth -eq $anchoEF10) { $ultColEF10++ }
    $mapaEF10 = $ws.Range($ws.Columns(6), $ws.Columns($ultColEF10))
    $vacias = @('', 'E_SIN_SENTIDO', 'NO_EXISTE:1', ':1', ';;') | ForEach-Object { [string]$xl.Run('Test_AjustarAristas', $_) }
    Comprobar 'EF-10 · aristas vacías o mal formadas' ($vacias -join ' | ') 'OK 10 20;30 20 | OK 10 20;30 20 | OK 10 20;30 20 | OK 10 20;30 20 | OK 10 20;30 20'
    Comprobar 'EF-10 · ruta que no existe' ("«{0}»" -f $xl.Run('Test_ViajePuntos', 'NO>EXISTE')) '«»'
    $genEF10 = DesvioEF10; $genGuardEF10 = DesvioEF10 -Guardados; $genRespEF10 = DesvioEF10 -Respaldo
    Comprobar 'EF-10 · tal como se generó' ("{0} rutas | Viajar <= 1,5 pt: {1} | respaldo <= 1,5 pt: {2} | guardados <= 1,5 pt: {3}" -f $genEF10.n, ($genEF10.max -le 1.5), ($genRespEF10.max -le 1.5), ($genGuardEF10.max -le 1.5)) '* rutas | Viajar <= 1,5 pt: True | respaldo <= 1,5 pt: True | guardados <= 1,5 pt: True'
    $ordenEF10 = OrdenEF10
    Comprobar 'EF-10 · Viajar sigue el orden de cada ruta' ("iguales a la polilínea guardada: {0}{1}" -f ($ordenEF10.iguales -eq $ordenEF10.n), $(if ($ordenEF10.peor) { " (primera distinta: $($ordenEF10.peor))" } else { '' })) 'iguales a la polilínea guardada: True'
    try {
        $mapaEF10.ColumnWidth = $anchoEF10 * 1.25
        $anchoEF10b = DesvioEF10; $anchoGuardEF10 = DesvioEF10 -Guardados; $anchoRespEF10 = DesvioEF10 -Respaldo
        $marcosEF10 = MarcosEF10
    } finally {
        $mapaEF10.ColumnWidth = $anchoEF10
    }
    Comprobar 'EF-10 · columnas un 25 % más anchas' ("guardados se salen > 10 pt: {0} | Viajar <= 1,5 pt: {1} | respaldo <= 3 pt: {2} | vértices = marco: {3}" -f ($anchoGuardEF10.max -gt 10), ($anchoEF10b.max -le 1.5), ($anchoRespEF10.max -le 3), ($marcosEF10.max -le 0.5)) 'guardados se salen > 10 pt: True | Viajar <= 1,5 pt: True | respaldo <= 3 pt: True | vértices = marco: True'
    $vueltaEF10 = DesvioEF10
    Comprobar 'EF-10 · anchos restaurados' ("Viajar <= 1,5 pt: {0}" -f ($vueltaEF10.max -le 1.5)) 'Viajar <= 1,5 pt: True'
    Write-Host ("  INFO  columnas F..{0}; {1} rutas y {2} puntos; desvío máximo generado {3:N2} pt; tras ensanchar: guardados {4:N1} pt ({5}), Viajar {6:N2} pt ({7}), respaldo {8:N2} pt ({9}); {10} cables, vértices frente al marco {11:N2} pt" -f $ultColEF10, $genEF10.n, $genEF10.puntos, $genEF10.max, $anchoGuardEF10.max, $anchoGuardEF10.peor, $anchoEF10b.max, $anchoEF10b.peor, $anchoRespEF10.max, $anchoRespEF10.peor, $marcosEF10.n, $marcosEF10.max)

    Seccion "46. Líneas del bus de control (EF-11)"
    # Un indicador por línea sobre el carril de control (CTL_*): RD, WR, IOR e
    # IOW repiten la línea del ciclo de bus (BusLinea); CLK es el nivel del
    # reloj, la paridad de los ciclos T, y RST se activa durante RESET y
    # Power. Test_BusLineas lee las formas, su texto («RD 1») y + si el
    # relleno está encendido, y añade cuántas veces se activó RST.
    function LineasEF11 { [string]$xl.Run('Test_BusLineas') }
    function RstEF11 { [int](((LineasEF11) -split 'RST ')[-1]) }
    function SinCuentaEF11 { (LineasEF11) -replace ' \|\| RST \d+$', '' }
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    Comprobar 'EF-11 · en reposo tras LOAD' (LineasEF11) 'RD 0 | WR 0 | IOR 0 | IOW 0 | CLK 0 | RST 0 || RST *'
    # micro-operación a micro-operación, un programa con las cuatro líneas: las
    # búsquedas leen la memoria (RD), STORE escribe (WR), OUT (IOW) e IN (IOR)
    [void]$xl.Run('Test_Programa', 'MOV AX, 41h|STORE [80h], AX|OUT [LCD], AX|IN BX, [KBD]|HLT', 0)
    [void]$xl.Run('TecladoEscribir', 'Z')
    $mapaEF11 = @{ 'MEM_R' = 'RD'; 'MEM_W' = 'WR'; 'IO_R' = 'IOR'; 'IO_W' = 'IOW' }
    $pasosEF11 = 0; $igualesEF11 = 0; $maxEF11 = 0; $vistasEF11 = @{}; $alternaEF11 = $true; $clkPrevEF11 = $null
    for ($k = 0; $k -lt 400; $k++) {
        $r = [string]$xl.Run('Test_Correr', 1)
        if ($r -notmatch ' micro=1 ') { break }
        $pasosEF11++
        $l = LineasEF11
        $lit = @('RD', 'WR', 'IOR', 'IOW' | Where-Object { $l -match ("(^|\| ){0} 1\+" -f $_) })
        $linea = [string]$xl.Run('BusLinea')
        $esperada = if ($linea) { $mapaEF11[$linea] } else { '' }
        if (($lit.Count -eq 0 -and -not $esperada) -or ($lit.Count -eq 1 -and $lit[0] -eq $esperada)) { $igualesEF11++ }
        if ($lit.Count -gt $maxEF11) { $maxEF11 = $lit.Count }
        foreach ($x in $lit) { $vistasEF11[$x] = $true }
        $clk = if ($l -match 'CLK 1\+') { 1 } elseif ($l -match 'CLK 0') { 0 } else { -1 }
        if ($null -ne $clkPrevEF11 -and $clk -eq $clkPrevEF11) { $alternaEF11 = $false }
        $clkPrevEF11 = $clk
        if ($r -like 'HALT*') { break }
    }
    Comprobar 'EF-11 · una línea por ciclo, la del bus' ("{0} pasos | coinciden con BusLinea {1} | a la vez como mucho {2}" -f $pasosEF11, ($igualesEF11 -eq $pasosEF11), $maxEF11) '* pasos | coinciden con BusLinea True | a la vez como mucho 1'
    Comprobar 'EF-11 · RD, WR, IOR e IOW aparecen' ((@('RD', 'WR', 'IOR', 'IOW') | Where-Object { $vistasEF11[$_] }) -join ' ') 'RD WR IOR IOW'
    Comprobar 'EF-11 · CLK cambia en cada micro-operación' ("alterna {0}" -f $alternaEF11) 'alterna True'
    $quietoEF11 = LineasEF11
    [void]$xl.Run('RelojMostrar'); [void]$xl.Run('Test_Correr', 1)
    Comprobar 'EF-11 · CLK quieto sin micro-operaciones (HLT)' ("{0}" -f ((LineasEF11) -eq $quietoEF11)) 'True'
    $rstEF11 = RstEF11
    [void]$xl.Run('Btn_Reset')
    Comprobar 'EF-11 · RESET: RST se activa y se suelta' ("{0} | pulsos +{1}" -f (SinCuentaEF11), ((RstEF11) - $rstEF11)) 'RD 0 | WR 0 | IOR 0 | IOW 0 | CLK 0 | RST 0 | pulsos +1'
    [void]$xl.Run('BusResetLinea', $true); $conRstEF11 = SinCuentaEF11
    [void]$xl.Run('BusResetLinea', $false)
    Comprobar 'EF-11 · RST encendida y apagada' ("{0} -> {1}" -f $conRstEF11.Split('|')[-1].Trim(), (SinCuentaEF11).Split('|')[-1].Trim()) 'RST 1+ -> RST 0'
    $rstEF11 = RstEF11
    [void]$xl.Run('Btn_Power')
    $apagadoEF11 = SinCuentaEF11
    [void]$xl.Run('Btn_Step')
    $trasStepEF11 = SinCuentaEF11
    [void]$xl.Run('Btn_Power')
    Comprobar 'EF-11 · Power: RST al apagar y al encender' ("{0} | quieto apagado {1} | pulsos +{2} | {3}" -f $apagadoEF11, ($apagadoEF11 -eq $trasStepEF11), ((RstEF11) - $rstEF11), (SinCuentaEF11)) 'RD 0 | WR 0 | IOR 0 | IOW 0 | CLK 0 | RST 0 | quieto apagado True | pulsos +2 | RD 0 | WR 0 | IOR 0 | IOW 0 | CLK 0 | RST 0'

    Seccion "47. Código y datos en la matriz (EF-13)"
    # Cada byte se tiñe según su origen, el que el cargador guarda en el swap
    # (MemTipo): azul = opcode, azul claro = operando, verde = dato (DB, o
    # distinto de 00h sin origen: lo escribió STORE o se editó a mano); lo
    # libre, con el tinte de su marco (par o impar), y el marco 7 de E/S, con
    # el suyo. El resalte del último acceso va encima. TintesEF13 recalcula la
    # regla por COM, con MemTipo y el byte de cada celda, y la compara con el
    # fondo de las 256 celdas tal como quedaron, sin repintar antes
    $mgEF13 = $ws.Range('MEM_GRID'); $cpuEF13 = $wb.Worksheets.Item('_CPU')
    $animabaEF13 = $cpuEF13.Range('B24').Value2      # sin animar (B24 = R_ANIMAR); se restaura al final
    Set-Valor $cpuEF13.Range('B24') $false
    # los colores de MemPintar: I O D libre-par libre-impar E/S leído escrito
    $colEF13 = @(([string]$xl.Run('Test_MatrizColores')).Split(' ') | ForEach-Object { [int]$_ })
    $nombresEF13 = @{}
    foreach ($par in @(@(0, 'opcode'), @(1, 'operando'), @(2, 'dato'), @(3, 'libre'), @(4, 'libre'), @(5, 'E/S'), @(6, 'leído'), @(7, 'escrito'))) { $nombresEF13[$colEF13[$par[0]]] = $par[1] }
    function CeldaEF13([int]$d) { $mgEF13.Cells([int][Math]::Floor($d / 16) + 1, ($d % 16) + 1) }
    function NombreEF13([int]$d) { $c = [int](CeldaEF13 $d).Interior.Color; if ($nombresEF13.ContainsKey($c)) { $nombresEF13[$c] } else { "color $c" } }
    function TintesEF13 {
        $ult = [int]$cpuEF13.Range('B29').Value2; $ultT = [string]$cpuEF13.Range('B30').Value2    # R_ULTMEM, R_ULTMEMT
        $cuenta = [ordered]@{ I = 0; O = 0; D = 0; libre = 0; ES = 0 }; $mal = 0; $primera = ''
        for ($d = 0; $d -lt 256; $d++) {
            $marco = [int][Math]::Floor($d / 32)
            if ($marco -eq 7) { $o = 'ES' }
            else {
                $t = [string]$xl.Run('MemTipo', $d)
                if ($t -ceq 'I' -or $t -ceq 'O' -or $t -ceq 'D') { $o = $t }
                elseif ([int]$xl.Run('Test_Mem', $d) -ne 0) { $o = 'D' }
                else { $o = 'libre' }
            }
            $cuenta[$o]++
            $esperado = switch ($o) { 'I' { $colEF13[0] } 'O' { $colEF13[1] } 'D' { $colEF13[2] } 'ES' { $colEF13[5] } default { $colEF13[3 + ($marco % 2)] } }
            if ($d -eq $ult) { $esperado = if ($ultT -eq 'W') { $colEF13[7] } else { $colEF13[6] } }
            $real = [int](CeldaEF13 $d).Interior.Color
            if ($real -ne $esperado) { $mal++; if (-not $primera) { $primera = ' (primera: {0:X2}h {1}, color {2} en vez de {3})' -f $d, $o, $real, $esperado } }
        }
        return ("I {0} O {1} D {2} libre {3} E/S {4} | distintos {5}{6}" -f $cuenta.I, $cuenta.O, $cuenta.D, $cuenta.libre, $cuenta.ES, $mal, $primera)
    }
    # la leyenda, bajo la matriz: cada muestra con el color que usa MemPintar
    $leyEF13 = $mgEF13.Rows(16).Offset(1, 0)
    $muestrasEF13 = @(1, 4, 7, 9, 11, 13, 15 | ForEach-Object { [int]$leyEF13.Cells(1, $_).Interior.Color }) -join ' '
    $deMemEF13 = @($colEF13[0], $colEF13[1], $colEF13[2], $colEF13[3], $colEF13[5], $colEF13[6], $colEF13[7]) -join ' '
    Comprobar 'EF-13 · leyenda bajo la matriz' ("{0} | colores de MemPintar {1}" -f ((2, 5, 8, 10, 12, 14, 16 | ForEach-Object { [string]$leyEF13.Cells(1, $_).Value2 }) -join ' | '), ($muestrasEF13 -eq $deMemEF13)) 'opcode | operand | data | free | I/O | read | written | colores de MemPintar True'
    # tras LOAD, ninguna página en la RAM: todo libre
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    Comprobar 'EF-13 · tras LOAD, todo libre' (TintesEF13) 'I 0 O 0 D 0 libre 224 E/S 32 | distintos 0'
    # MOV AX, 0 y STORE [PROD], AX (13 + 14 micro-operaciones, como en T32):
    # la página 0 (código) en el marco 0 y la 4 (datos) en el marco 1
    [void]$xl.Run('Test_Correr', 27)
    Comprobar 'EF-13 · ejemplo 1: código en el marco 0, datos en el 1' (TintesEF13) 'I * O * D * libre * E/S 32 | distintos 0'
    Comprobar 'EF-13 · bytes del ejemplo 1, PC y último acceso' ("00h {0} | 01h {1} | 02h {2} | 03h {3} | 20h {4} | PC 04h {5} borde {6} | 22h {7}" -f (NombreEF13 0), (NombreEF13 1), (NombreEF13 2), (NombreEF13 3), (NombreEF13 0x20), (NombreEF13 4), (CeldaEF13 4).Borders.Item(7).Weight, (NombreEF13 0x22)) '00h opcode | 01h operando | 02h opcode | 03h operando | 20h dato | PC 04h opcode borde 4 | 22h escrito'
    # programa 4 con FIFO hasta HLT: 20 fallos y 13 expulsiones (T54). Cada
    # marco reutilizado debe teñirse con la página que guarda ahora
    [void]$xl.Run('CatalogoCargar', 'Programa 4 · Presión del swap (16 páginas)')
    [void]$xl.Run('MmuFijarPolitica', 'FIFO')
    $finEF13 = [string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''
    Comprobar 'EF-13 · programa 4: tras fallos y expulsiones' ("{0} | {1} | {2}" -f $finEF13, $xl.Run('MmuPaginacion'), (TintesEF13)) 'HALT | F=20 E=13 W=10 | I * O * D * libre * E/S 32 | distintos 0'
    # el borde del PC, encima del tinte, y las líneas entre marcos en una
    # columna lejos de la del PC (el borde grueso cambia los de sus vecinas)
    $pcEF13 = [int]$cpuEF13.Range('B31').Value2    # R_ULTPC
    $colBordesEF13 = (($pcEF13 % 16) + 8) % 16 + 1
    Comprobar 'EF-13 · borde del PC y líneas entre marcos' ("PC {0:X2}h borde {1} | {2}" -f $pcEF13, (CeldaEF13 $pcEF13).Borders.Item(7).Weight, ((1, 2, 8, 16 | ForEach-Object { $mgEF13.Cells($_, $colBordesEF13).Borders.Item(9).Weight }) -join ' ')) 'PC *h borde 4 | 2 -4138 -4138 2'
    # el tinte no depende del formato: la foto de T32 en los cuatro
    [void]$xl.Run('Test_MatrizFormato', 'Hex'); $fotoEF13 = [string]$xl.Run('Test_MatrizFoto')
    $distintasEF13 = @('Bin', 'Dec', 'Mnem' | Where-Object { [void]$xl.Run('Test_MatrizFormato', $_); [string]$xl.Run('Test_MatrizFoto') -ne $fotoEF13 }).Count
    Comprobar 'EF-13 · el mismo tinte en los cuatro formatos' ("fotos distintas de la hexadecimal: {0}" -f $distintasEF13) 'fotos distintas de la hexadecimal: 0'
    # como la prueba de T49: 100 repintados seguidos de la matriz entera, con
    # código y datos, sin excepción ni caída de Excel, y el tinte intacto
    $repEF13 = 0; $relojEF13 = [Diagnostics.Stopwatch]::StartNew()
    try { for ($k = 1; $k -le 25; $k++) { foreach ($f in 'Bin', 'Hex', 'Mnem', 'Dec') { [void]$xl.Run('Test_MatrizFormato', $f); $repEF13++ } } } catch { }
    $sRepEF13 = $relojEF13.Elapsed.TotalSeconds
    [void]$xl.Run('Test_MatrizFormato', 'Hex')
    Comprobar 'EF-13 · 100 repintados seguidos' ("{0} repintados | {1}" -f $repEF13, (TintesEF13)) '100 repintados | I * O * D * libre * E/S 32 | distintos 0'
    Write-Host ("  INFO  100 repintados de la matriz: {0:N1} s; {1}" -f $sRepEF13, (TintesEF13))
    # RESET: sin páginas en la RAM todo vuelve a libre, también los bytes que
    # ya valían 00h con origen (operandos y datos a 0, o un HLT)
    [void]$xl.Run('Btn_Reset')
    Comprobar 'EF-13 · RESET: todo libre otra vez' (TintesEF13) 'I 0 O 0 D 0 libre 224 E/S 32 | distintos 0'
    # un byte escrito a mano en el marco 2 es un dato; a 00h vuelve a libre
    $mgEF13.Cells(5, 6).Value2 = '5A'
    $aManoEF13 = "{0} {1}" -f (NombreEF13 0x45), (TintesEF13)
    $mgEF13.Cells(5, 6).Value2 = '00'
    Comprobar 'EF-13 · edición a mano' ("{0} || {1} {2}" -f $aManoEF13, (NombreEF13 0x45), (TintesEF13)) 'dato I 0 O 0 D 1 libre 223 E/S 32 | distintos 0 || libre I 0 O 0 D 0 libre 224 E/S 32 | distintos 0'
    $cpuEF13.Range('B24').Value2 = [bool]$animabaEF13

    Seccion "48. Tabla de marcos interactiva (EF-12)"
    # Seleccionar la fila de la página vpn en la tabla de marcos rodea sus dos
    # filas del swap (y su página en SWAP_RES) con SEL_SWAP y, si está en la
    # RAM, las dos filas de su marco (y su rótulo en MEM_MARCOS) con SEL_RAM;
    # la barra de estado da los datos de la entrada. Solo consulta: la foto
    # del estado (_Swap, _CPU, _RAM, _Cache y los contadores) no cambia
    $cpuEF12 = $wb.Worksheets.Item('_CPU')
    $animabaEF12 = $cpuEF12.Range('B24').Value2
    Set-Valor $cpuEF12.Range('B24') $false
    function FotoEF12 {
        $partes = foreach ($m in @($wb.Worksheets.Item('_Swap').Range('A1:K20').Value2, $cpuEF12.Range('B1:B40').Value2,
                                   $wb.Worksheets.Item('_RAM').Range('A1:A256').Value2, $wb.Worksheets.Item('_Cache').UsedRange.Value2)) { (@($m | ForEach-Object { "$_" })) -join ',' }
        return ($partes -join '||') + '||' + $xl.Run('MmuContadores') + '|' + $xl.Run('MmuPaginacion') + '|' + $xl.Run('AccesoContadores')
    }
    # el recuadro esperado alrededor de dos rangos, como Rodear en ModVirtual
    function CajaEF12($r1, $r2) {
        $x0 = [Math]::Min([double]$r1.Left, [double]$r2.Left); $y0 = [Math]::Min([double]$r1.Top, [double]$r2.Top)
        $x1 = [Math]::Max([double]$r1.Left + [double]$r1.Width, [double]$r2.Left + [double]$r2.Width)
        $y1 = [Math]::Max([double]$r1.Top + [double]$r1.Height, [double]$r2.Top + [double]$r2.Height)
        return @(($x0 - 1.5), ($y0 - 1.5), ($x1 - $x0 + 3), ($y1 - $y0 + 3))
    }
    function RodeaEF12([string]$nombre, $caja) {
        $sh = $ws.Shapes.Item($nombre)
        if ([int]$sh.Visible -eq 0) { return $false }
        $d = @([Math]::Abs($sh.Left - $caja[0]), [Math]::Abs($sh.Top - $caja[1]), [Math]::Abs($sh.Width - $caja[2]), [Math]::Abs($sh.Height - $caja[3])) | Measure-Object -Maximum
        return ($d.Maximum -le 0.6)
    }
    function VisibleEF12([string]$nombre) { try { return ([int]$ws.Shapes.Item($nombre).Visible -ne 0) } catch { return $false } }
    function FilasEF12 {
        $swapBien = 0; $presentes = @(); $ausentes = 0; $marco7 = 0; $mal = @()
        for ($v = 0; $v -lt 16; $v++) {
            [void]$xl.Run('TablaSeleccionar', $v)
            $txt = [string]$ws.Range('ESTADO').Text
            if (RodeaEF12 'SEL_SWAP' (CajaEF12 $ws.Range('SWAP_GRID').Rows($v * 2 + 1).Resize(2) $ws.Range('SWAP_RES').Cells($v * 2 + 1, 1).MergeArea)) { $swapBien++ } else { $mal += "swap $v" }
            $pfn = [int]$xl.Run('SwapResidente', $v)
            if ($pfn -ge 0) {
                if ($pfn -eq 7) { $marco7++ }
                $ok = (RodeaEF12 'SEL_RAM' (CajaEF12 $ws.Range('MEM_GRID').Rows($pfn * 2 + 1).Resize(2) $ws.Range('MEM_MARCOS').Cells($pfn * 2 + 1, 1).MergeArea)) -and ($txt -like "*página $v *en el marco $pfn (*P = 1*")
                if ($ok) { $presentes += "P$v>M$pfn" } else { $mal += "ram $v" }
            } elseif (-not (VisibleEF12 'SEL_RAM') -and $txt -like "*página $v *no está en la RAM (P = 0)*") { $ausentes++ } else { $mal += "ausente $v" }
        }
        return ("16 filas | swap {0} | presentes {1} ({2}) | ausentes {3} con aviso | marco 7 {4}{5}" -f $swapBien, $presentes.Count, ($presentes -join ' '), $ausentes, $marco7, $(if ($mal) { ' | mal: ' + ($mal -join ', ') } else { '' }))
    }
    # ejemplo 1 tras MOV y STORE (como en T32): páginas 0 y 4 en los marcos 0 y 1
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    [void]$xl.Run('Test_Correr', 27)
    $antesEF12 = FotoEF12
    $filasEF12 = FilasEF12
    Comprobar 'EF-12 · las 16 filas, solo consulta' ("{0} | estado igual {1}" -f $filasEF12, ((FotoEF12) -ceq $antesEF12)) '16 filas | swap 16 | presentes 2 (P0>M0 P4>M1) | ausentes 14 con aviso | marco 7 0 | estado igual True'
    # con el ratón: la selección de una celda de la tabla llama a lo mismo
    [void]$ws.Activate()
    [void]$ws.Range('TABLA_FILAS').Cells(5, 3).Select()
    $clicEF12 = [string]$ws.Range('ESTADO').Text
    Comprobar 'EF-12 · seleccionar una celda de la fila 4' ("{0} | {1}" -f (VisibleEF12 'SEL_RAM'), ($clicEF12 -replace '^(Tabla de marcos: página 4 \(VA 080h-09Fh\) en el marco 1 \(PA 20h-3Fh\)).*$', '$1')) 'True | Tabla de marcos: página 4 (VA 080h-09Fh) en el marco 1 (PA 20h-3Fh)'
    [void]$ws.Range('A1').Select()
    # el siguiente acceso a memoria (la búsqueda de la próxima instrucción) la quita
    [void]$xl.Run('Test_Correr', 3)
    Comprobar 'EF-12 · el siguiente acceso quita el resalte' ("swap {0} | ram {1}" -f (VisibleEF12 'SEL_SWAP'), (VisibleEF12 'SEL_RAM')) 'swap False | ram False'
    # apagado: sigue funcionando y tampoco cambia nada
    [void]$xl.Run('Btn_Power')
    $apagadoEF12 = FotoEF12
    [void]$xl.Run('TablaSeleccionar', 9)
    Comprobar 'EF-12 · con el simulador apagado' ("encendido {0} | swap {1} | estado igual {2}" -f $cpuEF12.Range('B37').Value2, (VisibleEF12 'SEL_SWAP'), ((FotoEF12) -ceq $apagadoEF12)) 'encendido 0 | swap True | estado igual True'
    [void]$xl.Run('Btn_Power')
    Comprobar 'EF-12 · encender repinta la tabla y quita el resalte' ("swap {0} | ram {1}" -f (VisibleEF12 'SEL_SWAP'), (VisibleEF12 'SEL_RAM')) 'swap False | ram False'
    # durante la ejecución: RUN deja pasar los clics entre dos micro-operaciones.
    # El programa 4 con FIFO (20 fallos, 13 expulsiones y write-backs) dos
    # veces: de un tirón y micro-operación a micro-operación con una consulta
    # de la fila k mod 16 entre cada dos. El estado final debe ser el mismo
    $p4EF12 = 'Programa 4 · Presión del swap (16 páginas)'
    [void]$xl.Run('CatalogoCargar', $p4EF12); [void]$xl.Run('MmuFijarPolitica', 'FIFO')
    $limpioEF12 = [string]$xl.Run('Test_Correr', 20000) -replace ' .*$', ''
    $fotoLimpiaEF12 = FotoEF12
    $pasosLimpiosEF12 = [int]$cpuEF12.Range('B18').Value2
    [void]$xl.Run('CatalogoCargar', $p4EF12); [void]$xl.Run('MmuFijarPolitica', 'FIFO')
    $pasosEF12 = 0; $erroresEF12 = 0
    for ($k = 0; $k -lt 20000; $k++) {
        $r = [string]$xl.Run('Test_Correr', 1)
        if ($r -notmatch ' micro=1 ') { break }
        $pasosEF12++
        [void]$xl.Run('TablaSeleccionar', $k % 16)
        if (-not ([string]$ws.Range('ESTADO').Text).StartsWith('Tabla de marcos: ')) { $erroresEF12++ }
        if ($r -like 'HALT*') { break }
    }
    Comprobar 'EF-12 · una consulta entre cada dos micro-operaciones' ("{0} | {1} pasos con consulta | mismos pasos {2} | consultas sin error {3} | estado final igual {4}" -f $limpioEF12, $pasosEF12, ($pasosEF12 -eq $pasosLimpiosEF12), ($erroresEF12 -eq 0), ((FotoEF12) -ceq $fotoLimpiaEF12)) 'HALT | * pasos con consulta | mismos pasos True | consultas sin error True | estado final igual True'
    $cpuEF12.Range('B24').Value2 = [bool]$animabaEF12

    Seccion "49. Tablas generadas en inglés (EF-14)"
    # Exportar-Doc.ps1 escribe en README_EN.md las tablas que generan
    # Doc_ControlMarkdown, Doc_IsaMarkdown y Doc_TrazaMarkdown con el idioma
    # "en"; las españolas, las de siempre (sin argumento), siguen en README.md,
    # en la hoja Teoria (sección 34) y en la especificación de la sección 22.
    # Cada generador frente a su bloque, las dos tablas de la ISA con las
    # mismas filas y Comprobar-Docs.ps1, que no necesita Excel
    function BloqueEF14([string]$archivo, [string]$marca) {
        $md = [IO.File]::ReadAllText("$RaizProyecto\$archivo", [Text.UTF8Encoding]::new($false)) -replace "
", "`n"
        $ini = "<!-- $($marca):INICIO -->"; $fin = "<!-- $($marca):FIN -->"
        $a = $md.IndexOf($ini); $b = $md.IndexOf($fin)
        if ($a -lt 0 -or $b -lt $a) { return "sin marcadores $marca" }
        return $md.Substring($a + $ini.Length, $b - $a - $ini.Length).Trim()
    }
    function LimpioEF14([string]$t) { return ($t -replace "`r", '').Trim() }
    $isaEnEF14 = LimpioEF14 ([string]$xl.Run('Doc_IsaMarkdown', 'en'))
    $isaEsEF14 = LimpioEF14 ([string]$xl.Run('Doc_IsaMarkdown'))
    $ctlEnEF14 = LimpioEF14 ([string]$xl.Run('Doc_ControlMarkdown', 'en'))
    $ctlEsEF14 = LimpioEF14 ([string]$xl.Run('Doc_ControlMarkdown'))
    $filasIsaEF14 = 2 + @($xl.Run('IsaListaOpcodes')).Count
    Comprobar 'EF-14 · ISA en inglés = README_EN.md' ("{0} | {1} filas" -f ($isaEnEF14 -ceq (BloqueEF14 'README_EN.md' 'ISA')), @($isaEnEF14.Split("`n")).Count) ("True | {0} filas" -f $filasIsaEF14)
    Comprobar 'EF-14 · micro-palabra en inglés = README_EN.md' ("{0} | {1}" -f ($ctlEnEF14 -ceq (BloqueEF14 'README_EN.md' 'MICROPALABRA')), $ctlEnEF14.Split("`n")[0]) 'True | | Bit | Signal | Meaning | Active level |'
    # la traza ejecuta el ejemplo 1 hasta HLT, como Exportar-Doc
    $trzEnEF14 = LimpioEF14 ([string]$xl.Run('Doc_TrazaMarkdown', '1. Multiplicación por sumas sucesivas', 100, 'en'))
    $trzEsEF14 = LimpioEF14 ([string]$xl.Run('Doc_TrazaMarkdown', '1. Multiplicación por sumas sucesivas', 100))
    Comprobar 'EF-14 · traza en inglés = README_EN.md' ("{0} | {1}" -f ($trzEnEF14 -ceq (BloqueEF14 'README_EN.md' 'TRAZA')), $trzEnEF14.Split("`n")[-1]) 'True | Total: 36 instructions, 470 clock cycles.'
    Comprobar 'EF-14 · las tablas en español siguen en README.md' ("ISA {0} | traza {1} | micro-palabra {2}" -f ($isaEsEF14 -ceq (BloqueEF14 'README.md' 'ISA')), ($trzEsEF14 -ceq (BloqueEF14 'README.md' 'TRAZA')), ($ctlEsEF14 -ceq (BloqueEF14 'README.md' 'MICROPALABRA'))) 'ISA True | traza True | micro-palabra True'
    Comprobar 'EF-14 · «es» es el idioma por defecto' ("ISA {0} | micro-palabra {1}" -f ((LimpioEF14 ([string]$xl.Run('Doc_IsaMarkdown', 'es'))) -ceq $isaEsEF14), ((LimpioEF14 ([string]$xl.Run('Doc_ControlMarkdown', 'es'))) -ceq $ctlEsEF14)) 'ISA True | micro-palabra True'
    # las columnas que no se traducen (opcode, instrucción, bytes y flags),
    # iguales fila a fila en los dos idiomas
    function FijasEF14([string]$t) { return (@($t.Split("`n") | Select-Object -Skip 2 | ForEach-Object { $c = $_.Split('|'); ($c[1], $c[2], $c[3], $c[5]) -join '|' }) -join "`n") }
    Comprobar 'EF-14 · ISA: mismas filas en los dos idiomas' ("{0}" -f ((FijasEF14 $isaEnEF14) -ceq (FijasEF14 $isaEsEF14))) 'True'
    # la paridad de los documentos, sin Excel (también la corre el workflow)
    $docsEF14 = @(& powershell -NoProfile -ExecutionPolicy Bypass -File "$RaizProyecto\build\Comprobar-Docs.ps1" 2>&1)
    Comprobar 'EF-14 · Comprobar-Docs.ps1' ("salida {0} | {1}" -f $LASTEXITCODE, ($docsEF14 | Where-Object { "$_" -like 'RESUMEN*' })) 'salida 0 | RESUMEN: * correctas, 0 fallos'

    Seccion "50. Vista Demo: palabra de control y log (#145)"
    # La vista Demo divide la ventana en dos paneles que comparten las filas:
    # VISTA_DEMO_UC (la Unidad de Control: reloj, Sequencer, palabra de
    # control y los botones STEP, STEP INSTR y Vista CPU) y VISTA_DEMO_LOG
    # (las 18 últimas líneas del log). El zoom de lectura, con el área útil
    # de 1360×768 de T49 (1004 × 446 pt): los dos anchos juntos lo limitan.
    # Luego, la vista con la ventana de esta instancia, STEP a STEP desde el
    # botón de la vista y «Seguir la acción», que en la Demo no mueve nada
    $ucEF145 = $ws.Range('VISTA_DEMO_UC'); $logEF145 = $ws.Range('VISTA_DEMO_LOG')
    function ZoomEF145([double]$ancho, [double]$alto) { [Math]::Floor([Math]::Max([double]25, [Math]::Min([double]400, [Math]::Min(100 * 0.97 * $ancho / ([double]$ucEF145.Width + [double]$logEF145.Width), 100 * 0.97 * $alto / [double]$ucEF145.Height)))) }
    # (Application.Intersect no se deja llamar por COM con dos argumentos)
    function CeldaEnEF145($c, $r) { return ($c.Row -ge $r.Row) -and ($c.Row -lt $r.Row + $r.Rows.Count) -and ($c.Column -ge $r.Column) -and ($c.Column -lt $r.Column + $r.Columns.Count) }
    function DentroEF145($sh, $r) { return (CeldaEnEF145 $sh.TopLeftCell $r) -and (CeldaEnEF145 $sh.BottomRightCell $r) }
    $zoomEF145 = ZoomEF145 1004 446
    Comprobar 'EF-145 · paneles y zoom en 1360×768' ("UC {0:N0} x {1:N0} pt | log {2:N0} pt | zoom {3} % | palabra de control {4:N1} pt | log {5:N1} pt" -f $ucEF145.Width, $ucEF145.Height, $logEF145.Width, $zoomEF145, ($ws.Shapes.Item('CW_HEX').TextFrame2.TextRange.Font.Size * $zoomEF145 / 100), ($logEF145.Cells(3, 1).Font.Size * $zoomEF145 / 100)) 'UC 384 x 331 pt | log 408 pt | zoom 122 % | palabra de control 7.9 pt | log 10.4 pt'
    $enUcEF145 = @('CAJA_RELOJ', 'VAL_RELOJ', 'CAJA_SEC', 'PANEL_CW', 'CW_HEX', 'CW_VERT', 'CW_En_PC', 'CW_Ld_LCD', 'BTN_DEMO_STEP', 'BTN_DEMO_INSTR', 'BTN_DEMO_CPU' | Where-Object { DentroEF145 $ws.Shapes.Item($_) $ucEF145 }).Count
    # las 18 líneas del log del mapa (fórmulas sobre la columna S de la hoja
    # Log), en las filas 3 a 20 del panel y a todo su ancho (17 columnas)
    $logEnEF145 = '{0} líneas | {1} columnas' -f @(3..20 | Where-Object { [string]$logEF145.Cells($_, 1).Formula -like '*INDEX(Log!$S:$S*' -and $logEF145.Cells($_, 1).MergeArea.Columns.Count -eq $logEF145.Columns.Count }).Count, $logEF145.Columns.Count
    $accionesEF145 = ('BTN_DEMO_STEP', 'BTN_DEMO_INSTR', 'BTN_DEMO_CPU', 'BTN_VISTA_DEMO' | ForEach-Object { ($ws.Shapes.Item($_).OnAction -replace '^.*!', '').Trim("'") }) -join ' '
    Comprobar 'EF-145 · qué muestra cada panel' ("UC {0} de 11 formas | log {1} | {2}" -f $enUcEF145, $logEnEF145, $accionesEF145) 'UC 11 de 11 formas | log 18 líneas | 17 columnas | Btn_Step Btn_StepInstr Btn_VistaCPU Btn_VistaDemo'
    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    $uwEF145 = [double]$xl.ActiveWindow.UsableWidth; $uhEF145 = [double]$xl.ActiveWindow.UsableHeight
    [void]$xl.Run('Btn_VistaDemo')
    $demoEF145 = "dividida si | zoom {0} | fila {1} | paneles 2 | columna {2} | columna {3}" -f (ZoomEF145 $uwEF145 $uhEF145), $ucEF145.Row, $ucEF145.Column, $logEF145.Column
    Comprobar 'EF-145 · Btn_VistaDemo' ([string]$xl.Run('Test_VistaVentana')) $demoEF145
    # STEP con la macro del botón de la vista: el reloj («T n»), la línea de
    # arriba del log («[000n]»), la última fila de la hoja Log y la palabra
    # de control (CW_HEX frente a la columna T) son del mismo micropaso
    $lgEF145 = $wb.Worksheets.Item('Log')
    $pasoEF145 = ($ws.Shapes.Item('BTN_DEMO_STEP').OnAction -replace '^.*!', '').Trim("'")
    $igualesEF145 = 0; $ultimoEF145 = ''
    for ($k = 1; $k -le 12; $k++) {
        [void]$xl.Run($pasoEF145)
        $relojK = [string]$ws.Shapes.Item('VAL_RELOJ').TextFrame2.TextRange.Text
        $cwK = [string]$ws.Shapes.Item('CW_HEX').TextFrame2.TextRange.Text
        $arribaK = [string]$logEF145.Cells(3, 1).Text
        $nK = [int]$lgEF145.Cells($lgEF145.Rows.Count, 1).End(-4162).Value2
        $hexK = [string]$lgEF145.Cells($nK + 1, 20).Text
        if ($relojK -eq "T $k" -and $nK -eq $k -and $arribaK.StartsWith(('[{0:0000}]' -f $k)) -and $cwK.StartsWith("H $hexK ")) { $igualesEF145++ }
        $ultimoEF145 = "{0} | {1} | {2}" -f $relojK, ($arribaK.Substring(0, [Math]::Min(26, $arribaK.Length)).TrimEnd() -replace '[\[\]]', ''), ($cwK -split ' ')[1]
    }
    Comprobar 'EF-145 · STEP: reloj, log y palabra de control a la par' ("{0} de 12 | {1} | paneles quietos {2}" -f $igualesEF145, $ultimoEF145, ([string]$xl.Run('Test_VistaVentana') -eq $demoEF145)) '12 de 12 | T 12 | 0012 EXECUTE E1  MOV no | 0x00000000 | paneles quietos True'
    # con «Seguir la acción» encendido (el valor del control se fija con la
    # ventana restaurada, T36), STEP INSTR no desplaza los paneles
    $xl.WindowState = -4143; $ws.Shapes.Item('CTL_SEGUIR').ControlFormat.Value = 1; $xl.WindowState = -4140
    [void]$xl.Run(($ws.Shapes.Item('BTN_DEMO_INSTR').OnAction -replace '^.*!', '').Trim("'"))
    $trasInstrEF145 = [string]$xl.Run('Test_VistaVentana')
    $xl.WindowState = -4143; $ws.Shapes.Item('CTL_SEGUIR').ControlFormat.Value = -4146; $xl.WindowState = -4140
    Comprobar 'EF-145 · Seguir la acción no mueve la Demo' ("{0} | {1}" -f ($trasInstrEF145 -eq $demoEF145), [string]$ws.Shapes.Item('VAL_RELOJ').TextFrame2.TextRange.Text) 'True | T *'
    # Vista CPU (el botón de la Demo) quita la división y encuadra la CPU
    $cpuEF145 = $ws.Range('VISTA_CPU')
    [void]$xl.Run(($ws.Shapes.Item('BTN_DEMO_CPU').OnAction -replace '^.*!', '').Trim("'"))
    $zCpuEF145 = [Math]::Floor([Math]::Max([double]25, [Math]::Min([double]400, [Math]::Min(100 * 0.97 * $uwEF145 / [double]$cpuEF145.Width, 100 * 0.97 * $uhEF145 / [double]$cpuEF145.Height))))
    Comprobar 'EF-145 · Vista CPU vuelve a una sola vista' ([string]$xl.Run('Test_VistaVentana')) ("dividida no | zoom {0} | fila {1} | paneles 1 | columna {2}" -f $zCpuEF145, $cpuEF145.Row, $cpuEF145.Column)
    $xl.ActiveWindow.Zoom = 50; $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1

    Seccion "51. Editor CRUD del catálogo (EF-19)"
    # El ciclo completo del panel del disco con las macros de sus botones,
    # como un clic: New con y sin cambios, guardar un programa propio y
    # reemplazarlo, editar un ejemplo del libro, Delete con Cancel y Confirm,
    # cerrar y reabrir, Restore examples (texto, bytes y orden) y Assemble &
    # Run con y sin error. La pregunta vive en la hoja (CATALOGO_PREGUNTA,
    # Confirm y Cancel), sin diálogos. Al final el catálogo es el de fábrica
    $swpC51 = $wb.Worksheets.Item('_Swap'); $ramC51 = $wb.Worksheets.Item('_RAM'); $cpuC51 = $wb.Worksheets.Item('_CPU')
    $ej1C51 = '1. Multiplicación por sumas sucesivas'; $ej2C51 = '2. c = a + b (diapositiva C++ y ASM)'; $ej3C51 = '3. Mayor de dos números (CMP + JC)'
    $propioC51 = 'Prueba EF-19'
    function AvisoC51 { [string]$ws.Range('CATALOGO_AVISO').Text }
    function PreguntaC51 { [string]$xl.Run('Test_CatalogoPregunta') }
    function PulsarC51([string]$boton) { [void]$xl.Run(($ws.Shapes.Item($boton).OnAction -replace '^.*!', '').Trim("'")) }
    function EditorC51([string[]]$lineas) { $ws.Range('EDITOR_COD').ClearContents(); for ($k = 0; $k -lt $lineas.Count; $k++) { Set-Valor ($ws.Range('EDITOR_COD').Cells($k + 1, 1)) $lineas[$k] } }
    function LineasC51 { @(1..40 | ForEach-Object { [string]$ws.Range('EDITOR_COD').Cells($_, 1).Text } | Where-Object { $_.Trim() -ne '' }).Count }
    function ListaC51 { @(([string]$xl.Run('CatalogoListar')).Split('|')) }
    function FuenteC51([string]$p) { [string]$xl.Run('CatalogoFuente', $p) }
    function BytesC51([string]$p) { [void]$xl.Run('CatalogoCargar', $p); (($swpC51.Range('A1:A512').Value2 | ForEach-Object { [int]$_ }) -join ',') }
    function FotoC51 { "{0}|{1}|{2}" -f (($ramC51.Range('A1:A256').Value2 | ForEach-Object { [int]$_ }) -join ','), (($swpC51.Range('A1:A512').Value2 | ForEach-Object { [int]$_ }) -join ','), $cpuC51.Range('B18').Value2 }
    function ReabrirC51 {
        $script:wb.Close($false)
        $script:wb = $xl.Workbooks.Open($Libro)
        $script:ws = $script:wb.Worksheets.Item('Simulador')
        $script:swpC51 = $script:wb.Worksheets.Item('_Swap'); $script:ramC51 = $script:wb.Worksheets.Item('_RAM'); $script:cpuC51 = $script:wb.Worksheets.Item('_CPU')
    }
    # la fábrica, en un libro sin estrenar: lista, texto y bytes de cada ejemplo
    $fabricaC51 = ListaC51
    $fuentesC51 = @{}; $bytesC51 = @{}
    foreach ($pC51 in $fabricaC51) { $fuentesC51[$pC51] = FuenteC51 $pC51; $bytesC51[$pC51] = BytesC51 $pC51 }
    $botonesC51 = 'BTN_CAT_NUEVO', 'BTN_CAT_ABRIR', 'BTN_CAT_BORRAR', 'BTN_CAT_VERIFICAR', 'BTN_CAT_CARGAR', 'BTN_CAT_EJECUTAR', 'BTN_CAT_GUARDAR', 'BTN_CAT_RESTAURAR', 'BTN_CAT_CONFIRMAR', 'BTN_CAT_CANCELAR'
    $accionesC51 = ($botonesC51 | ForEach-Object { "{0}={1}" -f $ws.Shapes.Item($_).TextFrame2.TextRange.Text, ($ws.Shapes.Item($_).OnAction -replace '^.*!', '').Trim("'") }) -join ' '
    Comprobar 'EF-19 · botones del panel' ("{0} | {1} ejemplos | {2}" -f $accionesC51, $fabricaC51.Count, ((PreguntaC51) -replace ' \| cambios \d$', '')) 'New=Btn_CatNuevo Open=Btn_CatAbrir Delete=Btn_CatBorrar Verify=Btn_CatVerificar Load=Btn_CatCargar Assemble & Run=Btn_CatEnsamblarCorrer Save=Btn_CatGuardar Restore examples=Btn_CatRestaurar Confirm=Btn_CatConfirmar Cancel=Btn_CatCancelar | 11 ejemplos | pendiente | pregunta  | botones ocultos'
    # New sin cambios: Open pone el nombre en Save as; New vacía editor y nombre
    [void]$xl.Run('CatalogoAbrir', $ej3C51)
    $abiertoC51 = "{0} | {1} líneas" -f $ws.Range('CATALOGO_NOMBRE').Text, (LineasC51)
    PulsarC51 'BTN_CAT_NUEVO'
    Comprobar 'EF-19 · New sin cambios: vacía' ("{0} || {1} | {2} líneas | nombre «{3}» | {4}" -f $abiertoC51, (AvisoC51), (LineasC51), $ws.Range('CATALOGO_NOMBRE').Text, (PreguntaC51)) ('{0} | * líneas || OK editor vacío: escribe el programa, ponle nombre en Save as y pulsa Save | 0 líneas | nombre «» | pendiente | pregunta  | botones ocultos | cambios 0' -f $ej3C51)
    # New con cambios: el primer clic avisa y no pierde nada; Cancel los
    # conserva; el segundo clic seguido los descarta
    EditorC51 @('MOV AX, 1', 'HLT')
    PulsarC51 'BTN_CAT_NUEVO'
    $avisoNuevoC51 = "{0} | {1} líneas | {2}" -f (AvisoC51), (LineasC51), (PreguntaC51)
    PulsarC51 'BTN_CAT_CANCELAR'
    Comprobar 'EF-19 · New con cambios: avisa; Cancel' ("{0} || {1} | {2} líneas | {3}" -f $avisoNuevoC51, (AvisoC51), (LineasC51), (PreguntaC51)) 'ASK el editor tiene cambios sin guardar: New otra vez (o Confirm) los descarta; Cancel los conserva | 2 líneas | pendiente NUEVO | pregunta ¿Descartar los cambios del editor? | botones visibles | cambios 1 || OK cancelado: el editor conserva sus cambios | 2 líneas | pendiente | pregunta  | botones ocultos | cambios 1'
    PulsarC51 'BTN_CAT_NUEVO'
    $primeroC51 = "{0} líneas" -f (LineasC51)
    PulsarC51 'BTN_CAT_NUEVO'
    Comprobar 'EF-19 · New: el segundo clic descarta' ("{0} || {1} | {2} líneas | {3}" -f $primeroC51, (AvisoC51), (LineasC51), (PreguntaC51)) '2 líneas || OK editor vacío* | 0 líneas | pendiente | pregunta  | botones ocultos | cambios 0'
    # un programa propio nuevo con Save, y después reemplazado: Save
    # pregunta; Cancel no lo toca y Confirm lo reemplaza
    EditorC51 @('MOV AX, 5', 'MOV BX, 7', 'ADD AX, BX', 'STORE [80h], AX', 'HLT')
    Set-Valor $ws.Range('CATALOGO_NOMBRE') $propioC51
    PulsarC51 'BTN_CAT_GUARDAR'
    Comprobar 'EF-19 · Save: programa propio nuevo' ("{0} | {1} | {2}" -f (AvisoC51), (([string]$xl.Run('Test_CatalogoPanel')) -match ('\d+ {0} 5 user' -f $propioC51)), (PreguntaC51)) ('OK {0} guardado en el catálogo: 5 líneas | True | pendiente | pregunta  | botones ocultos | cambios 0' -f $propioC51)
    EditorC51 @('MOV AX, 5', 'MOV BX, 7', 'ADD AX, BX', 'ADD AX, BX', 'STORE [80h], AX', 'HLT')
    PulsarC51 'BTN_CAT_GUARDAR'
    $preguntaC51 = "{0} | {1}" -f (AvisoC51), (PreguntaC51)
    PulsarC51 'BTN_CAT_CANCELAR'
    Comprobar 'EF-19 · Save sobre un nombre: pregunta; Cancel' ("{0} || {1} | {2} líneas guardadas" -f $preguntaC51, (AvisoC51), @((FuenteC51 $propioC51) -split "`n").Count) ('ASK {0} ya existe: Confirm lo reemplaza con el editor; Cancel lo deja como estaba | pendiente GUARDAR {0} | pregunta ¿Reemplazar "{0}" con el editor? | botones visibles | cambios 1 || OK cancelado: {0} no ha cambiado | 5 líneas guardadas' -f $propioC51)
    PulsarC51 'BTN_CAT_GUARDAR'
    PulsarC51 'BTN_CAT_CONFIRMAR'
    Comprobar 'EF-19 · Save y Confirm: reemplazado' ("{0} | {1} líneas guardadas | {2}" -f (AvisoC51), @((FuenteC51 $propioC51) -split "`n").Count, (PreguntaC51)) ('OK {0} guardado en el catálogo: 6 líneas | 6 líneas guardadas | pendiente | pregunta  | botones ocultos | cambios 0' -f $propioC51)
    # editar un ejemplo del libro: Open, cambiar NUM1 (5 -> 6) y Save con su
    # nombre; la lista lo marca como «edited» y el título lo cuenta
    [void]$xl.Run('CatalogoAbrir', $ej1C51)
    Set-Valor ($ws.Range('EDITOR_COD').Cells(18, 1)) 'NUM1:   DB 6'
    PulsarC51 'BTN_CAT_GUARDAR'
    $askEjC51 = AvisoC51
    PulsarC51 'BTN_CAT_CONFIRMAR'
    Comprobar 'EF-19 · editar un ejemplo del libro' ("{0} || {1} | {2} | {3}" -f $askEjC51, (AvisoC51), ([string]$xl.Run('Test_CatalogoPanel') -replace ' \| 2 .*$', ''), $ws.Range('CATALOGO_TITULO').Text) ('ASK {0} ya existe* || OK {0} guardado en el catálogo: 20 líneas (ejemplo modificado: Restore examples devuelve el original) | 1 {0} 20 edited | Program catalog · 12 programs (11 examples, 1 edited, 1 yours)' -f $ej1C51)
    Comprobar 'EF-19 · el ejemplo editado se ejecuta' ("{0} | {1} | PROD = {2}" -f $xl.Run('CatalogoCargar', $ej1C51), ([string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''), $xl.Run('Test_MemV', 0x82)) 'OK * bytes cargados en las páginas virtuales: STEP o RUN | HALT | PROD = 18'
    # Delete de un ejemplo: pregunta en la hoja; Cancel, y otro botón, lo
    # dejan; Confirm lo quita y elige el primero
    Set-Valor $ws.Range('EJEMPLO_SEL') $ej2C51
    PulsarC51 'BTN_CAT_BORRAR'
    $borrarC51 = "{0} | {1}" -f (AvisoC51), (PreguntaC51)
    PulsarC51 'BTN_CAT_CANCELAR'
    $cancelC51 = "{0} | sigue {1}" -f (AvisoC51), ((ListaC51) -contains $ej2C51)
    PulsarC51 'BTN_CAT_BORRAR'
    PulsarC51 'BTN_CAT_VERIFICAR'
    Comprobar 'EF-19 · Delete: pregunta; Cancel u otro botón' ("{0} || {1} || {2} | sigue {3}" -f $borrarC51, $cancelC51, ((PreguntaC51) -replace ' \| cambios \d$', ''), ((ListaC51) -contains $ej2C51)) ('ASK ¿borrar {0}? Confirm lo quita del catálogo; Cancel lo deja (es un ejemplo: Restore examples lo devuelve) | pendiente BORRAR {0} | pregunta ¿Borrar "{0}"? | botones visibles | cambios 0 || OK cancelado: {0} sigue en el catálogo | sigue True || pendiente | pregunta  | botones ocultos | sigue True' -f $ej2C51)
    PulsarC51 'BTN_CAT_BORRAR'
    PulsarC51 'BTN_CAT_CONFIRMAR'
    Comprobar 'EF-19 · Delete y Confirm: borrado' ("{0} | {1} programas | sigue {2} | elegido {3} | {4}" -f (AvisoC51), (ListaC51).Count, ((ListaC51) -contains $ej2C51), $ws.Range('EJEMPLO_SEL').Text, ((PreguntaC51) -replace ' \| cambios \d$', '')) ('OK {0} borrado del catálogo | 11 programas | sigue False | elegido {1} | pendiente | pregunta  | botones ocultos' -f $ej2C51, $ej1C51)
    # cerrar sin guardar y reabrir: el programa propio, el ejemplo editado y
    # el borrado siguen así (cada acción guarda el libro)
    ReabrirC51
    Comprobar 'EF-19 · tras cerrar y reabrir' ("{0} programas | {1} sin borrar | propio {2} líneas | NUM1 = {3} | {4}" -f (ListaC51).Count, ((ListaC51) -contains $ej2C51), @((FuenteC51 $propioC51) -split "`n").Count, ((FuenteC51 $ej1C51) -match 'NUM1:   DB 6'), ((PreguntaC51) -replace ' \| cambios \d$', '')) '11 programas | False sin borrar | propio 6 líneas | NUM1 = True | pendiente | pregunta  | botones ocultos'
    Comprobar 'EF-19 · al reabrir tras Delete queda el aviso final' (AvisoC51) ('OK {0} borrado del catálogo' -f $ej2C51)
    # Restore examples: pregunta; Cancel no cambia nada; Confirm devuelve los
    # 11 de fábrica (texto y orden) y deja el programa propio detrás
    PulsarC51 'BTN_CAT_RESTAURAR'
    $restC51 = "{0} | {1}" -f (AvisoC51), (PreguntaC51)
    PulsarC51 'BTN_CAT_CANCELAR'
    Comprobar 'EF-19 · Restore: pregunta; Cancel' ("{0} || {1} | {2} programas" -f $restC51, (AvisoC51), (ListaC51).Count) 'ASK 2 ejemplos cambiados o borrados vuelven a su versión original; tus programas se quedan. Confirm o Cancel | pendiente RESTAURAR | pregunta ¿Restaurar los 11 ejemplos originales? | botones visibles | cambios * || OK cancelado: el catálogo no ha cambiado | 11 programas'
    PulsarC51 'BTN_CAT_RESTAURAR'
    PulsarC51 'BTN_CAT_CONFIRMAR'
    $listaRestC51 = ListaC51
    $igualesC51 = @($fabricaC51 | Where-Object { (FuenteC51 $_) -ceq $fuentesC51[$_] }).Count
    Comprobar 'EF-19 · Restore y Confirm: los de fábrica' ("{0} | orden {1} | texto {2} de 11 | propio {3} líneas | {4}" -f (AvisoC51), (($listaRestC51 -join '|') -ceq ((@($fabricaC51) + $propioC51) -join '|')), $igualesC51, @((FuenteC51 $propioC51) -split "`n").Count, $ws.Range('CATALOGO_TITULO').Text) 'OK 11 ejemplos restaurados (2 habían cambiado); tus 1 programas se quedan | orden True | texto 11 de 11 | propio 6 líneas | Program catalog · 12 programs (11 examples, 1 yours)'
    PulsarC51 'BTN_CAT_RESTAURAR'
    Comprobar 'EF-19 · Restore sin nada que restaurar' ("{0} | {1}" -f (AvisoC51), ((PreguntaC51) -replace ' \| cambios \d$', '')) 'OK 11 ejemplos ya están como en el libro original: nada que restaurar | pendiente | pregunta  | botones ocultos'
    # tras reabrir, los bytes que carga cada ejemplo restaurado son los de un
    # libro sin estrenar
    ReabrirC51
    Comprobar 'EF-19 · al reabrir tras Restore queda el aviso final' (AvisoC51) 'OK 11 ejemplos restaurados (2 habían cambiado); tus 1 programas se quedan'
    $bytesIgualesC51 = @($fabricaC51 | Where-Object { (BytesC51 $_) -ceq $bytesC51[$_] }).Count
    Comprobar 'EF-19 · Restore: bytes de fábrica tras reabrir' ("{0} de {1} ejemplos con sus bytes | {2} programas" -f $bytesIgualesC51, $fabricaC51.Count, (ListaC51).Count) '11 de 11 ejemplos con sus bytes | 12 programas'
    # Assemble & Run: un clic ensambla el editor, lo carga y corre hasta HLT
    # (sin animación, velocidad 10, como T36)
    $velocidadC51 = $cpuC51.Range('B23').Value2; $animabaC51 = $cpuC51.Range('B24').Value2
    Set-Valor $cpuC51.Range('B24') $false
    Set-Valor $cpuC51.Range('B23') 10
    PulsarC51 'BTN_CAT_NUEVO'; if ((LineasC51) -gt 0) { PulsarC51 'BTN_CAT_NUEVO' }
    EditorC51 @('MOV AX, 5', 'MOV BX, 7', 'ADD AX, BX', 'STORE [80h], AX', 'HLT')
    PulsarC51 'BTN_CAT_EJECUTAR'
    Comprobar 'EF-19 · Assemble & Run hasta HLT' ("{0} | HALT {1} | corriendo {2} | M[80h] = {3}" -f (AvisoC51), $cpuC51.Range('B20').Value2, $cpuC51.Range('B21').Value2, $xl.Run('Test_MemV', 0x80)) 'OK * bytes ensamblados desde el editor y cargados: RUN | HALT 1 | corriendo 0 | M?80h? = 12'
    # con un error de ensamblado no carga nada (RAM, swap y ciclos igual), no
    # corre y marca la línea
    EditorC51 @('MOV AX, 1', 'MOV BX, 2', 'MULT AX, BX', 'HLT')
    $antesC51 = FotoC51
    PulsarC51 'BTN_CAT_EJECUTAR'
    Comprobar 'EF-19 · Assemble & Run con un error' ("{0} | nada cambia {1} | línea 3 marcada {2} | corriendo {3}" -f (AvisoC51), ((FotoC51) -eq $antesC51), ($ws.Range('EDITOR_COD').Cells(3, 1).Interior.Color -eq 13551615), $cpuC51.Range('B21').Value2) 'ERR linea 3: * | nada cambia True | línea 3 marcada True | corriendo 0'
    # apagado, Assemble & Run no hace nada y lo dice
    [void]$xl.Run('Btn_Power')
    EditorC51 @('MOV AX, 1', 'HLT')
    PulsarC51 'BTN_CAT_EJECUTAR'
    $apagadoC51 = [string]$ws.Range('ESTADO').Text
    [void]$xl.Run('Btn_Power')
    Comprobar 'EF-19 · Assemble & Run apagado' ("{0} | encendido {1}" -f $apagadoC51, $xl.Run('SimEncendido')) 'Simulador apagado: Assemble & Run no hace nada. Pulsa Power para encenderlo. | encendido True'
    Set-Valor $cpuC51.Range('B23') $velocidadC51
    $cpuC51.Range('B24').Value2 = [bool]$animabaC51
    # limpieza: sin el programa propio, el catálogo es el de fábrica, y el
    # libro queda guardado con el ejemplo 1 en el editor y elegido
    [void]$xl.Run('CatalogoAbrir', $ej1C51)
    Set-Valor $ws.Range('EJEMPLO_SEL') $propioC51
    PulsarC51 'BTN_CAT_BORRAR'
    PulsarC51 'BTN_CAT_CONFIRMAR'
    Comprobar 'EF-19 · limpieza: catálogo de fábrica' ("{0} | {1} | {2}" -f ((ListaC51) -join '|' -ceq ($fabricaC51 -join '|')), ($xl.Run('CatalogoRestaurar') -replace ':.*$', ''), $ws.Range('CATALOGO_TITULO').Text) 'True | OK 11 ejemplos ya están como en el libro original | Program catalog · 11 programs (11 examples, 0 yours)'


    Seccion "52. Direccionamiento indirecto por BX (EF-22)"
    # LOAD reg, [BX] (C0h-C3h) y STORE [BX], reg (C8h-CBh), de 1 byte, con la
    # dirección = BX y A8 = 0: la ISA, el ensamblador y el desensamblador; el
    # microprograma con MAR <- BX por su camino de direcciones (En_BX y
    # Ld_MAR), su ruta en el mapa y su buffer tri-estado (BXA); el fallo de
    # página y la caché, igual que con un acceso directo; el ejemplo 4 contra
    # su resultado calculado a mano, y las reglas de los buses. Sin animación
    # («Animar datos» se restaura al final)
    $cpuI52 = $wb.Worksheets.Item('_CPU'); $microI52 = $wb.Worksheets.Item('_Micro')
    $animabaI52 = $cpuI52.Range('B24').Value2
    Set-Valor $cpuI52.Range('B24') $false
    # «[BX]» se compara como «BX» entre comillas latinas: -like toma los
    # corchetes como una clase de caracteres
    function SinCorchetesI52([string]$s) { $s.Replace('[', '«').Replace(']', '»') }
    function FlagsI52 { 'ZF={0} CF={1} SF={2} OF={3}' -f $cpuI52.Range('B11').Value2, $cpuI52.Range('B12').Value2, $cpuI52.Range('B13').Value2, $cpuI52.Range('B14').Value2 }
    # la ISA: los 8 opcodes, su modo (ES/EN) y su formato; C4h-C7h y CCh-CFh,
    # los de A8 = 1, quedan libres
    $textosI52 = (@(0xC0..0xC3) + @(0xC8..0xCB) | ForEach-Object { '{0:X2} {1}' -f $_, (SinCorchetesI52 ([string]$xl.Run('Test_Texto', $_, 0))) }) -join ' | '
    Comprobar 'I52 · ISA: los 8 opcodes' $textosI52 'C0 LOAD AX, «BX» | C1 LOAD BX, «BX» | C2 LOAD CX, «BX» | C3 LOAD DX, «BX» | C8 STORE «BX», AX | C9 STORE «BX», BX | CA STORE «BX», CX | CB STORE «BX», DX'
    Comprobar 'I52 · ISA: modo, formato y libres' ("{0} | {1} | {2} | {3} | {4} | {5} opcodes" -f $xl.Run('IsaModo', 0xC0), $xl.Run('IsaModo', 0xC8, 'en'), (SinCorchetesI52 ([string]$xl.Run('IsaFormato', 0xC9))), $xl.Run('Test_Texto', 0xC4, 0), $xl.Run('Test_Texto', 0xCC, 0), @($xl.Run('IsaListaOpcodes')).Count) 'indirecto por registro (BX), A8 = 0 | register indirect (BX), A8 = 0 | STORE «BX», BX | DB C4h | DB CCh | 165 opcodes'
    # el ensamblador: [BX] (con espacios o en minúsculas), el alias MOV y 1
    # byte por instrucción; [CX] y un inmediato son errores
    $ensI52 = ([string]$xl.Run('Test_Programa', 'LOAD AX, [BX]|MOV CX, [ BX ]|STORE [BX], DX|mov [bx], ax|HLT', 0)) -replace ' \|.*$', ''
    $bytesI52 = (1..5 | ForEach-Object { [string]$xl.Run('Test_Editor', $_) }) -join ' / '
    Comprobar 'I52 · ensamblador: [BX], MOV y 1 byte' ("{0} | {1}" -f $ensI52, $bytesI52) 'OK | 000 | C0 / 001 | C2 / 002 | CB / 003 | C8 / 004 | 00'
    $errI52 = '{0} | {1}' -f $xl.Run('Test_Programa', 'LOAD AX, [CX]|HLT', 0), $xl.Run('Test_Programa', 'STORE [BX], 5|HLT', 0)
    Comprobar 'I52 · ensamblador: solo BX es base' (SinCorchetesI52 $errI52) 'ERR linea 1: Solo BX sirve para el direccionamiento indirecto: usa «BX» en lugar de «CX» | ERR linea 1: Combinación no soportada: STORE «BX», inmediato'
    # LOAD AX, [BX] paso a paso, tras MOV BX, 90h (13 micro-operaciones):
    # F1-F5 y D1 (1 byte: sin D2-D6), E1 MAR <- BX, E2 lectura y S1 AX <- MDR
    [void]$xl.Run('Test_Programa', 'MOV BX, 90h|LOAD AX, [BX]|HLT|ORG 90h|DB 7', 0)
    [void]$xl.Run('Test_TriPasos', 13)
    $previoI52 = [string]$xl.Run('Test_TriPasos', 6)
    $e1I52 = [string]$xl.Run('Test_TriPasos', 1)
    $palabraI52 = [string]$xl.Run('ControlPalabra')
    $mapaI52 = '{0} | ruta {1} | {2} | V {3}' -f $xl.Run('Test_TriMapa'), ($ws.Shapes.Item('E_BX_MAR').Line.ForeColor.RGB -eq 3243501), $xl.Run('ControlActivas', $palabraI52), $xl.Run('ControlCodificar', $palabraI52)
    $restoI52 = [string]$xl.Run('Test_TriPasos', 2)
    $microTxtI52 = (2..10 | ForEach-Object { '{0} {1}' -f $microI52.Cells($_, 2).Text, (SinCorchetesI52 $microI52.Cells($_, 3).Text) }) -join ' | '
    Comprobar 'I52 · microprograma de LOAD AX, [BX]' ("{0} | {1} | {2}" -f ($microTxtI52 -replace '^F1 .* \| (E1 )', '$1'), ($previoI52 -replace ' \| F2 .*$', ''), ($previoI52 -replace '^.* \| (D1 )', '$1')) 'E1 MAR ← BX | E2 MDR ← M«MAR» | S1 AX ← MDR | F1 DIRI: PCA 002 > MAR | D1 --'
    Comprobar 'I52 · E1: MAR <- BX por su camino' ("{0} | {1}" -f $e1I52, $mapaI52) 'E1 DIRI: BXA 090 > MAR | BXA=090 En · MAR=Ld | Z 23 | ruta True | Ld_MAR En_BX | V 0110000100000000'
    Comprobar 'I52 · E2 y S1: lectura y AX' ("{0} | {1}" -f $restoI52, $xl.Run('Test_Regs')) 'E2 VA: MARX 090 > MMU_VA; PA: MMU_PA * > CACHE_A+RAM_A; DAT: RAM_D 07 > MDRX; CTL: CU MEM_R | S1 INT: MDR 07 > AX | AX=7 BX=144 CX=0 DX=0'
    # STORE [BX], CX tras MOV BX, 91h y MOV CX, 42 (13 + 13 micro-operaciones)
    [void]$xl.Run('Test_Programa', 'MOV BX, 91h|MOV CX, 42|STORE [BX], CX|HLT|ORG 90h|DB 7, 0', 0)
    [void]$xl.Run('Test_TriPasos', 26)
    $stI52 = @(([string]$xl.Run('Test_TriPasos', 9)) -split ' \| ' | Where-Object { $_ -match '^(E1|E2|S1) ' }) -join ' | '
    Comprobar 'I52 · STORE [BX], CX' ("{0} | M[091h] = {1}" -f $stI52, $xl.Run('Test_MemV', 0x91)) 'E1 DIRI: BXA 091 > MAR | E2 INT: CX 2A > MDR | S1 VA: MARX 091 > MMU_VA; PA: MMU_PA * > *; DAT: MDRX 2A > RAM_D*; CTL: CU MEM_W | M?091h? = 42'
    # fallo de página y caché: los accesos a datos de [BX] son los mismos que
    # los de un acceso directo a la misma dirección (página 4, no residente)
    function DatosI52([string]$prog) {
        [void]$xl.Run('Test_Programa', $prog, 0)
        $traza = [string]$xl.Run('Test_CacheTraza', 20000, $false)
        $datos = @(($traza -replace '^[^|]*\| ', '') -split ' / ' | Where-Object { $_ -match '^[DW] ' }) -join ' / '
        '{0} | {1}' -f $datos, $xl.Run('MmuPaginacion')
    }
    $directoI52 = DatosI52 'MOV BX, 90h|LOAD AX, [90h]|STORE [91h], AX|HLT|ORG 90h|DB 7, 0'
    $indirectoI52 = DatosI52 'MOV BX, 90h|LOAD AX, [BX]|INC BX|STORE [BX], AX|HLT|ORG 90h|DB 7, 0'
    Comprobar 'I52 · fallo de página y caché como directo' ("{0} | iguales {1}" -f $indirectoI52, ($indirectoI52 -ceq $directoI52)) 'D *L1D MISS* / W *L1D HIT* | F=2 E=0 W=0 | iguales True'
    # el ejemplo 4, calculado a mano: 3 + 7 + 12 + 20 + 9 = 51 en SUMA (085h);
    # 30 instrucciones y 310 micro-operaciones (3 MOV de 13, 5 vueltas de
    # LOAD 9 + ADD 10 + INC 9 + DEC 9 + JNZ 14, STORE 9 y HLT 7)
    $p4I52 = '4. Suma de un arreglo con [BX]'
    $cargaI52 = ([string]$xl.Run('CatalogoCargar', $p4I52)) -replace ' cargados.*$', ''
    $finI52 = ([string]$xl.Run('Test_Correr', 20000)) -replace ' PC=.*$', ''
    Comprobar 'I52 · ejemplo 4 calculado a mano' ("{0} | {1} | {2} | SUMA = {3} | {4} | {5}" -f $cargaI52, $finI52, $xl.Run('Test_Regs'), $xl.Run('Test_MemV', 0x85), (FlagsI52), $xl.Run('MmuPaginacion')) 'OK 20 bytes | HALT micro=310 instr=30 | AX=51 BX=133 CX=0 DX=9 | SUMA = 51 | ZF=1 CF=0 SF=0 OF=0 | F=2 E=0 W=0'
    [void]$xl.Run('CatalogoCargar', $p4I52)
    $controlI52 = [string]$xl.Run('Test_ControlRevisar', 20000)
    $infI52 = '{0} {1}' -f $xl.Run('ControlInfracciones'), $xl.Run('TriColisiones')
    [void]$xl.Run('CatalogoCargar', $p4I52)
    Comprobar 'I52 · ejemplo 4: micro-palabra y buses' ("{0} | {1} | infracciones y colisiones {2}" -f $controlI52, $xl.Run('Test_TriRevisar', 20000), $infI52) 'OK 310 pasos, * palabras distintas | OK 310 pasos, * con algun bus activo | infracciones y colisiones 0 0'
    $cpuI52.Range('B24').Value2 = [bool]$animabaI52


    Seccion "53. Política Reloj (EF-23)"
    # Reloj (segunda oportunidad) sobre los marcos 0-6: los programas 3 y 4
    # con Clock frente a las tablas calculadas a mano en el README (cada
    # fallo con su marco, su víctima, el write-back y la manecilla después),
    # R borrado al pasar la manecilla, el marco 7 fuera de la rotación, el
    # panel Policy y RESET y Power, que vuelven la manecilla al marco 0. FIFO
    # y LRU no cambian (secciones 19, 30 y 41). Sin animación («Animar datos»
    # y la política se restauran al final)
    $cpuR53 = $wb.Worksheets.Item('_CPU'); $swpR53 = $wb.Worksheets.Item('_Swap')
    $animabaR53 = $cpuR53.Range('B24').Value2
    Set-Valor $cpuR53.Range('B24') $false
    $p3R53 = 'Programa 3 · Fallos de página y caché (FIFO/LRU)'
    $p4R53 = 'Programa 4 · Presión del swap (16 páginas)'
    function ResidentesR53 { @(0..15 | Where-Object { $xl.Run('TablaPresente', $_) } | ForEach-Object { '{0}{1}' -f $_, $(if ($xl.Run('TablaSucia', $_)) { 'D' } else { '' }) }) -join ' ' }
    # la lista Policy ofrece Clock; «Reloj» también vale al fijarla
    [void]$xl.Run('MmuFijarPolitica', 'Reloj')
    Comprobar 'R53 · Policy ofrece Clock' ("{0} | {1} | {2}" -f $ws.Range('MMU_POLITICA').Validation.Formula1, $xl.Run('MmuPolitica'), $ws.Range('MMU_POLITICA').Text) 'FIFO,LRU,Clock | Clock | Clock'
    # programa 4 (tabla del README): 19 fallos, 12 expulsiones y 10
    # write-back; la manecilla termina en el marco 6
    [void]$xl.Run('CatalogoCargar', $p4R53); [void]$xl.Run('MmuFijarPolitica', 'Clock')
    $fin4R53 = [string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''
    Comprobar 'R53 · programa 4: contadores a mano' ("{0} | {1} | {2} | {3} | en RAM {4} | manecilla {5} | {6}" -f $fin4R53, $xl.Run('MmuPaginacion'), $xl.Run('MmuContadores'), $xl.Run('Test_Regs'), (ResidentesR53), $xl.Run('MmuManecilla'), $ws.Range('MMU_REEMPLAZOS').Text) 'HALT | F=19 E=12 W=10 | T=77 F=19 | AX=255 BX=34 CX=136 DX=0 | en RAM 1 2 8 12D 13D 14D 15D | manecilla 6 | Evicted 12 · written back 10 · hand → frame 6'
    Comprobar 'R53 · programa 4: cada fallo' ([string]$xl.Run('MmuTrazaFallos')) 'P0>M0 h0 | P2>M1 h0 | P3>M2 h0 | P4>M3 h0 | P5>M4 h0 | P6>M5 h0 | P7>M6 h0 | P8>M0 -P0 h1 | P0>M1 -P2* h2 | P9>M2 -P3* h3 | P1>M3 -P4* h4 | P10>M4 -P5* h5 | P11>M5 -P6* h6 | P12>M6 -P7* h0 | P13>M0 -P8* h1 | P14>M1 -P0 h2 | P15>M2 -P9* h3 | P2>M4 -P10* h5 | P8>M5 -P11* h6'
    # R se borra al pasar la manecilla: en el fallo 8 (STORE [100h]) la
    # primera vuelta deja R = 0 en las páginas 2-7, saca la 0 y la 8 entra
    # en el marco 0 con R = 1; la manecilla queda en el marco 1
    [void]$xl.Run('CatalogoCargar', $p4R53); [void]$xl.Run('MmuFijarPolitica', 'Clock')
    for ($k = 0; $k -lt 400 -and [int]$swpR53.Range('I4').Value2 -lt 8; $k++) { [void]$xl.Run('Test_Correr', 1) }
    $rR53 = (2..7 | ForEach-Object { [int][bool]$xl.Run('TablaReferida', $_) }) -join ' '
    Comprobar 'R53 · R se borra al pasar la manecilla' ("F={0} | R de las páginas 2-7: {1} | página 8 en el marco {2} con R = {3} | página 0 presente {4} | manecilla {5}" -f $swpR53.Range('I4').Value2, $rR53, $xl.Run('SwapResidente', 8), [int][bool]$xl.Run('TablaReferida', 8), $xl.Run('TablaPresente', 0), $xl.Run('MmuManecilla')) 'F=8 | R de las páginas 2-7: 0 0 0 0 0 0 | página 8 en el marco 0 con R = 1 | página 0 presente False | manecilla 1'
    # programa 3 (tabla del README): 16 fallos, 9 expulsiones y 1 write-back;
    # los mismos resultados que con FIFO y LRU
    [void]$xl.Run('CatalogoCargar', $p3R53); [void]$xl.Run('MmuFijarPolitica', 'Clock')
    $fin3R53 = [string]$xl.Run('Test_Correr', 20000) -replace ' micro=.*$', ''
    Comprobar 'R53 · programa 3: contadores a mano' ("{0} | {1} | {2} | M[080h] = {3} | manecilla {4} | infracciones {5}" -f $fin3R53, $xl.Run('MmuPaginacion'), $xl.Run('Test_Regs'), $xl.Run('Test_MemV', 0x80), $xl.Run('MmuManecilla'), $xl.Run('ControlInfracciones')) 'HALT | F=16 E=9 W=1 | AX=119 BX=34 CX=0 DX=0 | M?080h? = 34 | manecilla 3 | infracciones 0'
    Comprobar 'R53 · programa 3: cada fallo' ([string]$xl.Run('MmuTrazaFallos')) 'P0>M0 h0 | P1>M1 h0 | P2>M2 h0 | P3>M3 h0 | P4>M4 h0 | P5>M5 h0 | P6>M6 h0 | P8>M0 -P0 h1 | P0>M1 -P1 h2 | P1>M2 -P2 h3 | P2>M3 -P3 h4 | P3>M4 -P4* h5 | P4>M5 -P5 h6 | P5>M6 -P6 h0 | P6>M0 -P8 h1 | P8>M2 -P1 h3'
    # el marco 7 (E/S) nunca entra en la rotación: ningún fallo de las dos
    # trazas usa M7, y la RAM de E/S sigue fuera de la tabla
    Comprobar 'R53 · el marco 7 no rota' ("M7 en la traza: {0} | página en el marco 7: {1}" -f ([string]$xl.Run('MmuTrazaFallos') -match 'M7'), $xl.Run('SwapPaginaEnMarco', 7)) 'M7 en la traza: False | página en el marco 7: -1'
    # RESET y Power vuelven la manecilla al marco 0
    [void]$xl.Run('Btn_Reset')
    $resetR53 = '{0} | {1} | «{2}»' -f $xl.Run('MmuManecilla'), $ws.Range('MMU_REEMPLAZOS').Text, $xl.Run('MmuTrazaFallos')
    [void]$xl.Run('CatalogoCargar', $p4R53); [void]$xl.Run('MmuFijarPolitica', 'Clock'); [void]$xl.Run('Test_Correr', 20000)
    $antesR53 = $xl.Run('MmuManecilla')
    [void]$xl.Run('Btn_Power'); [void]$xl.Run('Btn_Power')
    Comprobar 'R53 · RESET y Power: marco 0' ("RESET {0} || antes de Power {1} | después {2} | {3} | encendido {4}" -f $resetR53, $antesR53, $xl.Run('MmuManecilla'), $ws.Range('MMU_REEMPLAZOS').Text, $xl.Run('SimEncendido')) 'RESET 0 | Evicted 0 · written back 0 · hand → frame 0 | «» || antes de Power 6 | después 0 | Evicted 0 · written back 0 · hand → frame 0 | encendido True'
    [void]$xl.Run('MmuFijarPolitica', 'FIFO')
    $cpuR53.Range('B24').Value2 = [bool]$animabaR53

    Seccion "54. Lámpara FAULT (EF-24)"
    # Un programa por causa. Cada fallo enciende en rojo la lámpara FAULT de
    # la Unidad de Control con su causa y su dirección, rodea la celda de la
    # matriz, escribe una fila FAULT en el Log detrás de su micro-operación y
    # detiene la CPU:
    #   - opcode inválido y E/S sin dispositivo, con el byte cambiado en el
    #     swap tras el LOAD (el ensamblador no los genera);
    #   - el PC que pasa de FFh, en F1 y en D2, y un salto en FEh-FFh que no
    #     falla;
    #   - un dato ejecutado;
    #   - el marco 7 de E/S, que la MMU nunca asigna, forzado en la tabla para
    #     probar la guarda, directo y con [BX];
    #   - una colisión inyectada.
    # RESET, LOAD y Power la apagan, y ningún programa del catálogo la
    # enciende. Sin animación («Animar datos» se restaura al final)
    $cpuF54 = $wb.Worksheets.Item('_CPU'); $swpF54 = $wb.Worksheets.Item('_Swap'); $lgF54 = $wb.Worksheets.Item('Log')
    $animabaF54 = $cpuF54.Range('B24').Value2
    Set-Valor $cpuF54.Range('B24') $false
    $apagadaF54 = '- | - | FAULT / none (grey) | - | -'
    # carga sin ejecutar; la fila del Log anterior a la última: la micro-operación que vio el fallo
    function CargarF54([string]$lineas) { [string]$xl.Run('Test_Programa', $lineas, 0) -replace ' \|.*$', '' }
    function CorrerF54 { [string]$xl.Run('Test_Correr', 20000) -replace ' instr=.*$', '' }
    function PreviaF54 { $n = [int]$cpuF54.Range('B27').Value2; '{0} {1}' -f $lgF54.Cells($n, 3).Value2, $lgF54.Cells($n, 4).Value2 }
    function FalloF54 { "{0} | {1} | {2} | {3}" -f (CorrerF54), $xl.Run('Test_Fallo'), (PreviaF54), $xl.Run('Test_Accesos') }

    [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
    $lampF54 = $ws.Shapes.Item('FAULT_LAMP')
    function DentroF54($r) { ($lampF54.Left -ge $r.Left) -and ($lampF54.Top -ge $r.Top) -and ($lampF54.Left + $lampF54.Width -le $r.Left + $r.Width) -and ($lampF54.Top + $lampF54.Height -le $r.Top + $r.Height) }
    Comprobar 'F54 · apagada tras LOAD' ([string]$xl.Run('Test_Fallo')) $apagadaF54
    Comprobar 'F54 · en la Control Unit, vistas CPU y Demo' ("PANEL_UC {0} | CPU {1} | Demo {2}" -f (DentroF54 $ws.Shapes.Item('PANEL_UC')), (DentroF54 $ws.Range('VISTA_CPU')), (DentroF54 $ws.Range('VISTA_DEMO_UC'))) 'PANEL_UC True | CPU True | Demo True'

    # opcode inválido: 02h en 001h, donde el cargador dejó un NOP (origen I).
    # NOP: 8 micro-operaciones; la segunda instrucción se detiene en D1
    $cargaF54 = CargarF54 'NOP|NOP|HLT'
    Set-Valor $swpF54.Cells(2, 1) 2
    Comprobar 'F54 · opcode inválido 02h' ("{0} | {1}" -f $cargaF54, (FalloF54)) 'OK | HALT micro=14 | OPCODE | 01h | FAULT / Invalid opcode 02h / at 01h (red) | 01h | FAULT OPCODE Opcode inválido 02h en 01h | DECODE D1 | I=2 D=0 W=0'
    $estadoF54 = $ws.Range('ESTADO').Text
    $pasoF54 = [string]$xl.Run('Test_Correr', 1) -replace ' instr=.*$', ''
    $nF54 = [int]$cpuF54.Range('B27').Value2
    Comprobar 'F54 · aviso, CPU detenida y fila en rojo' ("{0} || {1} || {2} | R_HALT {3} | {4} {5}" -f $estadoF54, $pasoF54, $ws.Range('ESTADO').Text, $cpuF54.Range('B20').Value2, $lgF54.Cells($nF54 + 1, 3).Value2, $lgF54.Cells($nF54 + 1, 3).DisplayFormat.Font.Color) 'Opcode inválido 02h en 01h. ¿Se está ejecutando un dato? || HALT micro=0 || CPU detenida por un FAULT (opcode inválido). RESET, LOAD o Power lo apagan. | R_HALT 1 | FAULT 192'

    # E/S sin dispositivo: B8h es del grupo de E/S, pero solo B0h-B7h tienen
    # puerto (KBD y LCD)
    $cargaF54 = CargarF54 'NOP|NOP|HLT'
    # ([int]...): un 0xB8 suelto llega a COM envuelto en un PSObject que
    # guarda su texto, y Excel lo rechaza (0x800A03EC)
    Set-Valor $swpF54.Cells(2, 1) ([int]0xB8)
    Comprobar 'F54 · E/S sin dispositivo (B8h)' ("{0} | {1}" -f $cargaF54, (FalloF54)) 'OK | HALT micro=14 | PUERTO | 01h | FAULT / No I/O port: B8h / at 01h (red) | 01h | FAULT PUERTO Opcode B8h de E/S sin dispositivo en 01h | DECODE D1 | I=2 D=0 W=0'

    # el PC pasa de FFh: JMP (13) a MOV AX, BX en 0FEh (8) y NOP en 0FFh
    # (8), cuyo F5 deja el PC en 00h; la búsqueda siguiente (F1) no sale al
    # bus. La página 7 entra en el marco 1: 0FFh es la celda 3Fh
    $cargaF54 = CargarF54 'JMP fin|ORG 0FEh|fin: MOV AX, BX|NOP'
    Comprobar 'F54 · el PC pasa de FFh (F1)' ("{0} | {1} | PC {2}" -f $cargaF54, (FalloF54), $cpuF54.Range('B1').Value2) 'OK | HALT micro=30 | PC | FFh | FAULT / PC ran past FFh / FFh → 00h (red) | 3Fh | FAULT PC El PC pasó de FFh a 00h sin un salto | FETCH F1 | I=4 D=0 W=0 | PC 0'
    # en D2: un MOV AX, imm (10h, 2 bytes) puesto en 0FFh; su operando
    # estaría en 00h
    $cargaF54 = CargarF54 'JMP fin|ORG 0FFh|fin: NOP'
    Set-Valor $swpF54.Cells(256, 1) ([int]0x10)
    Comprobar 'F54 · el PC pasa de FFh (D2)' ("{0} | {1}" -f $cargaF54, (FalloF54)) 'OK | HALT micro=20 | PC | FFh | FAULT / PC ran past FFh / FFh → 00h (red) | 3Fh | FAULT PC El PC pasó de FFh a 00h sin un salto | DECODE D2 | I=3 D=0 W=0'
    # un JMP en 0FEh-0FFh: D6 deja el PC en 00h, pero E1 lo carga con el destino
    $cargaF54 = CargarF54 'JMP salto|fin: HLT|ORG 0FEh|salto: JMP fin'
    Comprobar 'F54 · salto en FEh-FFh: sin FAULT' ("{0} | {1} | {2}" -f $cargaF54, (CorrerF54), ([string]$xl.Run('Test_Fallo') -replace ' \| [^|]*$', '')) 'OK | HALT micro=33 | - | - | FAULT / none (grey) | -'

    # un dato ejecutado: falta el HLT y el PC llega al DB de 002h. F2 lo trae
    # y la CPU se detiene antes de decodificarlo
    $cargaF54 = CargarF54 'MOV AX, 1|DB 7'
    Comprobar 'F54 · dato ejecutado' ("{0} | {1} | IR {2}" -f $cargaF54, (FalloF54), $cpuF54.Range('B2').Value2) 'OK | HALT micro=15 | DATO | 02h | FAULT / Fetched data / at 02h (red) | 02h | FAULT DATO El PC busca el dato (DB) de 02h como si fuera una instrucción | FETCH F2 | I=3 D=0 W=0 | IR 16'

    # el marco 7 de E/S: la MMU nunca le asigna una página, así que la
    # prueba fuerza la tabla (la página en el marco 7) para comprobar la
    # guarda. El acceso no se hace: ni lectura de dato ni escritura
    $cargaF54 = CargarF54 'LOAD AX, [110h]|HLT'
    Set-Valor $swpF54.Cells(9, 3) 7
    Comprobar 'F54 · marco 7: LOAD directo (F0h)' ("{0} | {1}" -f $cargaF54, (FalloF54)) 'OK | HALT micro=13 | RESERVADA | F0h | FAULT / Reserved area F0h / VA 110h (red) | F0h | FAULT RESERVADA Acceso de memoria al marco 7 de E/S: PA F0h, VA 110h | EXECUTE E2 | I=2 D=0 W=0'
    $cargaF54 = CargarF54 'MOV BX, 0F5h|STORE [BX], AX|HLT'
    Set-Valor $swpF54.Cells(8, 3) 7
    Comprobar 'F54 · marco 7: STORE [BX] (F5h)' ("{0} | {1} | RAM F5h {2}" -f $cargaF54, (FalloF54), $xl.Run('Test_Mem', 0xF5)) 'OK | HALT micro=22 | RESERVADA | F5h | FAULT / Reserved area F5h / VA 0F5h (red) | F5h | FAULT RESERVADA Acceso de memoria al marco 7 de E/S: PA F5h, VA 0F5h | STORE S1 | I=3 D=0 W=0 | RAM F5h 0'
    $cargaF54 = CargarF54 'MOV BX, 0E3h|LOAD AX, [BX]|HLT'
    Set-Valor $swpF54.Cells(8, 3) 7
    Comprobar 'F54 · marco 7: LOAD [BX] (cola, E3h)' ("{0} | {1}" -f $cargaF54, (FalloF54)) 'OK | HALT micro=21 | RESERVADA | E3h | FAULT / I/O buffer E3h / VA 0E3h (red) | E3h | FAULT RESERVADA Acceso de memoria al marco 7 de E/S: PA E3h, VA 0E3h | EXECUTE E2 | I=3 D=0 W=0'
    [void]$xl.Run('Btn_Reset')

    # colisión inyectada tras F1-F3 (la página 0 ya está en el marco 0)
    [void]$xl.Run('Test_Cargar', '2. c = a + b (diapositiva C++ y ASM)')
    [void]$xl.Run('Test_Correr', 3)
    Comprobar 'F54 · colisión de buses' ("{0} | {1} | {2}" -f $xl.Run('Test_ControlInyectar', 'En_AX En_BX Ld_MDR'), $xl.Run('Test_Fallo'), (PreviaF54)) 'bus INT: En_AX + En_BX | HALT | BUS | 00h | FAULT / Bus collision / at 00h (red) | 00h | FAULT BUS Colisión de buses: bus INT: En_AX + En_BX | FETCH F3'

    # RESET, LOAD y Power la apagan
    [void]$xl.Run('Btn_Reset')
    $resetF54 = [string]$xl.Run('Test_Fallo')
    [void](CargarF54 'MOV AX, 1|DB 7'); [void](CorrerF54)
    $antesF54 = [string]$xl.Run('Test_Fallo') -replace ' \|.*$', ''
    Set-Valor $cpuF54.Range('B36') 0          # LOAD ensambla el editor, no un programa elegido en el catálogo
    [void]$xl.Run('Btn_Load')
    $loadF54 = [string]$xl.Run('Test_Fallo')
    [void]$xl.Run('Test_Correr', 20000)
    $antes2F54 = [string]$xl.Run('Test_Fallo') -replace ' \|.*$', ''
    [void]$xl.Run('Btn_Power')
    $offF54 = [string]$xl.Run('Test_Fallo')
    [void]$xl.Run('Btn_Power')
    Comprobar 'F54 · RESET, LOAD y Power la apagan' ("RESET {0} || {1} -> LOAD {2} || {3} -> Power OFF {4} | ON {5} | encendido {6}" -f $resetF54, $antesF54, $loadF54, $antes2F54, $offF54, $xl.Run('Test_Fallo'), $xl.Run('SimEncendido')) ("RESET {0} || DATO -> LOAD {0} || DATO -> Power OFF {0} | ON {0} | encendido True" -f $apagadaF54)

    # ningún programa del catálogo (ejemplos y programas) la enciende: cada
    # uno hasta HLT, con las teclas que espera (como en la sección 37)
    $programasF54 = @(([string]$xl.Run('CatalogoListar')).Split('|'))
    $malosF54 = @()
    foreach ($pF54 in $programasF54) {
        [void]$xl.Run('CatalogoCargar', $pF54)
        if ($pF54 -like 'Programa 2*') { [void]$xl.Run('TecladoEscribir', 'ABCDEFGH') }
        if ($pF54 -like 'Programa 5*') { [void]$xl.Run('TecladoEscribir', 'A') }
        if ($pF54 -like 'Programa 7*') { [void]$xl.Run('TecladoEscribir', 'AB') }
        $finF54 = (CorrerF54) -replace ' micro=.*$', ''
        $causaF54 = [string]$cpuF54.Range('B38').Value2
        if ($finF54 -ne 'HALT' -or $causaF54) { $malosF54 += ('{0}: {1} {2}' -f $pF54, $finF54, $causaF54) }
    }
    Comprobar 'F54 · el catálogo llega a HLT sin FAULT' ("{0} de {1}{2}" -f ($programasF54.Count - $malosF54.Count), $programasF54.Count, $(if ($malosF54) { ' (' + ($malosF54 -join '; ') + ')' })) ("{0} de {0}" -f $programasF54.Count)
    $cpuF54.Range('B24').Value2 = [bool]$animabaF54

    Seccion "55. Ecuaciones de la micro-palabra (EF-29)"
    # Cada bit de la micro-palabra como suma de productos del micro-paso y de
    # las líneas del Decoder, generadas desde los microprogramas (ModControl).
    # Se evalúa el TEXTO de las 33 ecuaciones (los 32 bits y En_MAR) en cada
    # micro-paso de los 256 opcodes con COND = 0 y 1, y se compara con
    # ControlDerivar; [BX] también por separado. Además:
    #   - cinco ecuaciones frente a las calculadas a mano en los microprogramas;
    #   - un control negativo (MEM_R sin E2·LOAD);
    #   - En_MAR frente al buffer MARX del bus externo, al ejecutar el ejemplo 4
    #     (memoria) y el programa 2 (E/S);
    #   - el generador frente a los bloques de README.md y README_EN.md, y
    #     Comprobar-Docs.ps1.
    # Sin animación («Animar datos» se restaura al final)
    $cpuE55 = $wb.Worksheets.Item('_CPU')
    $animabaE55 = $cpuE55.Range('B24').Value2
    Set-Valor $cpuE55.Range('B24') $false
    $relojE55 = [Diagnostics.Stopwatch]::StartNew()
    Comprobar 'E55 · las 33 ecuaciones en los 256 opcodes' ([string]$xl.Run('Test_EcuacionesRevisar')) 'OK 256 opcodes, * micro-pasos (COND = 0 y 1), 33 ecuaciones: 0 diferencias'
    Write-Host ("  INFO  generación y evaluación de las ecuaciones: {0:N1} s" -f $relojE55.Elapsed.TotalSeconds)
    # [BX] (EF-22): LOAD reg, [BX] y STORE [BX], reg, 9 micro-pasos cada uno
    Comprobar 'E55 · [BX]: C0h-C3h y C8h-CBh' ([string]$xl.Run('Test_EcuacionesRevisar', 'C0 C1 C2 C3 C8 C9 CA CB')) 'OK 8 opcodes, 144 micro-pasos (COND = 0 y 1), 33 ecuaciones: 0 diferencias'
    # a mano, desde los microprogramas: el PC sale en F1 y D2; se lee la
    # memoria en las búsquedas (F2, D3) y en el E2 de LOAD; el PC carga el
    # incremento (F5, D6), el destino de JMP (E1) y el de un salto
    # condicional que se cumple (E2); el IR pone su operando, dirección o
    # puerto en E1 (JMP, IN, OUT y [dir]), el inmediato en E2 (ALU y CMP) y en
    # S1 (MOV), y el destino de un JCC tomado; BX sale hacia el MAR con [BX],
    # hacia TMP1 como destino de ALU, CMP y UNARY, como fuente en E2 y en S1
    # de MOV
    $pE55 = [char]0xB7
    $manoE55 = [ordered]@{
        En_PC  = 'F1 + D2'
        MEM_R  = "F2 + D3 + E2${pE55}LOAD"
        Ld_PC  = "F5 + D6 + E1${pE55}JMP + E2${pE55}JCC${pE55}COND"
        En_IR  = "E1${pE55}(JMP + IN + OUT + MEM) + E2${pE55}(IMM + JCC${pE55}COND) + S1${pE55}MOV${pE55}IMM"
        En_BX  = "E1${pE55}(BXI + dBX${pE55}(ALU + CMP + UNARY)) + E2${pE55}sBX + S1${pE55}MOV${pE55}sBX"
        En_MAR = 'MEM_R + MEM_W + IO_R + IO_W'
    }
    $difE55 = @($manoE55.Keys | Where-Object { [string]$xl.Run('ControlEcuacion', $_) -cne $manoE55[$_] } | ForEach-Object { '{0} = {1}' -f $_, $xl.Run('ControlEcuacion', $_) })
    Comprobar 'E55 · cinco ecuaciones y En_MAR a mano' ("{0} de {1} iguales{2}" -f ($manoE55.Count - $difE55.Count), $manoE55.Count, $(if ($difE55) { ' (' + ($difE55 -join '; ') + ')' })) '6 de 6 iguales'
    # control negativo: sin E2·LOAD, MEM_R falla en los 12 LOAD con COND = 0 y 1
    Comprobar 'E55 · control negativo: MEM_R sin E2·LOAD' ([string]$xl.Run('Test_EcuacionEvaluar', 'MEM_R', 'F2 + D3')) '24 diferencias en * micro-pasos (primera: MEM_R en 20h E2 COND=0: la ecuacion da 0 y la palabra 1)'
    # En_MAR frente al buffer MARX: un ciclo del bus externo por cada acceso
    # a memoria (I + D + W) y por cada IN u OUT
    [void]$xl.Run('CatalogoCargar', '4. Suma de un arreglo con [BX]')
    $marE55 = [string]$xl.Run('Test_EnMarRevisar', 20000)
    $accE55 = @(([string]$xl.Run('Test_Accesos')) -split '[ =]' | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ })
    Comprobar 'E55 · En_MAR = MARX (ejemplo 4, memoria)' ("{0} | accesos {1}" -f $marE55, ($accE55 | Measure-Object -Sum).Sum) ("OK 310 pasos, {0} con En_MAR | accesos {0}" -f ($accE55 | Measure-Object -Sum).Sum)
    [void]$xl.Run('CatalogoCargar', 'Programa 2 · Eco del teclado en el LCD')
    [void]$xl.Run('TecladoEscribir', 'ABCDEFGH')
    Comprobar 'E55 · En_MAR = MARX (programa 2, E/S)' ("{0} | {1}" -f $xl.Run('Test_EnMarRevisar', 20000), $xl.Run('LcdTexto')) 'OK * pasos, * con En_MAR | ABCDEFGH'
    # el generador frente a los bloques de los dos README (Exportar-Doc.ps1)
    function BloqueE55([string]$archivo) {
        $md = [IO.File]::ReadAllText("$RaizProyecto\$archivo", [Text.UTF8Encoding]::new($false)) -replace "`r", ''
        $ini = '<!-- ECUACIONES:INICIO -->'; $fin = '<!-- ECUACIONES:FIN -->'
        $a = $md.IndexOf($ini); $b = $md.IndexOf($fin)
        if ($a -lt 0 -or $b -lt $a) { return 'sin marcadores ECUACIONES' }
        return $md.Substring($a + $ini.Length, $b - $a - $ini.Length).Trim()
    }
    $esE55 = (([string]$xl.Run('Doc_EcuacionesMarkdown')) -replace "`r", '').Trim()
    $enE55 = (([string]$xl.Run('Doc_EcuacionesMarkdown', 'en')) -replace "`r", '').Trim()
    $filasE55 = @($esE55, $enE55 | ForEach-Object { @($_.Split("`n") | Where-Object { $_.StartsWith('|') }).Count }) -join ' y '
    Comprobar 'E55 · README.md y README_EN.md = generador' ("ES {0} | EN {1} | filas {2} | {3}" -f ($esE55 -ceq (BloqueE55 'README.md')), ($enE55 -ceq (BloqueE55 'README_EN.md')), $filasE55, $enE55.Split("`n")[0]) 'ES True | EN True | filas 48 y 48 | | Bit | Signal | Activation equation |'
    $docsE55 = @(& powershell -NoProfile -ExecutionPolicy Bypass -File "$RaizProyecto\build\Comprobar-Docs.ps1" 2>&1)
    Comprobar 'E55 · Comprobar-Docs.ps1 con ECUACIONES' ("salida {0} | {1} | {2}" -f $LASTEXITCODE, (@($docsE55 | Where-Object { "$_" -like '*ECUACIONES*' }) -join ' / '), ($docsE55 | Where-Object { "$_" -like 'RESUMEN*' })) 'salida 0 | *OK    ECUACIONES: 48 filas en los dos, cabecera en el idioma de cada README / *OK    README_EN.md, ECUACIONES: sin términos en español | RESUMEN: * correctas, 0 fallos'
    $cpuE55.Range('B24').Value2 = [bool]$animabaE55


    if ($Guardar) {
        [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
        $wb.Save()
        Write-Host "`nLibro guardado con el ejemplo 1 cargado."
    }
    $wb.Close($false)
} catch {
    Write-Host ("EXCEPCION{0}: {1}" -f $(if ($secActual) { " en la sección «$secActual»" }), $_.Exception.Message)
    if ($secActual) { $porSeccion[$secActual].excepcion = $_.Exception.Message }
    $mal++
} finally {
    Cerrar-Seccion
    Cerrar-ExcelPropio $ctx
}

# resumen por sección y total (T36); una sección que no llegó a ejecutarse
# deja la batería INCOMPLETA aunque no haya fallos
Write-Host "`nRESUMEN POR SECCIÓN"
Write-Host ("  {0,-64} {1,9} {2,8} {3,8} {4,9} {5,9} {6,8}" -f 'sección', 'correctas', 'fallidas', 'segundos', 'sist. GB', 'Excel MB', 'GPU MB')
foreach ($t in $porSeccion.Keys) {
    $d = $porSeccion[$t]
    Write-Host ("  {0,-64} {1,9} {2,8} {3,8:N0} {4}{5}" -f $t, $d.ok, $d.mal, $d.s, (Texto-Memoria $d.memoria), $(if ($d.excepcion) { '  EXCEPCION' }))
}
$hechas = @($porSeccion.Keys | ForEach-Object { ($_ -split '\.')[0] })
$faltan = @($previstas | Where-Object { $hechas -notcontains $_ })
if ($faltan) { Write-Host ("  sin ejecutar: {0}" -f ($faltan -join ', ')) }
# si Excel se cayó, Windows puede relanzarlo vacío: se avisa, sin cerrarlo
# (podría ser un Excel del usuario)
foreach ($p in @(Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" -ErrorAction SilentlyContinue | Where-Object { $_.CreationDate -gt $inicioRun -and $_.ProcessId -ne $ctx.Pid })) {
    Write-Host ("  AVISO: Excel {0} abierto desde las {1:HH:mm:ss}, durante la batería; si Windows lo relanzó tras una caída, ciérralo a mano" -f $p.ProcessId, $p.CreationDate)
}
Write-Host ("`nRESUMEN: {0} correctas, {1} fallidas en {2} de {3} secciones ({4:N0} s){5}" -f $ok, $mal, $hechas.Count, $previstas.Count, $relojTotal.Elapsed.TotalSeconds, $(if ($faltan) { ' · INCOMPLETA' }))
if ($mal -gt 0 -or $faltan) { exit 1 }
