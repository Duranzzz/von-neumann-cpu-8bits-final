# =====================================================================
#  Layout.ps1 - Fuente única de verdad del MAPA del sistema.
#
#  Coordenadas en unidades de lámina (LAM_W x LAM_H). El generador las
#  escala (0,8 pt por unidad) desde la celda F3. Desde ahí la hoja es una
#  REJILLA uniforme: cada columna mide GRID_X unidades (24 pt) y cada fila
#  GRID_Y (16 pt). Una forma y un panel de celdas comparten coordenadas:
#  columna del mapa = x / GRID_X, fila del mapa = y / GRID_Y.
#
#  Mapa del sistema (T43): amplio, a tamaño real y fácil de seguir.
#    - Arriba: el disco (catálogo y swap) junto al editor, la MMU con la
#      tabla de marcos, la CPU y la traza (log y narración).
#    - En medio: el bus externo de lado a lado.
#    - Abajo, colgando del bus: RAM, cachés y E/S (teclado, LCD, consola y,
#      debajo de todo, el teclado en pantalla).
#    La jerarquía se lee hacia la izquierda: L1 -> L2 -> RAM -> swap.
#
#  ZONAS       fondo de cada subsistema (relleno de celdas + contorno)
#  RESERVAS    regiones que llenará otra tarea (recuadro discontinuo)
#  CARRILES    líneas del bus externo
#  GUIAS       camino de cada flujo que aún no se anima; sus extremos son
#              puntos de conexión con nombre (Conexiones)
#  FLUJOS      tabla de los flujos del enunciado y qué tarea los anima
#  GRAFO       nodos, aristas y rutas que ya se animan
#
#  Nombres: se mantienen los de la lámina y se añaden los del parcial:
#    C.P. = PC   R.I. = IR   RDM = MAR   RIM = MDR   Acumulador = AX
#    R.Estado = Flags (ZF, CF, SF, OF)
# =====================================================================

$Global:PAL = @{
    UC_FILL = 'DCE7F6'; UC_LINE = '9DB4D8'
    UAL_FILL = 'ECE7F8'; UAL_LINE = 'B3A3DB'
    MEM_FILL = 'FBE9DF'; MEM_LINE = 'E4A98A'
    CAJA_LINE = '2B3441'; CAJA_FILL = 'FFFFFF'
    BUS_OFF = 'A6A6A6'; BUS_ON = 'ED7D31'; CTRL_OFF = '7B61A8'
    # buses en reposo segun su tipo (el activo siempre es naranja)
    BUS_DIR = '2E75B6'; BUS_DAT = '548235'; BUS_VA = '9DC3E6'
    VAL_FILL = '1E3A5F'; VAL_LINE = '12263F'; VAL_TEXT = 'FFFFFF'
    FLASH = 'FFC000'
    TXT = '000000'; TXT_TENUE = '7F7F7F'; FONDO = 'FFFFFF'
    PANEL_FILL = 'F4F6FA'; PASO_ON = 'ED7D31'
    FASE_OFF = 'E7E6E6'; FASE_FETCH = '5B9BD5'; FASE_DECODE = 'FFC000'
    FASE_EXEC = '8E7CC3'; FASE_STORE = '70AD47'
    FLAG_ON = '1E3A5F'; FLAG_OFF = 'FFFFFF'
    # mapa del sistema: zonas, bus externo y regiones reservadas
    CPU_FILL = 'F8FAFD'; CPU_LINE = '44546A'
    MICRO_FILL = 'EEF3FA'
    BUSX_FILL = 'F7F8FA'; BUSX_LINE = 'C9CED6'; BUS_CTRL = '7B61A8'
    IO_FILL = 'EEF6E9'; IO_LINE = 'A9D18E'
    MMU_FILL = 'E8F3F6'; MMU_LINE = '8FC1D0'
    CACHE_FILL = 'FFF7DE'; CACHE_LINE = 'E6C35C'
    RAM_FILL = 'FDF1EA'
    DISCO_FILL = 'F2F2F2'; DISCO_LINE = 'B4B4B4'
    TRAZA_FILL = 'F7F9FC'; TRAZA_LINE = 'B8C4D9'
    RES_LINE = '9E9E9E'; RES_TXT = '7F7F7F'
    # identidad del equipo (T02, README §12): solo en la banda de cabecera;
    # la zona de simulación sigue clara y con sus colores funcionales
    EQ_FONDO = '0E1B14'; EQ_VERDE = '2DA865'; EQ_AMBAR = 'E1A744'
    EQ_CREMA = 'EDEBDE'; EQ_GRIS = 'BCBEB1'; EQ_REJILLA = '233029'
}

# --- cabecera de identidad (T31) -----------------------------------------
#   Banda en el fondo del logo a lo ancho de la hoja (fila 1, encima de los
#   mandos y del mapa): el logo entero, el nombre en crema, los integrantes
#   en gris y el proyecto en verde. Medidas en puntos de la hoja, no de la
#   lámina. El logo mide 74 pt (2,6 cm) de lado y deja alrededor 9 pt o más
#   de banda libre (más del 10 % de su ancho).
$Global:Cabecera = @{
    alto = 93                      # múltiplo de 0,75 pt: Excel redondea la altura de fila
    logo = @{ n = 'IMG_LOGO'; x = 10; y = 9; lado = 74; archivo = 'assets\branding\team-logo.jpeg' }
    textos = @(
        @{ n = 'LBL_EQUIPO';      x = 100; y = 12; w = 460; h = 32; t = 'En mi compu sí le daba'; size = 20; bold = $true; color = $PAL.EQ_CREMA }
        @{ n = 'LBL_INTEGRANTES'; x = 100; y = 46; w = 460; h = 18; t = 'Leonardo Durán · Luna Gallego · Belén Mejía'; size = 10.5; bold = $false; color = $PAL.EQ_GRIS }
        @{ n = 'LBL_PROYECTO';    x = 100; y = 66; w = 620; h = 16; t = 'Simulador de CPU de 8 bits · Von Neumann · Arquitectura de Computadoras (SIS-131) · Examen Final'; size = 9; bold = $false; color = $PAL.EQ_VERDE }
        # EF-26: la cátedra, a la derecha del proyecto y en la misma línea
        @{ n = 'LBL_CATEDRA';     x = 760; y = 66; w = 520; h = 16; t = 'UCB «San Pablo» · Santa Cruz · Ing. Paulo César Loayza Carrasco · II-2026'; size = 9; bold = $false; color = $PAL.EQ_GRIS }
    )
}

$Global:GRID_X = 30
$Global:GRID_Y = 20
$Global:LAM_W = 2970     # 99 columnas del mapa
$Global:LAM_H = 1440     # 72 filas del mapa (la zona de E/S baja hasta el final)

# --- zonas (alineadas a la rejilla; el fondo es relleno de celdas) -------
#   tc = color del título; tx = dónde empieza (si no, en x); grosor = del contorno
$Global:Zonas = @(
    @{ n = 'ZONA_DISCO'; x = 0;    y = 20;  w = 630;  h = 1040; fill = $PAL.DISCO_FILL; line = $PAL.DISCO_LINE; titulo = 'Disk · program catalog and swap area'; tc = '595959' }
    @{ n = 'ZONA_MMU';   x = 660;  y = 20;  w = 420;  h = 560;  fill = $PAL.MMU_FILL;   line = $PAL.MMU_LINE;   titulo = 'Virtual memory (MMU)'; tc = '1F6377' }
    @{ n = 'PANEL_CPU';  x = 1110; y = 20;  w = 1290; h = 560;  fill = $PAL.CPU_FILL;   line = $PAL.CPU_LINE;   titulo = 'CPU'; tc = '2B3441'; grosor = 1.5 }
    @{ n = 'ZONA_TRAZA'; x = 2430; y = 20;  w = 540;  h = 560;  fill = $PAL.TRAZA_FILL; line = $PAL.TRAZA_LINE; titulo = 'Trace · micro-operations'; tc = '1F3864' }
    @{ n = 'ZONA_BUS';   x = 630;  y = 600; w = 2340; h = 120;  fill = $PAL.BUSX_FILL;  line = $PAL.BUSX_LINE;  titulo = ''; tc = '404040' }
    @{ n = 'ZONA_RAM';   x = 660;  y = 740; w = 840;  h = 560;  fill = $PAL.RAM_FILL;   line = $PAL.MEM_LINE;   titulo = 'Main memory (RAM)'; tc = '8C4526' }
    @{ n = 'ZONA_CACHE'; x = 1530; y = 740; w = 480;  h = 560;  fill = $PAL.CACHE_FILL; line = $PAL.CACHE_LINE; titulo = 'Cache hierarchy'; tc = '7F6000' }
    @{ n = 'ZONA_ES';    x = 2040; y = 740; w = 930;  h = 700;  fill = $PAL.IO_FILL;    line = $PAL.IO_LINE;    titulo = 'Input / Output'; tc = '3F6B2A'; tx = 2120 }   # T51: 7 filas más para el teclado en pantalla
    @{ n = 'ZONA_RASTRO'; x = 0;   y = 1100; w = 630; h = 320;  fill = $PAL.TRAZA_FILL; line = $PAL.TRAZA_LINE; titulo = 'Byte path · keyboard → CPU → RAM → swap'; tc = '1F3864' }   # T55: bajo el disco, fuera de las vistas Disco y Memoria
)

# --- unidades dentro de la CPU (formas con relleno, encima de la zona) ---
$Global:Paneles = @(
    @{ n = 'PANEL_MICRO'; x = 1161; y = 46; w = 282; h = 486; fill = $PAL.MICRO_FILL; line = $PAL.UC_LINE;  titulo = ''; tc = '2C4A7A' }
    @{ n = 'PANEL_UC';    x = 1455; y = 46; w = 458; h = 360; fill = $PAL.UC_FILL;    line = $PAL.UC_LINE;  titulo = 'Control Unit'; tc = '2C4A7A' }
    @{ n = 'PANEL_UAL';   x = 1925; y = 46; w = 424; h = 360; fill = $PAL.UAL_FILL;   line = $PAL.UAL_LINE; titulo = 'Arithmetic Logic Unit (ALU)'; tc = '5B3F99' }
)

# --- regiones reservadas para las tareas que las llenarán ----------------
#   Recuadro discontinuo con el bloque, su contenido y su tarea. La tarea
#   sustituye su recuadro por el contenido real dentro de esa región.
#   Las de fuera de la CPU están alineadas a la rejilla, así que pueden
#   llenarse con celdas o con formas.
$Global:Reservas = @(
    # entrada / salida
)

# --- buffers tri-estado (T13): un indicador por componente de cada bus ----
#   ModBus pinta su estado en cada micro-operación: el valor en naranja si
#   pone el dato en su bus (Enable = 1), «Ld» en verde si lo carga (Load = 1)
#   y «Z» en gris si está desconectado. w = ancho si no es el de TriGeo.
$Global:TriGeo = @{ w = 22; h = 14 }
$Global:Triestado = @(
    # bus interno de datos: junto al ramal de cada componente
    @{ n = 'TRI_PC';      x = 1843; y = 414 }
    @{ n = 'TRI_IR';      x = 1889; y = 414 }
    @{ n = 'TRI_ALU';     x = 2108; y = 414 }
    @{ n = 'TRI_REN1';    x = 2162; y = 414 }
    @{ n = 'TRI_REN2';    x = 2254; y = 414 }
    @{ n = 'TRI_AX';      x = 1933; y = 442 }
    @{ n = 'TRI_BX';      x = 2021; y = 442 }
    @{ n = 'TRI_CX';      x = 2093; y = 442 }
    @{ n = 'TRI_DX';      x = 2197; y = 442 }
    @{ n = 'TRI_MDR';     x = 2323; y = 442 }
    # camino interno de direcciones: PC e IR -> MAR, y BX -> MAR con [BX]
    # (EF-22), sobre su tramo horizontal entre AX y BX
    @{ n = 'TRI_PCA';     x = 1813; y = 380 }
    @{ n = 'TRI_IRA';     x = 1771; y = 380 }
    @{ n = 'TRI_BXA';     x = 1958; y = 455 }
    @{ n = 'TRI_MAR';     x = 1735; y = 462 }
    # bus externo: salidas del MAR y del MDR, Unidad de Control, MMU, RAM,
    # caché, teclado y LCD (junto a su enganche con los carriles)
    @{ n = 'TRI_MARX';    x = 1779; y = 537 }
    @{ n = 'TRI_MDRX';    x = 2293; y = 537 }
    @{ n = 'TRI_CU';      x = 1494; y = 560; w = 40 }
    @{ n = 'TRI_MMU_VA';  x = 1034; y = 563 }
    @{ n = 'TRI_MMU_PA';  x = 964;  y = 563 }
    @{ n = 'TRI_RAM_A';   x = 799;  y = 744 }
    @{ n = 'TRI_RAM_D';   x = 950;  y = 744 }
    @{ n = 'TRI_CACHE_A'; x = 1704; y = 744 }
    @{ n = 'TRI_CACHE_D'; x = 1744; y = 744 }
    @{ n = 'TRI_KBD_D';   x = 2324; y = 744 }
    @{ n = 'TRI_LCD_D';   x = 2090; y = 744 }
)
$Global:TriNota = @{ n = 'LBL_TRI_NOTA'; x = 1161; y = 540; w = 320; h = 32
    t = 'Tri-state buffers (small boxes): value = Enable, drives its bus · Ld = Load, takes the bus value · Z = high impedance. An active bus has exactly one driver.' }

# --- paneles de celdas dentro del mapa ------------------------------------
#   col/fila = esquina en la rejilla del mapa; cols/filas = tamaño
$Global:PanelesCeldas = @(
    @{ n = 'CELDAS_LOG';       col = 81; fila = 1;  cols = 17; filas = 19 }   # título + 18 líneas
    @{ n = 'CELDAS_MATRIZ';    col = 32; fila = 38; cols = 18; filas = 21 }   # título, cabecera, 16 filas, leyenda y nota (2 filas)
    @{ n = 'CELDAS_INSPECTOR'; col = 32; fila = 59; cols = 17; filas = 6 }    # título + 5 filas
    @{ n = 'CELDAS_KBD';       col = 70; fila = 39; cols = 13; filas = 10 }   # teclado (T25): entrada, cola E0h–E7h, punteros, En_KBD y aviso
    @{ n = 'CELDAS_CONSOLA';   col = 84; fila = 39; cols = 14; filas = 22 }   # consola (T44): título, 19 líneas, entrada con Send y pista
    @{ n = 'CELDAS_LCD';       col = 70; fila = 51; cols = 13; filas = 10 }   # LCD (T26): pantalla y Ld_LCD, búfer E8h–EFh y cursor, latch, última escritura y leyenda
    @{ n = 'CELDAS_TECLADO';   col = 70; fila = 62; cols = 28; filas = 9 }    # teclado en pantalla (T51): título y 5 filas de teclas bajo el LCD y la consola
    @{ n = 'CELDAS_L1I';       col = 52; fila = 39; cols = 14; filas = 4 }    # caché L1I (T24): título, cabecera, 1 línea y último acceso
    @{ n = 'CELDAS_L1D';       col = 52; fila = 44; cols = 14; filas = 4 }    # caché L1D (T24): lo mismo
    @{ n = 'CELDAS_L2';        col = 52; fila = 49; cols = 14; filas = 10 }   # caché L2 (T24): título, cabecera, 4 líneas, último acceso, RAM y leyenda
    @{ n = 'CELDAS_CACHE_RUTA'; col = 52; fila = 59; cols = 14; filas = 6 }   # recorridos de la caché (T56): título, 4 últimos sucesos y detalle del último acceso
    @{ n = 'CELDAS_EJEMPLO';   col = 2;  fila = 2;  cols = 18; filas = 1 }    # programa elegido del catálogo (EJEMPLO_SEL) y Load
    @{ n = 'CELDAS_CATALOGO';  col = 2;  fila = 4;  cols = 18; filas = 13 }   # catálogo (T28) y editor CRUD (EF-19): título, cabecera, 7 programas, New/Open/Delete/Verify/Load/Assemble & Run, Save as y Restore examples, resultado y pregunta con Confirm/Cancel
    @{ n = 'CELDAS_SWAP';      col = 2;  fila = 17; cols = 18; filas = 34 }   # swap (T16): título, cabecera y 16 páginas × 2 filas
    @{ n = 'CELDAS_TABLA';     col = 23; fila = 2;  cols = 12; filas = 19 }   # tabla de marcos (T18): título, cabecera, 16 entradas y nota
    @{ n = 'CELDAS_MMU';       col = 23; fila = 22; cols = 12; filas = 6 }    # MMU (T19): título y cuenta, cabecera, VA/VPN/offset/PFN/PA en hex y binario, cálculo y aviso
    @{ n = 'CELDAS_POLITICA';  col = 23; fila = 28; cols = 9;  filas = 1 }    # fallos de página (T20): política FIFO/LRU, expulsiones y write-back
    @{ n = 'CELDAS_RASTRO';    col = 2;  fila = 56; cols = 18; filas = 14 }   # recorrido de un byte (T55): título, cabecera, 8 etapas, quién lo tiene, RAM frente a swap, ahora y nota
)
function Global:RectCeldas($p) {
    return @{ x = $p.col * $Global:GRID_X; y = $p.fila * $Global:GRID_Y; w = $p.cols * $Global:GRID_X; h = $p.filas * $Global:GRID_Y }
}

# --- teclado en pantalla (T51), en CELDAS_TECLADO -------------------------
#   Cada tecla es una forma KEY_<nombre> con la macro Btn_Tecla de ModES.
#   KEY_A-KEY_Z, KEY_0-KEY_9, KEY_COMMA, KEY_PERIOD, KEY_MINUS y KEY_SPACE
#   encolan su carácter como una tecla física; KEY_BACK borra la última
#   tecla de la cola, y KEY_CAPS (mayúsculas o minúsculas) y KEY_SHIFT
#   (segundo carácter de la tecla siguiente) no encolan nada. Distribución de un teclado latinoamericano sin las teclas
#   que no son ASCII: cada fila empieza en x0 (en teclas, u) y una tecla es
#   su carácter o @{ n; t; w } (nombre, rótulo y ancho en u). Espacio, de
#   «espacio» u, va centrado bajo el teclado, y el teclado, en el panel,
#   bajo su título. u = paso de tecla, ancho y alto de una tecla normal y
#   paso de fila, en puntos de la hoja
$Global:TecladoPantalla = @{
    filas = @(
        @{ x0 = 1;   teclas = @('1', '2', '3', '4', '5', '6', '7', '8', '9', '0', @{ n = 'BACK'; t = 'Backspace'; w = 2 }) }
        @{ x0 = 1.5; teclas = @('Q', 'W', 'E', 'R', 'T', 'Y', 'U', 'I', 'O', 'P') }
        @{ x0 = 0;   teclas = @(@{ n = 'CAPS'; t = 'Caps'; w = 1.75 }, 'A', 'S', 'D', 'F', 'G', 'H', 'J', 'K', 'L') }
        @{ x0 = 0;   teclas = @(@{ n = 'SHIFT'; t = 'Shift'; w = 2.25 }, 'Z', 'X', 'C', 'V', 'B', 'N', 'M',
                                @{ n = 'COMMA'; t = ',' }, @{ n = 'PERIOD'; t = '.' }, @{ n = 'MINUS'; t = '-' }) }
    )
    espacio = 6
    u = 40; ancho = 36; alto = 22; paso = 25.2
    titulo = 'On-screen keyboard · each click puts one ASCII byte in the queue'
    pista = 'Caps: upper or lower case · Shift: second character of the next key'
}

# --- vistas de navegación (botones de la cabecera) ------------------------
#   rangos de la rejilla del mapa: columnas c0..c1 y filas f0..f1;
#   macro = procedimiento de ModVista que llama el botón; hojaEntera = desde A1, con
#   los mandos y el editor
$Global:Vistas = @(
    @{ n = 'VISTA_TODO';    t = 'Todo';    c0 = 0;  c1 = 98; f0 = 0;  f1 = 71; macro = 'Btn_VistaTodo'; hojaEntera = $true }
    @{ n = 'VISTA_CPU';     t = 'CPU';     c0 = 37; c1 = 98; f0 = 0;  f1 = 35; macro = 'Btn_VistaCPU' }
    @{ n = 'VISTA_MEMORIA'; t = 'Memoria'; c0 = 32; c1 = 49; f0 = 37; f1 = 57; macro = 'Btn_VistaMemoria' }   # T49: solo la matriz (CELDAS_MATRIZ y una fila encima)
    @{ n = 'VISTA_DISCO';   t = 'Disco';   c0 = 0;  c1 = 35; f0 = 0;  f1 = 52; macro = 'Btn_VistaDisco' }
    @{ n = 'VISTA_ES';      t = 'E/S';     c0 = 66; c1 = 98; f0 = 30; f1 = 71; macro = 'Btn_VistaES' }   # T51: del bus externo al teclado en pantalla
)

# --- vista Demo (#145): la palabra de control y el log, lado a lado --------
#   ModVista divide la ventana en dos paneles que comparten las filas 0-20
#   del mapa: a la izquierda la Unidad de Control (PANEL_UC: reloj,
#   Sequencer, Decoder, IR, PC y la palabra de control) y a la derecha el
#   log (CELDAS_LOG). Con los dos anchos juntos (384 + 408 pt) y 1360×768
#   el zoom pasa del 100 %. Encima de la Unidad de Control, en la fila 0
#   (fuera de las zonas, junto al título CPU), van STEP, STEP INSTR y CPU:
#   las macros de siempre, para no salir de la vista en la demo. x, y, w y h
#   en unidades de lámina.
$Global:VistaDemo = @{
    n = 'VISTA_DEMO'; t = 'Demo'; macro = 'Btn_VistaDemo'
    izquierda = @{ n = 'VISTA_DEMO_UC';  c0 = 48; c1 = 63; f0 = 0; f1 = 20 }
    derecha   = @{ n = 'VISTA_DEMO_LOG'; c0 = 81; c1 = 97; f0 = 0; f1 = 20 }
    botones = @(
        @{ n = 'BTN_DEMO_STEP';  t = 'STEP';       macro = 'Btn_Step';      x = 1640; w = 60; color = '2E75B6' }
        @{ n = 'BTN_DEMO_INSTR'; t = 'STEP INSTR'; macro = 'Btn_StepInstr'; x = 1706; w = 96; color = '2E75B6' }
        @{ n = 'BTN_DEMO_CPU';   t = 'Vista CPU';  macro = 'Btn_VistaCPU';  x = 1808; w = 96; color = '44546A' }
    )
    botonesY = 1; botonesH = 18
}

# --- bus externo -----------------------------------------------------------
#   Carriles: dirección virtual (solo entre MAR y la MMU), dirección física,
#   datos (lectura y escritura) y control. T12 los anima; T14 maneja las
#   líneas de control. tx = dónde va el nombre del carril.
$Global:BusExterno = @{
    carriles = @(
        @{ n = 'BUSX_VA';   x0 = 1010; x1 = 1785; y = 614; color = $PAL.BUS_VA;   t = 'Virtual address · CPU → MMU'; tx = 1040 }
        @{ n = 'BUSX_DIR';  x0 = 640;  x1 = 2950; y = 636; color = $PAL.BUS_DIR;  t = 'Address bus (physical address)'; tx = 1100 }
        @{ n = 'BUSX_DATR'; x0 = 600;  x1 = 2950; y = 660; color = $PAL.BUS_DAT;  t = 'Data bus (read · write)'; tx = 1100 }
        @{ n = 'BUSX_DATW'; x0 = 600;  x1 = 2950; y = 670; color = $PAL.BUS_DAT;  t = '' }
        @{ n = 'BUSX_CTL';  x0 = 640;  x1 = 2950; y = 696; color = $PAL.BUS_CTRL; t = 'Control bus · MEM_R · MEM_W · IO_R · IO_W · CLK · RST'; tx = 1100 }
    )
    # líneas del bus de control (EF-11): un indicador por señal sobre el carril
    # de control, a la izquierda de su etiqueta. ModBus los enciende: RD
    # (MEM_R), WR (MEM_W), IOR e IOW (la E/S habilitada), CLK (el nivel del
    # reloj, que cambia en cada micro-operación) y RST (durante RESET y Power)
    lineas = @(
        @{ n = 'CTL_RD';  x = 2443; t = 'RD' }
        @{ n = 'CTL_WR';  x = 2491; t = 'WR' }
        @{ n = 'CTL_IOR'; x = 2539; t = 'IOR' }
        @{ n = 'CTL_IOW'; x = 2587; t = 'IOW' }
        @{ n = 'CTL_CLK'; x = 2635; t = 'CLK' }
        @{ n = 'CTL_RST'; x = 2683; t = 'RST' }
    )
    lineaGeo = @{ y = 689; w = 44; h = 14 }
    nota = @{ x = 1950; y = 704; w = 770; t = 'External bus: dashed = idle, solid = in use, and each tag shows the value on its bus. The internal bus stays inside the CPU (orange when active).' }
    # etiqueta con el valor de cada bus, al final de su carril (T12; ModBus
    # la actualiza en cada micro-operación). La de datos cubre los dos carriles.
    etiquetas = @(
        @{ n = 'TAG_BUSX_VA';  x = 1600; y = 607; w = 90;  h = 14; color = $PAL.BUS_VA;   t = 'VA ---' }
        @{ n = 'TAG_BUSX_DIR'; x = 2855; y = 629; w = 90;  h = 14; color = $PAL.BUS_DIR;  t = 'PA --' }
        @{ n = 'TAG_BUSX_DAT'; x = 2855; y = 658; w = 90;  h = 14; color = $PAL.BUS_DAT;  t = 'D --' }
        @{ n = 'TAG_BUSX_CTL'; x = 2735; y = 689; w = 210; h = 14; color = $PAL.BUS_CTRL; t = 'MEM_R=0  MEM_W=0  IO_R=0  IO_W=0' }
    )
}

# --- registros y bloques funcionales -------------------------------------
#   etiqueta encima de la caja (debajo en la fila inferior de la CPU);
#   chip = ancho del chip de valor (0 = sin chip);
#   etw / eta = ancho y alineación de la etiqueta (1 izquierda, 2 centro, 3 derecha)
$Global:Cajas = @(
    @{ n = 'RELOJ'; x = 1473; y = 102; w = 67;  h = 49; etiqueta = 'Clock';          etx = 1483; ety = 82;  chip = 58 }
    @{ n = 'SEC';   x = 1575; y = 86;  w = 140; h = 98; etiqueta = 'Sequencer';      etx = 1587; ety = 66;  chip = 0 }
    @{ n = 'DEC';   x = 1755; y = 86;  w = 138; h = 48; etiqueta = 'Decoder';        etx = 1755; ety = 66;  chip = 126 }
    @{ n = 'IR';    x = 1755; y = 174; w = 138; h = 47; etiqueta = 'IR';             etx = 1755; ety = 154; chip = 96 }
    @{ n = 'PC';    x = 1795; y = 262; w = 56;  h = 46; etiqueta = 'PC';             etx = 1783; ety = 242; chip = 46 }

    @{ n = 'REN1';  x = 2121; y = 280; w = 74;  h = 28; etiqueta = '';               etx = 0;    ety = 0;   chip = 66 }
    @{ n = 'REN2';  x = 2213; y = 280; w = 74;  h = 28; etiqueta = '';               etx = 0;    ety = 0;   chip = 66 }

    # fila inferior de la CPU, bajo el bus interno: MAR, registros y MDR.
    # Las etiquetas de MAR y MDR se apartan de sus salidas al bus externo.
    # AX, BX, CX y DX: los cuatro registros de proposito general, uno cada 88
    @{ n = 'MAR';   x = 1729; y = 484; w = 104; h = 45; etiqueta = 'MAR';              etx = 1729; ety = 531; chip = 62; etw = 104; eta = 1 }
    @{ n = 'AX';    x = 1891; y = 484; w = 76;  h = 38; etiqueta = 'AX (Accumulator)'; etx = 1869; ety = 524; chip = 70; etw = 120; eta = 2 }
    @{ n = 'BX';    x = 1979; y = 484; w = 76;  h = 38; etiqueta = 'BX';               etx = 1979; ety = 524; chip = 70; etw = 76;  eta = 2 }
    @{ n = 'CX';    x = 2067; y = 484; w = 76;  h = 38; etiqueta = 'CX (Counter)';     etx = 2057; ety = 524; chip = 70; etw = 96;  eta = 2 }
    @{ n = 'DX';    x = 2155; y = 484; w = 76;  h = 38; etiqueta = 'DX (Data)';        etx = 2155; ety = 524; chip = 70; etw = 76;  eta = 2 }
    @{ n = 'MDR';   x = 2247; y = 484; w = 96;  h = 45; etiqueta = 'MDR';              etx = 2247; ety = 531; chip = 80; etw = 96;  eta = 3 }

    # selector de la RAM: elige la celda de la dirección física
    @{ n = 'SEL';   x = 720;  y = 780; w = 90;  h = 40; etiqueta = 'Selector';       etx = 720;  ety = 762; chip = 62 }
)

# constante "1": entrada del selector del operando 2. La usan INC, DEC y el
# PC + 1 de la busqueda, que tambien lo calcula la ALU (no hay incrementador)
$Global:CajaUno = @{ n = 'UNO'; x = 2291; y = 229; w = 24; h = 24; t = '1' }

# Selectores de operando (multiplexores) a la entrada de la ALU. El Sequencer
# elige que entra en cada una: Operand 1 = TMP1 o PC; Operand 2 = TMP2 o 1.
#   cx = centro; la base (entradas) va abajo y el lado corto (salida) arriba
$Global:Muxes = @(
    @{ n = 'MUXA'; cx = 2158; y0 = 228; y1 = 254; mediaArriba = 13; mediaAbajo = 25; t = 'Op 1' }
    @{ n = 'MUXB'; cx = 2250; y0 = 228; y1 = 254; mediaArriba = 13; mediaAbajo = 25; t = 'Op 2' }
)
# Operation: la senal de control con la que el Sequencer elige la operacion de
# la ALU (ADD, SUB, INC, DEC, AND, OR, XOR, NOT)
$Global:ChipOperacion = @{ n = 'VAL_ALUOP'; x = 2283; y = 124; w = 48; h = 22; etx = 2277; ety = 108; etiqueta = 'Operation' }

# Flags: caja con 4 celdas de 1 bit
$Global:Flags = @{
    n = 'FLG'; x = 1943; y = 72; w = 160; h = 52; etiqueta = 'Flags (Status Register)'; etx = 1943; ety = 53
    celdas = @('ZF', 'CF', 'SF', 'OF'); cx0 = 1949; cy = 92; cw = 34; ch = 26; gap = 4
}

# ALU: trapecio invertido con muesca en V (freeform)
$Global:Alu = @{ n = 'COP'; x = 2129; y = 72; w = 150; h = 128; etiqueta = 'ALU'; etx = 2191; ety = 53; chipW = 58; chipH = 28 }

function Global:PuntosAlu($a) {
    $x0 = [double]$a.x; $y0 = [double]$a.y
    $x1 = $x0 + [double]$a.w; $y1 = $y0 + [double]$a.h
    $xc = $x0 + [double]$a.w / 2; $mu = $y1 - 30
    # OJO: en PowerShell la coma liga más fuerte que la aritmética;
    # por eso cada coordenada va entre paréntesis o precomputada.
    return @(
        , @($x0, $y0)
        , @($x1, $y0)
        , @(($x1 - 18), $y1)
        , @(($xc + 16), $y1)
        , @($xc, $mu)
        , @(($xc - 16), $y1)
        , @(($x0 + 18), $y1)
    )
}

# --- ventana de memoria dentro de la RAM (8 filas, la 4ª = MAR) ----------
$Global:MEM_TABLA = @{
    x = 748; y = 860; hFila = 21; filas = 8; filaMar = 4
    cols = @(
        @{ n = 'D'; w = 44; titulo = 'Dir' }
        @{ n = 'H'; w = 38; titulo = 'Hex' }
        @{ n = 'B'; w = 92; titulo = 'Binario' }
    )
}
function Global:FilaY([int]$i) { return $Global:MEM_TABLA.y + ($i - 1) * $Global:MEM_TABLA.hFila }

# --- primitivas de memoria Read/Write: interfaz de la CPU con la memoria --
$Global:PanelPrim = @{ n = 'PRIM_BOX'; x = 1525; y = 440; w = 190; h = 112 }

# --- microprograma (memoria de control): fases, decodificador y lista ----
$Global:Fases = @(
    @{ n = 'FASE_FETCH';   t = 'FETCH';   x = 1171; color = $PAL.FASE_FETCH }
    @{ n = 'FASE_DECODE';  t = 'DECODE';  x = 1239; color = $PAL.FASE_DECODE }
    @{ n = 'FASE_EXECUTE'; t = 'EXECUTE'; x = 1307; color = $PAL.FASE_EXEC }
    @{ n = 'FASE_STORE';   t = 'STORE';   x = 1375; color = $PAL.FASE_STORE }
)
$Global:FaseGeo = @{ y = 54; w = 62; h = 28 }
$Global:PanelDecod = @{ n = 'PANEL_DECOD'; x = 1171; y = 90; w = 262; h = 50 }
$Global:ListaTitulo = @{ n = 'LBL_MICROPROG'; x = 1171; y = 146; w = 262; h = 20 }
# 15 filas: el microprograma mas largo (ADD AX, imm) tiene F1-F5, D1-D6, E1-E3 y S1
$Global:ListaMicro = @{ x = 1171; y = 168; w = 262; h = 17; sep = 19.2; n = 15 }

# --- narración y leyenda, en la zona de traza bajo el log ----------------
$Global:PanelNarracion = @{ n = 'PANEL_NARRA'; x = 2445; y = 404; w = 510; h = 118 }   # T49: sube para dar sitio a la leyenda

# --- etiquetas sueltas ----------------------------------------------------
$Global:Etiquetas = @(
    @{ n = 'LBL_MEMTIT'; x = 820;  y = 776; w = 100; h = 34; t = 'Memory (window at MAR)'; size = 10; bold = $false; color = '000000' }
    @{ n = 'LBL_REN1';   x = 2122; y = 310; w = 34;  h = 16; t = 'TMP 1';                size = 9;  bold = $false; color = '000000' }
    @{ n = 'LBL_REN2';   x = 2253; y = 310; w = 40;  h = 16; t = 'TMP 2';                size = 9;  bold = $false; color = '000000' }
    @{ n = 'LBL_BUSDAT'; x = 1915; y = 417; w = 170; h = 14; t = 'Internal data bus (8-bit)'; size = 8.5; bold = $true; color = '548235' }
    @{ n = 'LBL_BUSCTL'; x = 1735; y = 47;  w = 120; h = 13; t = 'control: flags → sequencer'; size = 7.5; bold = $false; color = '2F5597' }
    @{ n = 'LBL_LEYENDA_DIAG'; x = 2445; y = 528; w = 510; h = 48; t = 'Legend · buses: blue address · light blue virtual address · green data · purple control · orange = path in use · dashed = idle or reserved · amber = register just changed · navy = current value · tri-state: value = En, Ld, Z, X = collision'; size = 8.7; bold = $false; color = '6B7280' }
    @{ n = 'LBL_G_CAT';  x = 6;    y = 174; w = 52;  h = 14; t = 'editor';              size = 7;  bold = $false; color = '595959' }
    @{ n = 'LBL_G_ENS';  x = 6;    y = 404; w = 52;  h = 14; t = 'ensamblador';         size = 7;  bold = $false; color = '595959' }
)

# --- micro-palabra (T14): el panel de la Control word bajo el Sequencer ---
#   Una caja por bit del vector horizontal, 8 por fila, del bit 31 al 0
#   (los nombres, en el orden de ModControl), y debajo la palabra en hex y
#   binario (CW_HEX) y la vertical (CW_VERT). ModControl pinta cada bit en
#   cada micro-operación: naranja En, verde Ld, morado MEM/IO, azul la ALU.
#   La flecha baja del Sequencer al panel.
$Global:PanelControl = @{ n = 'PANEL_CW'; x = 1473; y = 228; w = 282; h = 170 }
$Global:ControlNombres = @('En_PC', 'Ld_PC', 'Ld_MAR', 'MEM_R', 'MEM_W', 'Ld_MDR', 'En_MDR', 'Ld_IR',
    'Ld_IRop', 'En_IR', 'Ld_TMP1', 'Ld_TMP2', 'SEL_A', 'SEL_B', 'ALU_OP2', 'ALU_OP1',
    'ALU_OP0', 'Ld_ALU', 'Ld_FLG', 'En_ALU', 'Ld_AX', 'En_AX', 'Ld_BX', 'En_BX',
    'Ld_CX', 'En_CX', 'Ld_DX', 'En_DX', 'IO_R', 'IO_W', 'En_KBD', 'Ld_LCD')
$Global:ControlBits = @{ x = 1478; y = 248; w = 33; h = 24; sepX = 1.5; sepY = 2; porFila = 8 }
$Global:ControlTextos = @(
    @{ n = 'CW_TITULO';  x = 1478; y = 231; w = 272; h = 14; size = 8;   bold = $true;  color = '2C4A7A'; t = 'Control word (micro-palabra) · 32 bits, 1 = active' }
    @{ n = 'CW_HEX';     x = 1478; y = 353; w = 272; h = 13; size = 7;   bold = $true;  color = '1F3864'; t = 'H 0x00000000 · 0000 0000 0000 0000 0000 0000 0000 0000' }
    @{ n = 'CW_VERT';    x = 1478; y = 367; w = 272; h = 13; size = 7;   bold = $false; color = '1F3864'; t = 'V 0x0000 = EMISOR -, DESTINO -, ALU -, MEM/IO 0000' }
    @{ n = 'CW_LEYENDA'; x = 1478; y = 382; w = 272; h = 12; size = 6.5; bold = $false; color = '6B7280'; t = 'orange En (drives) · green Ld (loads) · purple MEM/IO line · blue ALU' }
)
$Global:ControlFlecha = @{ n = 'CW_FLECHA'; pts = @(@(1645, 184), @(1645, 228)) }

# --- lámpara FAULT (EF-24): en la Unidad de Control, bajo el reloj --------
#   Gris («FAULT / none») mientras no hay fallo. Un fallo de ejecución la
#   enciende en rojo con la causa y la dirección (ModSecuenciador), y RESET,
#   LOAD y Power la apagan. Cabe en las vistas CPU y Demo, que encuadran
#   PANEL_UC.
$Global:LamparaFault = @{ n = 'FAULT_LAMP'; x = 1467; y = 160; w = 98; h = 60 }

# =====================================================================
#  CAMINOS RESERVADOS: puntos de conexión, guías y flujos
# =====================================================================
$Y_VA = $BusExterno.carriles[0].y      # dirección virtual (MAR -> MMU)
$Y_DIR = $BusExterno.carriles[1].y     # dirección física
$Y_DATR = $BusExterno.carriles[2].y    # datos: lectura (hacia la CPU)
$Y_DATW = $BusExterno.carriles[3].y    # datos: escritura (desde la CPU)
$Y_CTL = $BusExterno.carriles[4].y     # control

# Puntos de conexión con nombre. Los que caen sobre un carril se dibujan
# como un punto de enganche.
$Global:Conexiones = [ordered]@{
    C_MAR_VA = @(1775, $Y_VA);      C_MAR_ADDR = @(1811, $Y_DIR)
    C_MDR_DATR = @(2271, $Y_DATR);  C_MDR_DATW = @(2287, $Y_DATW)
    C_CW_CTL = @(1490, $Y_CTL)
    C_MMU_VA = @(1030, $Y_VA);      C_MMU_PA = @(960, $Y_DIR)
    C_SWAP_DATR = @(600, $Y_DATR);  C_SWAP_DATW = @(600, $Y_DATW)
    C_RAM_ADDR = @(795, $Y_DIR);    C_RAM_DATR = @(936, $Y_DATR);  C_RAM_DATW = @(946, $Y_DATW)
    C_RAM_CTL = @(1000, $Y_CTL)
    C_CACHE_A = @(1700, $Y_DIR);    C_CACHE_DATR = @(1740, $Y_DATR); C_CACHE_DATW = @(1740, $Y_DATW)
    C_CACHE_C = @(1780, $Y_CTL)
    C_KBD_A = @(2280, $Y_DIR);      C_KBD_D = @(2320, $Y_DATR);    C_KBD_C = @(2360, $Y_CTL)
    C_LCD_A = @(2060, $Y_DIR);      C_LCD_D = @(2072, $Y_DATW);    C_LCD_C = @(2084, $Y_CTL)
    C_L2_OUT = @(1980, 1080);       C_L2_L1I = @(1982, 820);       C_L2_L1D = @(1982, 920)
    C_CONS_KBD = @(2492, 880);      C_CAT_EDIT = @(4, 190);        C_ENS_SWAP = @(58, 420)
    C_TECLADO_KBD = @(2492, 935)
}

# Guías: el camino de cada flujo que la tarea dueña convertirá en aristas
# animadas. tipo = va | dir | dat | ctrl | flujo; punta = fin | ambas
$Global:Guias = @(
    @{ n = 'G_MAR_VA';    tipo = 'va';    punta = 'fin';   pts = @(@(1775, 531), @(1775, $Y_VA)) }
    @{ n = 'G_MMU_VA';    tipo = 'va';    punta = 'fin';   pts = @(@(1030, $Y_VA), @(1030, 562)) }
    @{ n = 'G_MMU_PA';    tipo = 'dir';   punta = 'fin';   pts = @(@(960, 562), @(960, $Y_DIR)) }
    @{ n = 'G_MMU_TABLA'; tipo = 'dir';   punta = 'ambas'; pts = @(@(870, 438), @(870, 422)) }
    @{ n = 'G_CW_CTL';    tipo = 'ctrl';  punta = 'fin';   pts = @(@(1490, 398), @(1490, $Y_CTL)) }
    @{ n = 'G_RAM_CTL';   tipo = 'ctrl';  punta = 'fin';   pts = @(@(1000, $Y_CTL), @(1000, 758)) }
    @{ n = 'G_CACHE_A';   tipo = 'dir';   punta = 'fin';   pts = @(@(1700, $Y_DIR), @(1700, 742)) }
    @{ n = 'G_CACHE_D';   tipo = 'dat';   punta = 'ambas'; pts = @(@(1740, $Y_DATR), @(1740, 742)) }
    @{ n = 'G_CACHE_C';   tipo = 'ctrl';  punta = 'fin';   pts = @(@(1780, $Y_CTL), @(1780, 742)) }
    @{ n = 'G_L2_L1I';    tipo = 'dat';   punta = 'fin';   pts = @(@(1980, 1080), @(1995, 1080), @(1995, 820), @(1982, 820)) }
    @{ n = 'G_L2_L1D';    tipo = 'dat';   punta = 'fin';   pts = @(@(1995, 920), @(1982, 920)) }
    # 766: el borde de la fila 39 en la hoja (filas de 15,75 pt); las puntas
    # quedan encima del título del teclado, sin taparlo
    @{ n = 'G_KBD_A';     tipo = 'dir';   punta = 'fin';   pts = @(@(2280, $Y_DIR), @(2280, 766)) }
    @{ n = 'G_KBD_D';     tipo = 'dat';   punta = 'ambas'; pts = @(@(2320, $Y_DATR), @(2320, 766)) }
    @{ n = 'G_KBD_C';     tipo = 'ctrl';  punta = 'fin';   pts = @(@(2360, $Y_CTL), @(2360, 766)) }
    @{ n = 'G_LCD_A';     tipo = 'dir';   punta = 'fin';   pts = @(@(2060, $Y_DIR), @(2060, 1140), @(2098, 1140)) }
    @{ n = 'G_LCD_D';     tipo = 'dat';   punta = 'fin';   pts = @(@(2072, $Y_DATW), @(2072, 1100), @(2098, 1100)) }
    @{ n = 'G_LCD_C';     tipo = 'ctrl';  punta = 'fin';   pts = @(@(2084, $Y_CTL), @(2084, 1060), @(2098, 1060)) }
    @{ n = 'G_CONS_KBD';  tipo = 'flujo'; punta = 'fin';   pts = @(@(2518, 880), @(2492, 880)) }
    # teclado en pantalla -> cola (T51): sube por el pasillo entre el LCD y la
    # consola. 1220 es el borde de la fila 62 en la hoja, cuyas filas miden
    # 15,75 pt y no 16: así la flecha sale del borde del panel, no de su título
    @{ n = 'G_TECLADO_KBD'; tipo = 'flujo'; punta = 'fin'; pts = @(@(2505, 1220), @(2505, 935), @(2492, 935)) }
    @{ n = 'G_CAT_EDIT';  tipo = 'flujo'; punta = 'fin';   pts = @(@(58, 190), @(4, 190)) }
    @{ n = 'G_ENS_SWAP';  tipo = 'flujo'; punta = 'fin';   pts = @(@(4, 420), @(58, 420)) }
)

# Flujos del enunciado: por dónde pasan y qué tarea los anima. Nada se
# mueve sin un camino dibujado; puntos = nodos o conexiones del camino.
$Global:Flujos = @(
    @{ n = 'Instruction fetch';   ruta = 'PC → MAR → MMU → L1I → L2 → RAM → MDR → IR'; tareas = 'T12, T19, T23'
       puntos = @('P_PC_ADDR', 'C_MAR_VA', 'C_MMU_VA', 'C_MMU_PA', 'C_CACHE_A', 'C_L2_L1I', 'C_RAM_ADDR', 'C_RAM_DATR', 'C_MDR_DATR', 'P_MDR_BUS', 'P_IR_BUS') }
    @{ n = 'Data read and write'; ruta = 'MAR → MMU → L1D → L2 → RAM ↔ MDR'; tareas = 'T12, T19, T23'
       puntos = @('C_MAR_VA', 'C_MMU_VA', 'C_MMU_PA', 'C_CACHE_A', 'C_CACHE_DATR', 'C_CACHE_DATW', 'C_L2_L1D', 'C_RAM_DATR', 'C_RAM_DATW', 'C_MDR_DATR', 'C_MDR_DATW') }
    @{ n = 'Line fill';           ruta = 'RAM → L2 → L1I or L1D (8 B)'; tareas = 'T24'
       puntos = @('C_RAM_DATR', 'C_CACHE_DATR', 'C_L2_OUT', 'C_L2_L1I', 'C_L2_L1D') }
    @{ n = 'Page fault';          ruta = 'swap → RAM frame (32 B); dirty victim RAM → swap'; tareas = 'T20'
       puntos = @('C_SWAP_DATR', 'C_SWAP_DATW', 'C_RAM_DATR', 'C_RAM_DATW') }
    @{ n = 'Program load';        ruta = 'catalog → editor and assembler → swap pages'; tareas = 'T21, T28'
       puntos = @('C_CAT_EDIT', 'C_ENS_SWAP') }
    @{ n = 'IN';                  ruta = 'keyboard queue → En_KBD → data bus → MDR → register'; tareas = 'T25, T27'
       puntos = @('C_KBD_A', 'C_KBD_C', 'C_KBD_D', 'C_MDR_DATR') }
    @{ n = 'OUT';                 ruta = 'register → MDR → data bus → Ld_LCD → video buffer → LCD'; tareas = 'T26, T27'
       puntos = @('C_MDR_DATW', 'C_LCD_A', 'C_LCD_C', 'C_LCD_D') }
    @{ n = 'Console typing';      ruta = 'console → keyboard queue'; tareas = 'T44'
       puntos = @('C_CONS_KBD') }
    @{ n = 'On-screen keyboard';  ruta = 'on-screen keys → keyboard queue'; tareas = 'T51'
       puntos = @('C_TECLADO_KBD') }
    @{ n = 'Control word';        ruta = 'control unit → control lines MEM_R, MEM_W, IO_R, IO_W, CLK'; tareas = 'T12, T14'
       puntos = @('C_CW_CTL', 'C_RAM_CTL', 'C_CACHE_C', 'C_KBD_C', 'C_LCD_C') }
)

# =====================================================================
#  GRAFO DEL CABLEADO ANIMADO
# =====================================================================
$BY = 436   # altura del bus interno de datos

$Global:Nodos = [ordered]@{
    # --- control / direcciones ---
    P_PC_ADDR = @(1809, 310);  P_MAR_IN_PC = @(1809, 482)
    P_IR_ADDR = @(1767, 223);  P_MAR_IN_IR = @(1767, 482)
    # [BX] (EF-22): BX sale por la izquierda de su borde superior y entra en
    # el MAR a la derecha de la entrada del PC; el tramo horizontal pasa
    # bajo el bus interno y cruza el ramal de AX
    P_BX_ADDR = @(1991, 482);  P_MAR_IN_BX = @(1823, 482)
    P_MAR_OUT = @(1811, 531);  P_SEL_IN = @(795, 778)
    P_SEL_OUT = @(732, 822);   P_MEM_IN = @(746, 933.5)
    P_MEM_OUT = @(924, 928.5); P_MDR_IN_MEM = @(2271, 531)
    P_MDR_OUT_MEM = @(2287, 531); P_MEM_WR = @(924, 938.5)
    P_IR_DEC = @(1824, 174);   P_DEC_IN = @(1824, 136)
    P_DEC_SEC = @(1753, 110);  P_SEC_IN = @(1719, 110)
    P_FLG_SEC = @(1941, 84);   P_SEC_TOP = @(1697, 84)
    # --- UAL ---
    P_ALU_FLG = @(2130, 98);   P_FLG_IN = @(2105, 98)
    P_REN1_OUT = @(2158, 280); P_ALU_A = @(2158, 202)
    P_REN2_OUT = @(2250, 280); P_ALU_B = @(2250, 202)
    # selectores: entrada de abajo (TMP), entrada lateral (PC o 1) y salida
    P_MUXA_IN = @(2158, 254);  P_MUXA_L = @(2139, 241);  P_MUXA_OUT = @(2158, 228)
    P_MUXB_IN = @(2250, 254);  P_MUXB_R = @(2269, 241);  P_MUXB_OUT = @(2250, 228)
    P_UNO = @(2291, 241);      P_PC_OPA = @(1853, 274)
    P_OP_CHIP = @(2283, 135);  P_ALU_OPIN = @(2271, 135)
    # --- puertos sobre el bus de datos ---
    P_PC_BUS = @(1839, 310);   P_IR_BUS = @(1885, 223)
    P_AX = @(1929, 482);       P_BX = @(2017, 482)
    # el puerto de CX va a la izquierda del centro: en el centro (2105)
    # seguiría en línea recta el ramal de la ALU, que baja por 2104
    P_CX = @(2089, 482);       P_DX = @(2193, 482)
    P_ALU_OUT = @(2141, 174);  P_MDR_BUS = @(2319, 482)
    P_REN1_IN = @(2158, 308);  P_REN2_IN = @(2250, 308)
    # --- uniones del bus de datos (ordenadas de izquierda a derecha) ---
    J_PC = @(1839, $BY); J_IR = @(1885, $BY); J_AX = @(1929, $BY); J_BX = @(2017, $BY)
    J_CX = @(2089, $BY); J_ALU = @(2104, $BY); J_REN1 = @(2158, $BY); J_DX = @(2193, $BY)
    J_REN2 = @(2250, $BY); J_MDR = @(2319, $BY)
}

#   n = nombre de la forma;  a -> b = sentido en que se dibuja
#   codos = puntos intermedios;  tipo = dir | dat | ctrl
$Global:Aristas = @(
    @{ n = 'E_PC_MAR';  a = 'P_PC_ADDR';  b = 'P_MAR_IN_PC';  codos = @();             tipo = 'dir' }
    @{ n = 'E_IR_MAR';  a = 'P_IR_ADDR';  b = 'P_MAR_IN_IR';  codos = @();             tipo = 'dir' }
    @{ n = 'E_BX_MAR';  a = 'P_BX_ADDR';  b = 'P_MAR_IN_BX';  codos = @(@(1991, 470), @(1823, 470)); tipo = 'dir' }
    # MAR y MDR salen de la CPU por los carriles del bus externo. Hasta T19
    # la dirección va directa a la RAM (traducción identidad); la guía
    # G_MAR_VA marca el camino que tomará por la MMU.
    @{ n = 'E_MAR_SEL'; a = 'P_MAR_OUT';  b = 'P_SEL_IN';     codos = @(@(1811, $Y_DIR), @(795, $Y_DIR)); tipo = 'dir' }
    @{ n = 'E_SEL_MEM'; a = 'P_SEL_OUT';  b = 'P_MEM_IN';     codos = @(, @(732, 933.5)); tipo = 'dir' }
    @{ n = 'E_MEM_MDR'; a = 'P_MEM_OUT';  b = 'P_MDR_IN_MEM'; codos = @(@(936, 928.5), @(936, $Y_DATR), @(2271, $Y_DATR)); tipo = 'dat' }
    @{ n = 'E_MDR_MEM'; a = 'P_MDR_OUT_MEM'; b = 'P_MEM_WR';  codos = @(@(2287, $Y_DATW), @(946, $Y_DATW), @(946, 938.5)); tipo = 'dat' }
    @{ n = 'E_IR_DEC';  a = 'P_IR_DEC';   b = 'P_DEC_IN';     codos = @();             tipo = 'dat' }
    @{ n = 'E_DEC_SEC'; a = 'P_DEC_SEC';  b = 'P_SEC_IN';     codos = @();             tipo = 'ctrl' }
    @{ n = 'E_FLG_SEC'; a = 'P_FLG_SEC';  b = 'P_SEC_TOP';    codos = @(@(1919, 84), @(1919, 62), @(1697, 62)); tipo = 'ctrl' }
    @{ n = 'E_ALU_FLG'; a = 'P_ALU_FLG';  b = 'P_FLG_IN';     codos = @();             tipo = 'dat' }
    # --- operandos de la ALU: TMP -> selector -> ALU, PC -> selector 1, 1 -> selector 2 ---
    @{ n = 'E_REN1_MUXA'; a = 'P_REN1_OUT'; b = 'P_MUXA_IN';  codos = @();             tipo = 'dat' }
    @{ n = 'E_MUXA_ALU';  a = 'P_MUXA_OUT'; b = 'P_ALU_A';    codos = @();             tipo = 'dat' }
    @{ n = 'E_PC_MUXA';   a = 'P_PC_OPA';   b = 'P_MUXA_L';   codos = @(@(1871, 274), @(1871, 241)); tipo = 'dat' }
    @{ n = 'E_REN2_MUXB'; a = 'P_REN2_OUT'; b = 'P_MUXB_IN';  codos = @();             tipo = 'dat' }
    @{ n = 'E_MUXB_ALU';  a = 'P_MUXB_OUT'; b = 'P_ALU_B';    codos = @();             tipo = 'dat' }
    @{ n = 'E_UNO_MUXB';  a = 'P_UNO';      b = 'P_MUXB_R';   codos = @();             tipo = 'dat' }
    # senal Operation del Sequencer a la ALU
    @{ n = 'E_OP_ALU';    a = 'P_OP_CHIP';  b = 'P_ALU_OPIN'; codos = @();             tipo = 'ctrl' }
    # --- ramales (puerto <-> bus) ---
    @{ n = 'E_S_PC';   a = 'P_PC_BUS';  b = 'J_PC';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_IR';   a = 'P_IR_BUS';  b = 'J_IR';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_AX';   a = 'P_AX';      b = 'J_AX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_BX';   a = 'P_BX';      b = 'J_BX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_CX';   a = 'P_CX';      b = 'J_CX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_DX';   a = 'P_DX';      b = 'J_DX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_ALU';  a = 'P_ALU_OUT'; b = 'J_ALU';  codos = @(, @(2104, 174)); tipo = 'dat' }
    @{ n = 'E_S_MDR';  a = 'P_MDR_BUS'; b = 'J_MDR';  codos = @(); tipo = 'dat' }
    @{ n = 'E_S_REN1'; a = 'J_REN1';    b = 'P_REN1_IN'; codos = @(); tipo = 'dat' }
    @{ n = 'E_S_REN2'; a = 'J_REN2';    b = 'P_REN2_IN'; codos = @(); tipo = 'dat' }
    # --- tramos del bus interno ---
    @{ n = 'E_B_PC_IR';    a = 'J_PC';   b = 'J_IR';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_IR_AX';    a = 'J_IR';   b = 'J_AX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_AX_BX';    a = 'J_AX';   b = 'J_BX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_BX_CX';    a = 'J_BX';   b = 'J_CX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_CX_ALU';   a = 'J_CX';   b = 'J_ALU';  codos = @(); tipo = 'dat' }
    @{ n = 'E_B_ALU_REN1'; a = 'J_ALU';  b = 'J_REN1'; codos = @(); tipo = 'dat' }
    @{ n = 'E_B_REN1_DX';  a = 'J_REN1'; b = 'J_DX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_DX_REN2';  a = 'J_DX';   b = 'J_REN2'; codos = @(); tipo = 'dat' }
    @{ n = 'E_B_REN2_MDR'; a = 'J_REN2'; b = 'J_MDR';  codos = @(); tipo = 'dat' }
)

# Rutas punto a punto (control, direcciones, memoria y UAL)
$Global:RutasFijas = [ordered]@{
    'PC>MAR'   = @('P_PC_ADDR', 'P_MAR_IN_PC')
    'IR>MAR'   = @('P_IR_ADDR', 'P_MAR_IN_IR')
    'BX>MAR'   = @('P_BX_ADDR', 'P_MAR_IN_BX')       # LOAD reg, [BX] y STORE [BX], reg (EF-22)
    'MAR>SEL'  = @('P_MAR_OUT', 'P_SEL_IN')
    'SEL>MEM'  = @('P_SEL_OUT', 'P_MEM_IN')
    'MEM>MDR'  = @('P_MEM_OUT', 'P_MDR_IN_MEM')
    'MDR>MEM'  = @('P_MDR_OUT_MEM', 'P_MEM_WR')
    'IR>DEC'   = @('P_IR_DEC', 'P_DEC_IN')
    'DEC>SEC'  = @('P_DEC_SEC', 'P_SEC_IN')
    'FLG>SEC'  = @('P_FLG_SEC', 'P_SEC_TOP')
    'ALU>FLG'  = @('P_ALU_FLG', 'P_FLG_IN')
    # operandos: cada ruta cruza su selector por la entrada elegida
    'REN1>ALU' = @('P_REN1_OUT', 'P_MUXA_IN', 'P_MUXA_OUT', 'P_ALU_A')
    'PC>ALU'   = @('P_PC_OPA', 'P_MUXA_L', 'P_MUXA_OUT', 'P_ALU_A')
    'REN2>ALU' = @('P_REN2_OUT', 'P_MUXB_IN', 'P_MUXB_OUT', 'P_ALU_B')
    'UNO>ALU'  = @('P_UNO', 'P_MUXB_R', 'P_MUXB_OUT', 'P_ALU_B')
    'OP>ALU'   = @('P_OP_CHIP', 'P_ALU_OPIN')
}

# Componentes enganchados al bus de datos: puerto, unión y papel
#   rol: E = solo escribe en el bus, L = solo lee, EL = ambos
$Global:EnBus = [ordered]@{
    PC   = @{ p = 'P_PC_BUS';  j = 'J_PC';   rol = 'EL' }
    IR   = @{ p = 'P_IR_BUS';  j = 'J_IR';   rol = 'EL' }
    AX   = @{ p = 'P_AX';      j = 'J_AX';   rol = 'EL' }
    BX   = @{ p = 'P_BX';      j = 'J_BX';   rol = 'EL' }
    CX   = @{ p = 'P_CX';      j = 'J_CX';   rol = 'EL' }
    DX   = @{ p = 'P_DX';      j = 'J_DX';   rol = 'EL' }
    ALU  = @{ p = 'P_ALU_OUT'; j = 'J_ALU';  rol = 'E' }
    MDR  = @{ p = 'P_MDR_BUS'; j = 'J_MDR';  rol = 'EL' }
    REN1 = @{ p = 'P_REN1_IN'; j = 'J_REN1'; rol = 'L' }
    REN2 = @{ p = 'P_REN2_IN'; j = 'J_REN2'; rol = 'L' }
}
$Global:OrdenBus = @('J_PC', 'J_IR', 'J_AX', 'J_BX', 'J_CX', 'J_ALU', 'J_REN1', 'J_DX', 'J_REN2', 'J_MDR')

# Todas las rutas: fijas + todas las combinaciones del bus de datos
function Global:TodasLasRutas {
    $r = [ordered]@{}
    foreach ($k in $Global:RutasFijas.Keys) { $r[$k] = $Global:RutasFijas[$k] }
    foreach ($o in $Global:EnBus.Keys) {
        if ($Global:EnBus[$o].rol -notmatch 'E') { continue }
        foreach ($d in $Global:EnBus.Keys) {
            if ($d -eq $o -or $Global:EnBus[$d].rol -notmatch 'L') { continue }
            $io = [array]::IndexOf($Global:OrdenBus, $Global:EnBus[$o].j)
            $id = [array]::IndexOf($Global:OrdenBus, $Global:EnBus[$d].j)
            $paso = if ($id -gt $io) { 1 } else { -1 }
            $seq = @($Global:EnBus[$o].p)
            for ($k = $io; $k -ne ($id + $paso); $k += $paso) { $seq += $Global:OrdenBus[$k] }
            $seq += $Global:EnBus[$d].p
            $r["$o>$d"] = $seq
        }
    }
    return $r
}

# Pasos por DENTRO de un selector: la ruta cruza el multiplexor sin arista
# dibujada (el dato viajero pasa por dentro; el selector se ilumina desde VBA)
$Global:PasosInternos = @('P_MUXA_IN|P_MUXA_OUT', 'P_MUXA_L|P_MUXA_OUT', 'P_MUXB_IN|P_MUXB_OUT', 'P_MUXB_R|P_MUXB_OUT')
function Global:EsPasoInterno([string]$u, [string]$v) {
    return ($Global:PasosInternos -contains "$u|$v") -or ($Global:PasosInternos -contains "$v|$u")
}

# Busca la arista entre dos nodos y el sentido (+1 = a->b, -1 = b->a)
function Global:AristaEntre([string]$u, [string]$v) {
    foreach ($e in $Global:Aristas) {
        if ($e.a -eq $u -and $e.b -eq $v) { return @{ e = $e; dir = 1 } }
        if ($e.a -eq $v -and $e.b -eq $u) { return @{ e = $e; dir = -1 } }
    }
    throw "No hay arista entre $u y $v"
}

# Puntos de una arista en el sentido pedido
function Global:PuntosArista($e, [int]$dir) {
    $pts = @(, $Global:Nodos[$e.a])
    foreach ($c in $e.codos) { $pts += , $c }
    $pts += , $Global:Nodos[$e.b]
    if ($dir -lt 0) { [array]::Reverse($pts) }
    return , $pts
}

# Puntas de flecha en reposo: en el extremo que es PUERTO destino de
# alguna ruta. Los ramales de componentes bidireccionales llevan doble
# punta, como en los diagramas de bloques clásicos.
function Global:PuntasReposo {
    $rutas = TodasLasRutas
    $res = @{}
    foreach ($e in $Global:Aristas) { $res[$e.n] = @{ ini = $false; fin = $false } }
    foreach ($id in $rutas.Keys) {
        $seq = $rutas[$id]
        $u = $seq[$seq.Count - 2]; $v = $seq[$seq.Count - 1]
        $ae = AristaEntre $u $v
        if ($ae.dir -gt 0) { $res[$ae.e.n].fin = $true } else { $res[$ae.e.n].ini = $true }
    }
    foreach ($c in $Global:EnBus.Keys) {
        $ae = AristaEntre $Global:EnBus[$c].p $Global:EnBus[$c].j
        switch ($Global:EnBus[$c].rol) {
            'EL' { $res[$ae.e.n].ini = $true; $res[$ae.e.n].fin = $true }
            # solo escribe: la punta va hacia el bus (extremo de la unión)
            'E'  { if ($ae.dir -gt 0) { $res[$ae.e.n].fin = $true } else { $res[$ae.e.n].ini = $true } }
        }
    }
    return $res
}
