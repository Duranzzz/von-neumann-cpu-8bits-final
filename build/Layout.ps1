# =====================================================================
#  Layout.ps1 - Fuente única de verdad del DIAGRAMA de la CPU.
#
#  Coordenadas en el sistema de la lámina (LAM_W x LAM_H). El generador
#  las escala y desplaza para encajarlas en la hoja.
#
#  Vista de sistema (T06): la CPU arriba, en una caja que agrupa el
#  microprograma, la Control Unit, la ALU, el bus interno, MAR, los
#  registros y MDR; debajo el bus externo (direcciones, datos y control)
#  y colgando de él la E/S y la jerarquía de memoria en su orden:
#  MMU -> cachés -> RAM -> swap. Las zonas RES_* son regiones reservadas
#  para las tareas que las llenarán; cada una dice su tarea.
#
#  El cableado se modela como un GRAFO:
#    - NODOS    puntos con nombre: puertos (borde de un componente) o
#               uniones (junctions) sobre el bus interno de datos.
#    - ARISTAS  polilínea entre dos nodos (con codos opcionales). Cada
#               arista es una forma en Excel que se ilumina.
#    - RUTAS    secuencia de nodos que recorre un dato. Las del bus de
#               datos se generan solas (cualquier origen -> destino).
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
    BUS_DIR = '2E75B6'; BUS_DAT = '548235'
    VAL_FILL = '1E3A5F'; VAL_LINE = '12263F'; VAL_TEXT = 'FFFFFF'
    FLASH = 'FFC000'
    TXT = '000000'; TXT_TENUE = '7F7F7F'; FONDO = 'FFFFFF'
    PANEL_FILL = 'F4F6FA'; PASO_ON = 'ED7D31'
    FASE_OFF = 'E7E6E6'; FASE_FETCH = '5B9BD5'; FASE_DECODE = 'FFC000'
    FASE_EXEC = '8E7CC3'; FASE_STORE = '70AD47'
    FLAG_ON = '1E3A5F'; FLAG_OFF = 'FFFFFF'
    # vista de sistema (T06): caja de la CPU, bus externo y subsistemas
    CPU_FILL = 'F8FAFD'; CPU_LINE = '44546A'
    MICRO_FILL = 'EEF3FA'
    BUSX_FILL = 'F7F8FA'; BUSX_LINE = 'C9CED6'; BUS_CTRL = '7B61A8'
    IO_FILL = 'E8F3E1'; IO_LINE = 'A9D18E'
    MMU_FILL = 'E1F0F4'; MMU_LINE = '8FC1D0'
    CACHE_FILL = 'FFF5D6'; CACHE_LINE = 'E6C35C'
    SWAP_FILL = 'EFEFEF'; SWAP_LINE = 'B4B4B4'
    RES_LINE = '9E9E9E'; RES_TXT = '7F7F7F'
}

$Global:LAM_W = 1260
$Global:LAM_H = 924

# --- bloques -------------------------------------------------------------
#   orden = capas: la caja de la CPU va primero, debajo de sus unidades
#   tc = color del título
$Global:Paneles = @(
    @{ n = 'PANEL_CPU';   x = 20;   y = 18;  w = 1220; h = 456; fill = $PAL.CPU_FILL;   line = $PAL.CPU_LINE;   titulo = 'CPU'; tc = '2B3441'; grosor = 1.5 }
    @{ n = 'PANEL_MICRO'; x = 36;   y = 44;  w = 282;  h = 414; fill = $PAL.MICRO_FILL; line = $PAL.UC_LINE;    titulo = ''; tc = '2C4A7A' }
    @{ n = 'PANEL_UC';    x = 330;  y = 44;  w = 458;  h = 288; fill = $PAL.UC_FILL;    line = $PAL.UC_LINE;    titulo = 'Control Unit'; tc = '2C4A7A' }
    @{ n = 'PANEL_UAL';   x = 800;  y = 44;  w = 424;  h = 288; fill = $PAL.UAL_FILL;   line = $PAL.UAL_LINE;   titulo = 'Arithmetic Logic Unit (ALU)'; tc = '5B3F99' }
    @{ n = 'PANEL_BUSX';  x = 20;   y = 482; w = 1220; h = 66;  fill = $PAL.BUSX_FILL;  line = $PAL.BUSX_LINE;  titulo = ''; tc = '404040' }
    @{ n = 'PANEL_IO';    x = 20;   y = 575; w = 232;  h = 265; fill = $PAL.IO_FILL;    line = $PAL.IO_LINE;    titulo = 'Input / Output'; tc = '3F6B2A' }
    @{ n = 'PANEL_MMU';   x = 268;  y = 575; w = 240;  h = 265; fill = $PAL.MMU_FILL;   line = $PAL.MMU_LINE;   titulo = 'Virtual memory (MMU)'; tc = '1F6377' }
    @{ n = 'PANEL_CACHE'; x = 524;  y = 575; w = 240;  h = 265; fill = $PAL.CACHE_FILL; line = $PAL.CACHE_LINE; titulo = 'Cache hierarchy'; tc = '7F6000' }
    @{ n = 'PANEL_MEM';   x = 780;  y = 575; w = 232;  h = 265; fill = $PAL.MEM_FILL;   line = $PAL.MEM_LINE;   titulo = 'Main memory (RAM)'; tc = '8C4526' }
    @{ n = 'PANEL_SWAP';  x = 1038; y = 575; w = 202;  h = 265; fill = $PAL.SWAP_FILL;  line = $PAL.SWAP_LINE;  titulo = 'Disk (swap)'; tc = '595959' }
)

# --- regiones reservadas para las tareas que las llenarán ----------------
#   Recuadro discontinuo con el nombre del bloque y su tarea. La tarea
#   sustituye su recuadro por el contenido real dentro de esa región.
$Global:Reservas = @(
    @{ n = 'RES_CW';    x = 348;  y = 226; w = 262; h = 96;  t = 'Control word · micro-palabra (T14)' }
    @{ n = 'RES_CXDX';  x = 942;  y = 400; w = 168; h = 38;  t = 'CX · DX (T09)' }
    @{ n = 'RES_KBD';   x = 32;   y = 590; w = 208; h = 112; t = 'Keyboard · 8-byte queue (T25)' }
    @{ n = 'RES_LCD';   x = 32;   y = 716; w = 208; h = 112; t = 'LCD 8×1 · video buffer (T26)' }
    @{ n = 'RES_MMU';   x = 280;  y = 590; w = 216; h = 58;  t = 'MMU · VA → PA (T19)' }
    @{ n = 'RES_TABLA'; x = 280;  y = 660; w = 216; h = 168; t = 'Frame table · 16 entries (T18)' }
    @{ n = 'RES_L1I';   x = 536;  y = 590; w = 216; h = 50;  t = 'L1I · 1 line × 8 B (T24)' }
    @{ n = 'RES_L1D';   x = 536;  y = 652; w = 216; h = 50;  t = 'L1D · 1 line × 8 B (T24)' }
    @{ n = 'RES_L2';    x = 536;  y = 714; w = 216; h = 114; t = 'L2 · 4 lines × 8 B (T24)' }
    @{ n = 'RES_SWAP';  x = 1050; y = 590; w = 178; h = 238; t = 'Swap area · 16 pages × 32 B (T16)' }
)

# --- bus externo (reservado para T12; la micro-palabra, T14) -------------
#   Carriles guía de lado a lado. Las rutas de memoria del Primer Parcial
#   (MAR -> Selector, RAM <-> MDR) ya viajan por ellos.
$Global:BusExterno = @{
    x0 = 20; x1 = 1240
    carriles = @(
        @{ n = 'BUSX_DIR';  y = 496; color = $PAL.BUS_DIR; t = 'Address bus' }
        @{ n = 'BUSX_DATR'; y = 512; color = $PAL.BUS_DAT; t = 'Data bus (read · write)' }
        @{ n = 'BUSX_DATW'; y = 520; color = $PAL.BUS_DAT; t = '' }
        @{ n = 'BUSX_CTL';  y = 536; color = $PAL.BUS_CTRL; t = 'Control bus · MEM_R · MEM_W · IO_R · IO_W · CLK' }
    )
    # a la izquierda de la bajada de MAR: los tramos verticales no la cruzan
    nota = @{ x = 330; y = 484; w = 310; t = 'External bus · reserved: T12 buses, T14 control word' }
}

# --- registros y bloques funcionales -------------------------------------
#   etiqueta encima de la caja (debajo en la fila inferior de la CPU);
#   chip = ancho del chip de valor (0 = sin chip);
#   etw / eta = ancho y alineación de la etiqueta (1 izquierda, 2 centro, 3 derecha)
$Global:Cajas = @(
    @{ n = 'RELOJ'; x = 348;  y = 100; w = 67;  h = 49; etiqueta = 'Clock';          etx = 358;  ety = 80;  chip = 58 }
    @{ n = 'SEC';   x = 450;  y = 84;  w = 140; h = 98; etiqueta = 'Sequencer';      etx = 462;  ety = 64;  chip = 0 }
    @{ n = 'DEC';   x = 630;  y = 84;  w = 138; h = 48; etiqueta = 'Decoder';        etx = 630;  ety = 64;  chip = 126 }
    @{ n = 'IR';    x = 630;  y = 172; w = 138; h = 47; etiqueta = 'IR';             etx = 630;  ety = 152; chip = 96 }
    @{ n = 'PC';    x = 670;  y = 260; w = 56;  h = 46; etiqueta = 'PC';             etx = 658;  ety = 240; chip = 46 }

    @{ n = 'REN1';  x = 996;  y = 278; w = 74;  h = 28; etiqueta = '';               etx = 0;    ety = 0;   chip = 66 }
    @{ n = 'REN2';  x = 1088; y = 278; w = 74;  h = 28; etiqueta = '';               etx = 0;    ety = 0;   chip = 66 }

    # fila inferior de la CPU, bajo el bus interno: MAR, registros y MDR.
    # Las etiquetas de MAR y MDR se apartan de sus salidas al bus externo.
    @{ n = 'MAR';   x = 604;  y = 400; w = 104; h = 45; etiqueta = 'MAR';              etx = 604;  ety = 447; chip = 62; etw = 104; eta = 1 }
    @{ n = 'AX';    x = 766;  y = 400; w = 76;  h = 38; etiqueta = 'AX (Accumulator)'; etx = 744;  ety = 440; chip = 70; etw = 120; eta = 2 }
    @{ n = 'BX';    x = 854;  y = 400; w = 76;  h = 38; etiqueta = 'BX';               etx = 854;  ety = 440; chip = 70; etw = 76;  eta = 2 }
    @{ n = 'MDR';   x = 1122; y = 400; w = 96;  h = 45; etiqueta = 'MDR';              etx = 1122; ety = 447; chip = 80; etw = 96;  eta = 3 }

    @{ n = 'SEL';   x = 794;  y = 600; w = 90;  h = 40; etiqueta = 'Selector';       etx = 794;  ety = 582; chip = 62 }
)

# constante "1": entrada del selector del operando 2. La usan INC, DEC y el
# PC + 1 de la busqueda, que tambien lo calcula la ALU (no hay incrementador)
$Global:CajaUno = @{ n = 'UNO'; x = 1166; y = 227; w = 24; h = 24; t = '1' }

# Selectores de operando (multiplexores) a la entrada de la ALU. El Sequencer
# elige que entra en cada una: Operand 1 = TMP1 o PC; Operand 2 = TMP2 o 1.
#   cx = centro; la base (entradas) va abajo y el lado corto (salida) arriba
$Global:Muxes = @(
    @{ n = 'MUXA'; cx = 1033; y0 = 226; y1 = 252; mediaArriba = 13; mediaAbajo = 25; t = 'Op 1' }
    @{ n = 'MUXB'; cx = 1125; y0 = 226; y1 = 252; mediaArriba = 13; mediaAbajo = 25; t = 'Op 2' }
)
# Operation: la senal de control con la que el Sequencer elige la operacion de
# la ALU (ADD, SUB, INC, DEC, AND, OR, XOR, NOT)
$Global:ChipOperacion = @{ n = 'VAL_ALUOP'; x = 1158; y = 122; w = 48; h = 22; etx = 1152; ety = 106; etiqueta = 'Operation' }

# Flags: caja con 4 celdas de 1 bit
$Global:Flags = @{
    n = 'FLG'; x = 818; y = 70; w = 160; h = 52; etiqueta = 'Flags (Status Register)'; etx = 818; ety = 51
    celdas = @('ZF', 'CF', 'SF', 'OF'); cx0 = 824; cy = 90; cw = 34; ch = 26; gap = 4
}

# ALU: trapecio invertido con muesca en V (freeform)
$Global:Alu = @{ n = 'COP'; x = 1004; y = 70; w = 150; h = 128; etiqueta = 'ALU'; etx = 1066; ety = 51; chipW = 58; chipH = 28 }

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
    x = 824; y = 664; hFila = 21; filas = 8; filaMar = 4
    cols = @(
        @{ n = 'D'; w = 46; titulo = 'Dir' }
        @{ n = 'H'; w = 40; titulo = 'Hex' }
        @{ n = 'B'; w = 96; titulo = 'Binario' }
    )
}
function Global:FilaY([int]$i) { return $Global:MEM_TABLA.y + ($i - 1) * $Global:MEM_TABLA.hFila }

# --- primitivas de memoria Read/Write: interfaz de la CPU con la memoria --
$Global:PanelPrim = @{ n = 'PRIM_BOX'; x = 346; y = 344; w = 240; h = 112 }

# --- microprograma (memoria de control): fases, decodificador y lista ----
$Global:Fases = @(
    @{ n = 'FASE_FETCH';   t = 'FETCH';   x = 46;  color = $PAL.FASE_FETCH }
    @{ n = 'FASE_DECODE';  t = 'DECODE';  x = 114; color = $PAL.FASE_DECODE }
    @{ n = 'FASE_EXECUTE'; t = 'EXECUTE'; x = 182; color = $PAL.FASE_EXEC }
    @{ n = 'FASE_STORE';   t = 'STORE';   x = 250; color = $PAL.FASE_STORE }
)
$Global:FaseGeo = @{ y = 52; w = 62; h = 28 }
$Global:PanelDecod = @{ n = 'PANEL_DECOD'; x = 46; y = 88; w = 262; h = 50 }
$Global:ListaTitulo = @{ n = 'LBL_MICROPROG'; x = 46; y = 144; w = 262; h = 20 }
# 15 filas: el microprograma mas largo (ADD AX, imm) tiene F1-F5, D1-D6, E1-E3 y S1
$Global:ListaMicro = @{ x = 46; y = 166; w = 262; h = 17; sep = 19.2; n = 15 }

# --- narración bajo el diagrama ------------------------------------------
$Global:PanelNarracion = @{ n = 'PANEL_NARRA'; x = 20; y = 852; w = 1220; h = 60 }

# --- etiquetas sueltas ----------------------------------------------------
$Global:Etiquetas = @(
    @{ n = 'LBL_MEMTIT'; x = 896;  y = 598; w = 110; h = 34; t = 'Memory (window at MAR)'; size = 10; bold = $false; color = '000000' }
    @{ n = 'LBL_REN1';   x = 997;  y = 308; w = 34;  h = 16; t = 'TMP 1';                size = 9;  bold = $false; color = '000000' }
    @{ n = 'LBL_REN2';   x = 1128; y = 308; w = 40;  h = 16; t = 'TMP 2';                size = 9;  bold = $false; color = '000000' }
    @{ n = 'LBL_BUSDAT'; x = 790;  y = 337; w = 170; h = 14; t = 'Internal data bus (8-bit)'; size = 8.5; bold = $true; color = '548235' }
    @{ n = 'LBL_BUSCTL'; x = 610;  y = 45;  w = 120; h = 13; t = 'control: flags → sequencer'; size = 7.5; bold = $false; color = '2F5597' }
)

# --- micro-órdenes del secuenciador hacia la micro-palabra (RES_CW) ------
$Global:MicroFlechas = @()
for ($i = 0; $i -lt 8; $i++) {
    $mx = 462 + $i * 16.5
    $Global:MicroFlechas += , @{ n = "MICRO_$i"; pts = @(@($mx, 182), @($mx, 222)) }
}

# =====================================================================
#  GRAFO DEL CABLEADO
# =====================================================================
$BY = 352   # altura del bus interno de datos
$Y_DIR = $BusExterno.carriles[0].y     # carril de direcciones del bus externo
$Y_DATR = $BusExterno.carriles[1].y    # carril de datos: lectura (RAM -> MDR)
$Y_DATW = $BusExterno.carriles[2].y    # carril de datos: escritura (MDR -> RAM)

$Global:Nodos = [ordered]@{
    # --- control / direcciones ---
    P_PC_ADDR = @(684, 308);  P_MAR_IN_PC = @(684, 398)
    P_IR_ADDR = @(642, 221);  P_MAR_IN_IR = @(642, 398)
    P_MAR_OUT = @(656, 447);  P_SEL_IN = @(792, 620)
    P_SEL_OUT = @(806, 642);  P_MEM_IN = @(822, 737.5)
    P_MEM_OUT = @(1008, 732); P_MDR_IN_MEM = @(1146, 447)
    P_MDR_OUT_MEM = @(1162, 447); P_MEM_WR = @(1008, 743)
    P_IR_DEC = @(699, 172);   P_DEC_IN = @(699, 134)
    P_DEC_SEC = @(628, 108);  P_SEC_IN = @(594, 108)
    P_FLG_SEC = @(816, 82);   P_SEC_TOP = @(572, 82)
    # --- UAL ---
    P_ALU_FLG = @(1005, 96);  P_FLG_IN = @(980, 96)
    P_REN1_OUT = @(1033, 278); P_ALU_A = @(1033, 200)
    P_REN2_OUT = @(1125, 278); P_ALU_B = @(1125, 200)
    # selectores: entrada de abajo (TMP), entrada lateral (PC o 1) y salida
    P_MUXA_IN = @(1033, 252); P_MUXA_L = @(1014, 239); P_MUXA_OUT = @(1033, 226)
    P_MUXB_IN = @(1125, 252); P_MUXB_R = @(1144, 239); P_MUXB_OUT = @(1125, 226)
    P_UNO = @(1166, 239);     P_PC_OPA = @(728, 272)
    P_OP_CHIP = @(1158, 133); P_ALU_OPIN = @(1146, 133)
    # --- puertos sobre el bus de datos ---
    P_PC_BUS = @(714, 308);   P_IR_BUS = @(760, 221)
    P_AX = @(804, 398);       P_BX = @(892, 398)
    P_ALU_OUT = @(1016, 172); P_MDR_BUS = @(1194, 398)
    P_REN1_IN = @(1033, 306); P_REN2_IN = @(1125, 306)
    # --- uniones del bus de datos (ordenadas de izquierda a derecha) ---
    J_PC = @(714, $BY); J_IR = @(760, $BY); J_AX = @(804, $BY); J_BX = @(892, $BY)
    J_ALU = @(979, $BY); J_REN1 = @(1033, $BY); J_REN2 = @(1125, $BY); J_MDR = @(1194, $BY)
}

#   n = nombre de la forma;  a -> b = sentido en que se dibuja
#   codos = puntos intermedios;  tipo = dir | dat | ctrl
$Global:Aristas = @(
    @{ n = 'E_PC_MAR';  a = 'P_PC_ADDR';  b = 'P_MAR_IN_PC';  codos = @();             tipo = 'dir' }
    @{ n = 'E_IR_MAR';  a = 'P_IR_ADDR';  b = 'P_MAR_IN_IR';  codos = @();             tipo = 'dir' }
    # MAR y MDR salen de la CPU por los carriles del bus externo; la dirección
    # entra al Selector por el hueco entre las cachés y la RAM
    @{ n = 'E_MAR_SEL'; a = 'P_MAR_OUT';  b = 'P_SEL_IN';     codos = @(@(656, $Y_DIR), @(772, $Y_DIR), @(772, 620)); tipo = 'dir' }
    @{ n = 'E_SEL_MEM'; a = 'P_SEL_OUT';  b = 'P_MEM_IN';     codos = @(, @(806, 737.5)); tipo = 'dir' }
    @{ n = 'E_MEM_MDR'; a = 'P_MEM_OUT';  b = 'P_MDR_IN_MEM'; codos = @(@(1020, 732), @(1020, $Y_DATR), @(1146, $Y_DATR)); tipo = 'dat' }
    @{ n = 'E_MDR_MEM'; a = 'P_MDR_OUT_MEM'; b = 'P_MEM_WR';  codos = @(@(1162, $Y_DATW), @(1030, $Y_DATW), @(1030, 743)); tipo = 'dat' }
    @{ n = 'E_IR_DEC';  a = 'P_IR_DEC';   b = 'P_DEC_IN';     codos = @();             tipo = 'dat' }
    @{ n = 'E_DEC_SEC'; a = 'P_DEC_SEC';  b = 'P_SEC_IN';     codos = @();             tipo = 'ctrl' }
    @{ n = 'E_FLG_SEC'; a = 'P_FLG_SEC';  b = 'P_SEC_TOP';    codos = @(@(794, 82), @(794, 60), @(572, 60)); tipo = 'ctrl' }
    @{ n = 'E_ALU_FLG'; a = 'P_ALU_FLG';  b = 'P_FLG_IN';     codos = @();             tipo = 'dat' }
    # --- operandos de la ALU: TMP -> selector -> ALU, PC -> selector 1, 1 -> selector 2 ---
    @{ n = 'E_REN1_MUXA'; a = 'P_REN1_OUT'; b = 'P_MUXA_IN';  codos = @();             tipo = 'dat' }
    @{ n = 'E_MUXA_ALU';  a = 'P_MUXA_OUT'; b = 'P_ALU_A';    codos = @();             tipo = 'dat' }
    @{ n = 'E_PC_MUXA';   a = 'P_PC_OPA';   b = 'P_MUXA_L';   codos = @(@(746, 272), @(746, 239)); tipo = 'dat' }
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
    @{ n = 'E_S_ALU';  a = 'P_ALU_OUT'; b = 'J_ALU';  codos = @(, @(979, 172)); tipo = 'dat' }
    @{ n = 'E_S_MDR';  a = 'P_MDR_BUS'; b = 'J_MDR';  codos = @(); tipo = 'dat' }
    @{ n = 'E_S_REN1'; a = 'J_REN1';    b = 'P_REN1_IN'; codos = @(); tipo = 'dat' }
    @{ n = 'E_S_REN2'; a = 'J_REN2';    b = 'P_REN2_IN'; codos = @(); tipo = 'dat' }
    # --- tramos del bus interno ---
    @{ n = 'E_B_PC_IR';    a = 'J_PC';   b = 'J_IR';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_IR_AX';    a = 'J_IR';   b = 'J_AX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_AX_BX';    a = 'J_AX';   b = 'J_BX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_BX_ALU';   a = 'J_BX';   b = 'J_ALU';  codos = @(); tipo = 'dat' }
    @{ n = 'E_B_ALU_REN1'; a = 'J_ALU';  b = 'J_REN1'; codos = @(); tipo = 'dat' }
    @{ n = 'E_B_REN1_REN2'; a = 'J_REN1'; b = 'J_REN2'; codos = @(); tipo = 'dat' }
    @{ n = 'E_B_REN2_MDR'; a = 'J_REN2'; b = 'J_MDR';  codos = @(); tipo = 'dat' }
)

# Rutas punto a punto (control, direcciones, memoria y UAL)
$Global:RutasFijas = [ordered]@{
    'PC>MAR'   = @('P_PC_ADDR', 'P_MAR_IN_PC')
    'IR>MAR'   = @('P_IR_ADDR', 'P_MAR_IN_IR')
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
    ALU  = @{ p = 'P_ALU_OUT'; j = 'J_ALU';  rol = 'E' }
    MDR  = @{ p = 'P_MDR_BUS'; j = 'J_MDR';  rol = 'EL' }
    REN1 = @{ p = 'P_REN1_IN'; j = 'J_REN1'; rol = 'L' }
    REN2 = @{ p = 'P_REN2_IN'; j = 'J_REN2'; rol = 'L' }
}
$Global:OrdenBus = @('J_PC', 'J_IR', 'J_AX', 'J_BX', 'J_ALU', 'J_REN1', 'J_REN2', 'J_MDR')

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
