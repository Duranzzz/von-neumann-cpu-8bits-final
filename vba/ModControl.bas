Attribute VB_Name = "ModControl"
Option Explicit

' =====================================================================
'  ModControl - la micro-palabra (control word) de la Unidad de Control.
'
'  En cada pulso de reloj el Sequencer emite un vector HORIZONTAL de 32
'  senales, una por bit, todas activas en alto (1 = activa):
'
'    bit    senal     significado
'    31     En_PC     el PC pone su valor (camino de direcciones o bus interno)
'    30     Ld_PC     el PC carga el dato del bus interno
'    29     Ld_MAR    el MAR carga la direccion
'    28     MEM_R     ciclo de lectura de memoria (bus de control)
'    27     MEM_W     ciclo de escritura de memoria
'    26     Ld_MDR    el MDR carga (bus interno o bus de datos)
'    25     En_MDR    el MDR pone su dato (bus interno o bus de datos)
'    24     Ld_IR     el IR carga el opcode
'    23     Ld_IRop   el IR carga el byte de operando
'    22     En_IR     el IR pone el operando, la direccion (A8, IR.op) o el
'                     puerto
'    21     Ld_TMP1   TMP1 (Operand 1 de la ALU) carga
'    20     Ld_TMP2   TMP2 (Operand 2) carga
'    19     SEL_A     selector del Operand 1: 0 = TMP1, 1 = PC
'    18     SEL_B     selector del Operand 2: 0 = TMP2, 1 = constante 1
'    17-15  ALU_OP    000 ADD 001 SUB 010 INC 011 DEC 100 AND 101 OR
'                     110 XOR 111 NOT
'    14     Ld_ALU    la ALU calcula y retiene el resultado
'    13     Ld_FLG    el registro de estado carga los flags
'    12     En_ALU    la ALU pone el resultado en el bus interno
'    11-4   Ld_AX En_AX Ld_BX En_BX Ld_CX En_CX Ld_DX En_DX (En_BX tambien pone
'           BX en el camino de direcciones hacia el MAR con [BX], EF-22)
'    3      IO_R      ciclo de lectura de E/S
'    2      IO_W      ciclo de escritura de E/S
'    1      En_KBD    el teclado pone la cabeza de su cola en el bus de datos
'    0      Ld_LCD    el latch del LCD carga el dato del bus de datos
'
'  Derivacion desde la accion de cada micro-operacion (ControlDerivar):
'    XFER src dst   En_src + Ld_dst (IRARG, IRDIR e IRPORT salen del IR)
'    MEMREAD        MEM_R + Ld_MDR          MEMWRITE   MEM_W + En_MDR
'    IOREAD         IO_R + En_KBD + Ld_MDR  IOWRITE    IO_W + En_MDR + Ld_LCD
'    ALU op         Ld_ALU, SEL_A, SEL_B, ALU_OP y Ld_FLG (CMP = SUB; PC + 1:
'                   SEL_A = SEL_B = 1 e INC sin flags; NOT sin flags)
'    JMPIF          En_IR + Ld_PC si se salta; nada si no
'    DECODE, CHK, HALT y NOTA los resuelve el propio Sequencer: ninguna
'    senal del camino de datos
'
'  La palabra VERTICAL (lamina 17) codifica lo mismo en 16 bits:
'    EMISOR (4) | DESTINO (4) | ALU (4) | MEM_R MEM_W IO_R IO_W
'    EMISOR   0 -  1 PC  2 IR  3 MDR  4 ALU  5 AX  6 BX  7 CX  8 DX  9 KBD
'    DESTINO  0 -  1 MAR  2 MDR  3 IR  4 IRop  5 PC  6 TMP1  7 TMP2
'             8 AX  9 BX  10 CX  11 DX  12 LCD
'    ALU      0 -  1 ADD  2 SUB  3 INC  4 DEC  5 AND  6 OR  7 XOR  8 NOT
'             9 PC+1
'  ControlDecodificar(vertical) da exactamente el vector horizontal.
'  Las palabras son cadenas de "0" y "1" con el bit mas alto primero.
'
'  Comprobacion con los buses reales: ControlObservado lee los buffers
'  tri-estado (T13, TriComp): quien emite, quien carga y la linea del bus
'  de control. Coincide con ControlComparable(palabra derivada): la misma
'  palabra sin los bits de la ALU (no pasan por un bus) y con Ld_IRop
'  dentro de Ld_IR (el IR es un solo componente del bus).
'
'  Panel del mapa (bajo el Sequencer): una caja por bit (CW_<senal>) y las
'  palabras en hex, binario y vertical (CW_HEX, CW_VERT). Solo se repintan
'  los bits que cambian. La hoja Log guarda cada palabra (columnas T-V).
'
'  Reglas de los buses (T15): despues de emitir la palabra, ControlEmitir
'  comprueba que cada bus tiene como mucho un emisor y que hay como mucho
'  una linea MEM_R, MEM_W, IO_R o IO_W; si no, la CPU se detiene y dice que
'  senales chocan (ControlReglas, ControlInfracciones).
'
'  Ecuaciones de activacion (EF-29): cada bit como suma de productos del
'  micro-paso y de las lineas del Decoder, generadas desde los
'  microprogramas reales (ver la seccion ECUACIONES, al final).
' =====================================================================

Private Const CW_N As Long = 32
' los 32 bits, del 31 al 0
Private Const CW_NOMBRES As String = "En_PC Ld_PC Ld_MAR MEM_R MEM_W Ld_MDR En_MDR Ld_IR Ld_IRop En_IR " & _
    "Ld_TMP1 Ld_TMP2 SEL_A SEL_B ALU_OP2 ALU_OP1 ALU_OP0 Ld_ALU Ld_FLG En_ALU " & _
    "Ld_AX En_AX Ld_BX En_BX Ld_CX En_CX Ld_DX En_DX IO_R IO_W En_KBD Ld_LCD"
' codigos de los campos verticales (la posicion en la lista es el codigo)
Private Const CW_EMISORES As String = "- PC IR MDR ALU AX BX CX DX KBD"
Private Const CW_DESTINOS As String = "- MAR MDR IR IRop PC TMP1 TMP2 AX BX CX DX LCD"
Private Const CW_ALU As String = "- ADD SUB INC DEC AND OR XOR NOT PC+1"
' codigo ALU_OP de cada operacion (0-7)
Private Const CW_OPS As String = "ADD SUB INC DEC AND OR XOR NOT"
' posicion y longitud de los bits de la ALU (SEL_A .. Ld_FLG) en la cadena
Private Const CW_ALU_INI As Long = 13
Private Const CW_ALU_LEN As Long = 7

' colores del panel (BGR)
Private Const C_CW_EN As Long = 3243501       ' ED7D31 naranja: En (emite), como T13
Private Const C_CW_LD As Long = 3506772       ' 548235 verde: Ld (carga), como T13
Private Const C_CW_LINEA As Long = 11035003   ' 7B61A8 morado: MEM_R/W, IO_R/W
Private Const C_CW_ALU As Long = 9917743      ' 2F5597 azul: la ALU
Private Const C_CW_OFF As Long = 15921906     ' F2F2F2 gris: inactiva

' buses del observador tri-estado que vigilan las reglas (T15)
Private Const CW_BUSES As String = "INT DIRI VA PA DAT CTL"

Private mPalabra As String      ' ultima palabra horizontal emitida
Private mPintada As String      ' la que muestra el panel ("" = sin saber)
Private mInfracciones As Long   ' colisiones de buses desde LOAD o RESET (T15)
Private mUltimaInfraccion As String

' ecuaciones de activacion (EF-29)
Private Const EC_PASOS As String = "F1 F2 F3 F4 F5 D1 D2 D3 D4 D5 D6 E1 E2 E3 S1"
' lineas del Decoder: clases y operaciones (EC_N_CLASES) y despues los campos
Private Const EC_LINEAS As String = "HLT NOP MOV LOAD STORE ALU CMP UNARY JMP JCC IN OUT " & _
    "ADD SUB AND OR XOR INC DEC NOT IMM MEM BXI dAX dBX dCX dDX sAX sBX sCX sDX COND"
Private Const EC_N_CLASES As Long = 20
Private Const EC_U As Long = 512                ' universo: opcode * 2 + COND
Private Const EC_TROZOS As Long = 32            ' 16 elementos del universo por Long
Private mFilas As Collection                    ' lista abierta por MicroprogramaDe (ModSecuenciador)
Private mEcuaciones As Variant                  ' 1-32 los bits (1 = bit 31), 33 En_MAR; Empty sin generar

' =====================================================================
'  DERIVACION, CODIFICACION Y DECODIFICACION
' =====================================================================
' Palabra horizontal de una micro-operacion (accion, a1, a2 de _Micro);
' salto = la condicion que evaluo CHK (solo cuenta en JMPIF)
Public Function ControlDerivar(ByVal accion As String, ByVal a1 As String, ByVal a2 As String, _
                               ByVal salto As Boolean) As String
    Dim h As String
    h = String$(CW_N, "0")
    Select Case accion
        Case "XFER"
            Activar h, SenalEmisor(a1)
            Activar h, SenalDestino(a2)
        Case "MEMREAD": Activar h, "MEM_R": Activar h, "Ld_MDR"
        Case "MEMWRITE": Activar h, "MEM_W": Activar h, "En_MDR"
        Case "IOREAD": Activar h, "IO_R": Activar h, "En_KBD": Activar h, "Ld_MDR"
        Case "IOWRITE": Activar h, "IO_W": Activar h, "En_MDR": Activar h, "Ld_LCD"
        Case "JMPIF"
            If salto Then Activar h, "En_IR": Activar h, "Ld_PC"
        Case "ALU"
            Select Case a1
                Case "INCPC": BitsAlu h, Indice(CW_ALU, "PC+1")
                Case "CMP": BitsAlu h, Indice(CW_ALU, "SUB")
                Case Else: BitsAlu h, Indice(CW_ALU, a1)
            End Select
    End Select
    ControlDerivar = h
End Function

' Palabra vertical (16 bits) de un vector horizontal; "" si no tiene
' codificacion (dos emisores, dos destinos o una combinacion de la ALU que
' no esta en la tabla)
Public Function ControlCodificar(ByVal h As String) As String
    Dim em As Long, de As Long, alu As Long, k As Long, n As Long, prueba As String
    For k = 1 To Elementos(CW_EMISORES) - 1
        If EstaActiva(h, "En_" & Elemento(CW_EMISORES, k)) Then em = k: n = n + 1
    Next k
    If n > 1 Then Exit Function
    n = 0
    For k = 1 To Elementos(CW_DESTINOS) - 1
        If EstaActiva(h, "Ld_" & Elemento(CW_DESTINOS, k)) Then de = k: n = n + 1
    Next k
    If n > 1 Then Exit Function
    If Mid$(h, CW_ALU_INI, CW_ALU_LEN) <> String$(CW_ALU_LEN, "0") Then
        For k = 1 To Elementos(CW_ALU) - 1
            prueba = String$(CW_N, "0")
            BitsAlu prueba, k
            If Mid$(prueba, CW_ALU_INI, CW_ALU_LEN) = Mid$(h, CW_ALU_INI, CW_ALU_LEN) Then alu = k: Exit For
        Next k
        If alu = 0 Then Exit Function
    End If
    ControlCodificar = Bin4(em) & Bin4(de) & Bin4(alu) & Bit(h, "MEM_R") & Bit(h, "MEM_W") & Bit(h, "IO_R") & Bit(h, "IO_W")
End Function

' Vector horizontal de una palabra vertical. Un codigo fuera de la tabla
' no activa nada
Public Function ControlDecodificar(ByVal vert As String) As String
    Dim h As String, em As Long, de As Long, alu As Long
    h = String$(CW_N, "0")
    em = Bits(Mid$(vert, 1, 4))
    de = Bits(Mid$(vert, 5, 4))
    alu = Bits(Mid$(vert, 9, 4))
    If em > 0 And em < Elementos(CW_EMISORES) Then Activar h, "En_" & Elemento(CW_EMISORES, em)
    If de > 0 And de < Elementos(CW_DESTINOS) Then Activar h, "Ld_" & Elemento(CW_DESTINOS, de)
    If alu > 0 And alu < Elementos(CW_ALU) Then BitsAlu h, alu
    If Mid$(vert, 13, 1) = "1" Then Activar h, "MEM_R"
    If Mid$(vert, 14, 1) = "1" Then Activar h, "MEM_W"
    If Mid$(vert, 15, 1) = "1" Then Activar h, "IO_R"
    If Mid$(vert, 16, 1) = "1" Then Activar h, "IO_W"
    ControlDecodificar = h
End Function

' Bits de la ALU para el codigo vertical c (1-9): Ld_ALU, la operacion,
' los selectores y Ld_FLG
Private Sub BitsAlu(ByRef h As String, ByVal c As Long)
    Dim nom As String, k As Long
    nom = Elemento(CW_ALU, c)
    If c < 1 Or Len(nom) = 0 Then Exit Sub
    Activar h, "Ld_ALU"
    If nom = "PC+1" Then
        nom = "INC": Activar h, "SEL_A": Activar h, "SEL_B"      ' Op1 = PC, Op2 = 1, sin flags
    Else
        If nom = "INC" Or nom = "DEC" Then Activar h, "SEL_B"     ' Op2 = 1
        If nom <> "NOT" Then Activar h, "Ld_FLG"
    End If
    k = Indice(CW_OPS, nom)
    If (k And 4) <> 0 Then Activar h, "ALU_OP2"
    If (k And 2) <> 0 Then Activar h, "ALU_OP1"
    If (k And 1) <> 0 Then Activar h, "ALU_OP0"
End Sub

Private Function SenalEmisor(ByVal reg As String) As String
    Select Case reg
        Case "PC", "MDR", "ALU", "AX", "BX", "CX", "DX": SenalEmisor = "En_" & reg
        Case "IROP", "IRARG", "IRDIR", "IRPORT": SenalEmisor = "En_IR"
    End Select
End Function

Private Function SenalDestino(ByVal reg As String) As String
    Select Case reg
        Case "MAR", "MDR", "PC", "AX", "BX", "CX", "DX": SenalDestino = "Ld_" & reg
        Case "IROP": SenalDestino = "Ld_IR"
        Case "IRARG": SenalDestino = "Ld_IRop"
        Case "REN1": SenalDestino = "Ld_TMP1"
        Case "REN2": SenalDestino = "Ld_TMP2"
    End Select
End Function

' =====================================================================
'  LOS BUSES REALES (buffers tri-estado de T13)
' =====================================================================
' La palabra que muestran los buffers tri-estado en la micro-operacion en
' curso: quien emite, quien carga y la linea del bus de control
Public Function ControlObservado() As String
    Dim h As String, r As Variant, linea As String
    h = String$(CW_N, "0")
    If EmiteTri("PC") Or EmiteTri("PCA") Then Activar h, "En_PC"
    If EmiteTri("IR") Or EmiteTri("IRA") Then Activar h, "En_IR"
    If EmiteTri("MDR") Or EmiteTri("MDRX") Then Activar h, "En_MDR"
    If EmiteTri("ALU") Then Activar h, "En_ALU"
    If EmiteTri("KBD_D") Then Activar h, "En_KBD"
    If EmiteTri("BXA") Then Activar h, "En_BX"          ' MAR <- BX con [BX] (EF-22)
    For Each r In Array("AX", "BX", "CX", "DX")
        If EmiteTri(CStr(r)) Then Activar h, "En_" & r
        If TriComp(CStr(r)) = "Ld" Then Activar h, "Ld_" & r
    Next r
    If TriComp("MAR") = "Ld" Then Activar h, "Ld_MAR"
    If TriComp("MDR") = "Ld" Or TriComp("MDRX") = "Ld" Then Activar h, "Ld_MDR"
    If TriComp("IR") = "Ld" Then Activar h, "Ld_IR"
    If TriComp("PC") = "Ld" Then Activar h, "Ld_PC"
    If TriComp("REN1") = "Ld" Then Activar h, "Ld_TMP1"
    If TriComp("REN2") = "Ld" Then Activar h, "Ld_TMP2"
    If TriComp("LCD_D") = "Ld" Then Activar h, "Ld_LCD"
    linea = TriComp("CU")                       ' "En MEM_R": la linea del bus de control
    If Left$(linea, 3) = "En " Then Activar h, Mid$(linea, 4)
    ControlObservado = h
End Function

' Lo que de una palabra se ve en los buses: sin los bits de la ALU y con
' Ld_IRop como Ld_IR
Public Function ControlComparable(ByVal h As String) As String
    If EstaActiva(h, "Ld_IRop") Then Mid$(h, Posicion("Ld_IRop"), 1) = "0": Activar h, "Ld_IR"
    Mid$(h, CW_ALU_INI, CW_ALU_LEN) = String$(CW_ALU_LEN, "0")
    ControlComparable = h
End Function

Private Function EmiteTri(ByVal quien As String) As Boolean
    EmiteTri = (Left$(TriComp(quien), 3) = "En ")
End Function

' =====================================================================
'  EMISION EN CADA PULSO (ModSecuenciador) Y PANEL
' =====================================================================
Public Sub ControlEmitir(ByVal accion As String, ByVal a1 As String, ByVal a2 As String)
    Dim choque As String
    mPalabra = ControlDerivar(accion, a1, a2, CpuNum(R_SALTO) = 1)
    ControlPintar
    choque = ControlReglas()
    If Len(choque) > 0 Then ControlDetener choque
End Sub

' LOAD y RESET: ninguna senal activa y ninguna infraccion; el panel se
' repinta entero
Public Sub ControlReiniciar()
    mPalabra = String$(CW_N, "0")
    mPintada = ""
    mInfracciones = 0
    mUltimaInfraccion = ""
    ControlPintar
End Sub

' =====================================================================
'  REGLAS DE LOS BUSES (T15, lamina 17)
'  En cada pulso, como mucho un Enable por bus (los buffers tri-estado de
'  T13: TriEmisores en INT, DIRI, VA, PA, DAT y CTL) y como mucho una de
'  las lineas MEM_R, MEM_W, IO_R e IO_W en la palabra. Varios Load a la vez
'  son validos. Una infraccion detiene la CPU, como un opcode invalido, y
'  dice que senales chocan (estado, narracion y panel).
' =====================================================================
' "" si se cumplen; si no, lo que choca: "bus INT: En_AX + En_BX" y/o
' "control: MEM_R + IO_R"
Public Function ControlReglas() As String
    Dim b As Variant, k As Variant, s As String, lineas As String, n As Long
    For Each b In Split(CW_BUSES, " ")
        If TriEmisores(CStr(b)) > 1 Then s = s & IIf(Len(s) > 0, "; ", "") & "bus " & b & ": " & SenalesEmisoras(CStr(b))
    Next b
    For Each k In Array("MEM_R", "MEM_W", "IO_R", "IO_W")
        If EstaActiva(ControlPalabra(), CStr(k)) Then n = n + 1: lineas = lineas & IIf(n > 1, " + ", "") & k
    Next k
    If n > 1 Then s = s & IIf(Len(s) > 0, "; ", "") & "control: " & lineas
    ControlReglas = s
End Function

' Infracciones desde el ultimo LOAD o RESET, y la ultima
Public Function ControlInfracciones() As Long
    ControlInfracciones = mInfracciones
End Function

Public Function ControlUltimaInfraccion() As String
    ControlUltimaInfraccion = mUltimaInfraccion
End Function

' La CPU se detiene y dice que senales chocan; la lampara FAULT se enciende
' (EF-24)
Private Sub ControlDetener(ByVal choque As String)
    mInfracciones = mInfracciones + 1
    mUltimaInfraccion = choque
    FalloDisparar FALLO_BUS, CpuNum(R_PCINSTR), AccesoDireccionFisica(CpuNum(R_PCINSTR)), _
                  "Bus collision" & vbCr & "at " & HexH(CpuNum(R_PCINSTR)), T("Colisi~on de buses: ") & choque
    Estado T("Colisi~on de buses en ") & HexH(CpuNum(R_PCINSTR)) & ": " & choque & T(". La CPU se detiene."), True
    Narrar T("Colisi~on de buses: ") & choque & T(". Con dos emisores en un bus, o dos l~ineas de memoria o E/S a la vez, ") & _
           T("el valor ser~ia indeterminado: la CPU se detiene (l~amina 17). LOAD o RESET para seguir.")
    FijarTexto "CW_VERT", "BUS COLLISION: " & choque
End Sub

' "En_AX + En_BX": las senales de los emisores de un bus; los que no son de
' la CPU van con su nombre (RAM_D, CACHE_D...)
Private Function SenalesEmisoras(ByVal bus As String) As String
    Dim izq As String, e As Variant, s As String, q As String
    izq = TriEstado(bus)
    If InStr(izq, " > ") > 0 Then izq = Left$(izq, InStr(izq, " > ") - 1)
    For Each e In Split(izq, " + ")
        q = Split(Trim$(CStr(e)), " ")(0)
        Select Case q
            Case "PC", "PCA": q = "En_PC"
            Case "IR", "IRA": q = "En_IR"
            Case "BXA": q = "En_BX"
            Case "MDR", "MDRX": q = "En_MDR"
            Case "ALU", "AX", "BX", "CX", "DX": q = "En_" & q
            Case "KBD_D": q = "En_KBD"
        End Select
        s = s & IIf(Len(s) > 0, " + ", "") & q
    Next e
    SenalesEmisoras = s
End Function

' Pruebas (T15): un pulso inyectado con estas senales ("En_AX En_BX
' Ld_MDR"): cada En pone su componente en su bus, cada Ld lo carga y las
' lineas MEM/IO van en la palabra y en el bus de control. Se aplican las
' reglas como en un pulso real. Devuelve "OK" o lo que choca, con
' " | HALT" si la CPU quedo detenida. Sin dialogos: los errores vuelven
' como "ERR ..."
Public Function Test_ControlInyectar(ByVal senales As String) As String
    Dim h As String, s As Variant, choque As String
    On Error GoTo fallo
    BusReposo
    h = String$(CW_N, "0")
    For Each s In Split(Trim$(senales), " ")
        Activar h, CStr(s)
        InyectarTri CStr(s)
    Next s
    mPalabra = h
    ControlPintar
    choque = ControlReglas()
    If Len(choque) > 0 Then ControlDetener choque
    Test_ControlInyectar = IIf(Len(choque) > 0, choque, "OK") & IIf(CpuNum(R_HALT) = 1, " | HALT", "")
    Exit Function
fallo:
    Test_ControlInyectar = "ERR " & Err.Description
End Function

Private Sub InyectarTri(ByVal senal As String)
    Dim quien As String
    quien = Mid$(senal, 4)
    Select Case senal
        Case "En_KBD": TriEmisor "DAT", "KBD_D", "00"
        Case "Ld_LCD": TriCarga "DAT", "LCD_D"
        Case "Ld_TMP1": TriCarga "INT", "REN1"
        Case "Ld_TMP2": TriCarga "INT", "REN2"
        Case "Ld_IRop": TriCarga "INT", "IR"
        Case "MEM_R", "MEM_W", "IO_R", "IO_W": TriEmisor "CTL", "CU", senal
        Case "En_PC", "En_IR", "En_MDR", "En_ALU", "En_AX", "En_BX", "En_CX", "En_DX": TriEmisor "INT", quien, "00"
        Case "Ld_PC", "Ld_MAR", "Ld_MDR", "Ld_IR", "Ld_AX", "Ld_BX", "Ld_CX", "Ld_DX": TriCarga "INT", quien
    End Select
End Sub

' Ultima palabra horizontal emitida (32 caracteres "0"/"1")
Public Function ControlPalabra() As String
    If Len(mPalabra) <> CW_N Then mPalabra = String$(CW_N, "0")
    ControlPalabra = mPalabra
End Function

' Repinta los bits que cambian desde la ultima vez y las palabras
Private Sub ControlPintar()
    Dim h As String, k As Long, eventos As Boolean
    h = ControlPalabra()
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    For k = 1 To CW_N
        If Len(mPintada) <> CW_N Then
            PintarBit k, Mid$(h, k, 1) = "1"
        ElseIf Mid$(h, k, 1) <> Mid$(mPintada, k, 1) Then
            PintarBit k, Mid$(h, k, 1) = "1"
        End If
    Next k
    If h <> mPintada Then
        FijarTexto "CW_HEX", "H " & ControlHex(h) & " " & ChrW(183) & " " & ControlBin(h)
        FijarTexto "CW_VERT", TextoVertical(h)
    End If
    mPintada = h
    Application.EnableEvents = eventos
End Sub

Private Sub PintarBit(ByVal k As Long, ByVal encendida As Boolean)
    Dim s As Shape, nom As String
    nom = Elemento(CW_NOMBRES, k - 1)
    Set s = Forma("CW_" & nom)
    If s Is Nothing Then Exit Sub
    If encendida Then
        s.Fill.ForeColor.RGB = ColorBit(k)
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    Else
        s.Fill.ForeColor.RGB = C_CW_OFF
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(128, 128, 128)
    End If
    s.TextFrame2.TextRange.Text = nom & vbLf & IIf(encendida, "1", "0")
End Sub

' Color de un bit activo segun su grupo
Private Function ColorBit(ByVal k As Long) As Long
    Dim nom As String
    nom = Elemento(CW_NOMBRES, k - 1)
    If k >= CW_ALU_INI And k < CW_ALU_INI + CW_ALU_LEN Then
        ColorBit = C_CW_ALU
    ElseIf nom = "MEM_R" Or nom = "MEM_W" Or nom = "IO_R" Or nom = "IO_W" Then
        ColorBit = C_CW_LINEA
    ElseIf Left$(nom, 3) = "En_" Then
        ColorBit = C_CW_EN
    Else
        ColorBit = C_CW_LD
    End If
End Function

' "V 0x1100 = EMISOR PC, DESTINO MAR, ALU -, MEM/IO 0000"
Private Function TextoVertical(ByVal h As String) As String
    Dim v As String
    v = ControlCodificar(h)
    If Len(v) = 0 Then TextoVertical = "V: sin codificacion vertical": Exit Function
    TextoVertical = "V " & ControlHex(v) & " = EMISOR " & Elemento(CW_EMISORES, Bits(Mid$(v, 1, 4))) & _
                    ", DESTINO " & Elemento(CW_DESTINOS, Bits(Mid$(v, 5, 4))) & _
                    ", ALU " & Elemento(CW_ALU, Bits(Mid$(v, 9, 4))) & ", MEM/IO " & Mid$(v, 13, 4)
End Function

' =====================================================================
'  FORMATOS
' =====================================================================
' "0xA0000000": una cifra hex por cada 4 bits
Public Function ControlHex(ByVal b As String) As String
    Dim k As Long, s As String
    For k = 1 To Len(b) Step 4
        s = s & Hex$(Bits(Mid$(b, k, 4)))
    Next k
    ControlHex = "0x" & s
End Function

' "1010 0000 ...": el binario en grupos de 4
Public Function ControlBin(ByVal b As String) As String
    Dim k As Long, s As String
    For k = 1 To Len(b) Step 4
        s = s & IIf(k > 1, " ", "") & Mid$(b, k, 4)
    Next k
    ControlBin = s
End Function

' Nombres de las senales activas: "En_PC Ld_MAR" ("-" si ninguna)
Public Function ControlActivas(ByVal h As String) As String
    Dim k As Long, s As String
    For k = 1 To CW_N
        If Mid$(h, k, 1) = "1" Then s = s & IIf(Len(s) > 0, " ", "") & Elemento(CW_NOMBRES, k - 1)
    Next k
    If Len(s) = 0 Then s = "-"
    ControlActivas = s
End Function

' =====================================================================
'  ESPECIFICACION (README) Y PRUEBAS
' =====================================================================
' Tabla bit | senal | significado | nivel activo en Markdown: en espanol
' (por defecto, README.md) o en ingles ("en": README_EN.md, EF-14)
Public Function Doc_ControlMarkdown(Optional ByVal idioma As String = "es") As String
    Dim v As Variant, k As Long, s As String
    If idioma = "en" Then
        v = Split("Drives its value: to the MAR through the address path, or onto the internal bus|" & _
                  "Loads the data on the internal bus|Loads the address (address path or internal bus)|" & _
                  "Memory read line of the control bus|Memory write line|" & _
                  "Loads data: from the internal bus or from the data bus|" & _
                  "Drives its data: onto the internal bus or the data bus|Loads the opcode|Loads the operand byte|" & _
                  "Drives the operand, the address (A8, IR.op) or the port|Loads ALU Operand 1|Loads ALU Operand 2|" & _
                  "Operand 1 selector: 0 = TMP1, 1 = PC|Operand 2 selector: 0 = TMP2, 1 = constant 1|" & _
                  "ALU operation, bit 2 (see the table)|ALU operation, bit 1|ALU operation, bit 0|" & _
                  "The ALU computes and holds the result|The status register loads the flags|" & _
                  "The ALU drives its result onto the internal bus|" & _
                  "AX loads|AX drives its value|BX loads|BX drives its value|CX loads|CX drives its value|" & _
                  "DX loads|DX drives its value|I/O read line|I/O write line|" & _
                  "The keyboard drives the head of its queue onto the data bus|The LCD latch loads the data bus", "|")
        s = "| Bit | Signal | Meaning | Active level |" & vbLf & "|---:|---|---|---|" & vbLf
        For k = 0 To CW_N - 1
            s = s & "| " & (CW_N - 1 - k) & " | `" & Elemento(CW_NOMBRES, k) & "` | " & v(k) & " | 1 (high) |" & vbLf
        Next k
        Doc_ControlMarkdown = s
        Exit Function
    End If
    v = Split(T("Pone su valor: al MAR por el camino de direcciones o al bus interno|Carga el dato del bus interno|" & _
              "Carga la direcci~on (camino de direcciones o bus interno)|L~inea de lectura de memoria del bus de control|" & _
              "L~inea de escritura de memoria|Carga el dato: del bus interno o del bus de datos|" & _
              "Pone su dato: en el bus interno o en el bus de datos|Carga el opcode|Carga el byte de operando|" & _
              "Pone el operando, la direcci~on (A8, IR.op) o el puerto|Carga el Operand 1 de la ALU|" & _
              "Carga el Operand 2 de la ALU|Selector del Operand 1: 0 = TMP1, 1 = PC|" & _
              "Selector del Operand 2: 0 = TMP2, 1 = constante 1|Operaci~on de la ALU, bit 2 (ver la tabla)|" & _
              "Operaci~on de la ALU, bit 1|Operaci~on de la ALU, bit 0|La ALU calcula y retiene el resultado|" & _
              "El registro de estado carga los flags|La ALU pone el resultado en el bus interno|" & _
              "AX carga|AX pone su valor|BX carga|BX pone su valor|CX carga|CX pone su valor|DX carga|DX pone su valor|" & _
              "L~inea de lectura de E/S|L~inea de escritura de E/S|El teclado pone la cabeza de su cola en el bus de datos|" & _
              "El latch del LCD carga el dato del bus de datos"), "|")
    s = T("| Bit | Se~nal | Significado | Nivel activo |") & vbLf & "|---:|---|---|---|" & vbLf
    For k = 0 To CW_N - 1
        s = s & "| " & (CW_N - 1 - k) & " | `" & Elemento(CW_NOMBRES, k) & "` | " & v(k) & " | 1 (alto) |" & vbLf
    Next k
    Doc_ControlMarkdown = s
End Function

' Ejecuta n micro-operaciones y devuelve, por cada una, su codigo, la
' palabra horizontal en hex y la vertical: "F1 A0000000 1100 | F2 ..."
Public Function Test_ControlPasos(ByVal n As Long) As String
    Dim k As Long, s As String, h As String
    On Error GoTo fallo
    For k = 1 To n
        If Not MicroPaso() Then Exit For
        h = ControlPalabra()
        s = s & IIf(k > 1, " | ", "") & UltimoCodigo() & " " & Mid$(ControlHex(h), 3) & " " & Mid$(ControlHex(ControlCodificar(h)), 3)
    Next k
    Test_ControlPasos = s
    Exit Function
fallo:
    Test_ControlPasos = "ERR " & Err.Description
End Function

' Ejecuta hasta n micro-operaciones (o hasta HLT) y comprueba en cada una:
'   la ida y vuelta horizontal -> vertical -> horizontal
'   que los buses reales (ControlObservado) muestran la misma palabra
'   que la fila del Log lleva esa palabra
' "OK 470 pasos, 25 palabras distintas" o el primer fallo
Public Function Test_ControlRevisar(ByVal n As Long) As String
    Dim k As Long, h As String, v As String, distintas As Object, fila As Long
    On Error GoTo fallo
    Set distintas = CreateObject("Scripting.Dictionary")
    For k = 1 To n
        If Not MicroPaso() Then Exit For
        h = ControlPalabra()
        distintas(h) = 1
        v = ControlCodificar(h)
        If Len(v) = 0 Then Test_ControlRevisar = "MAL " & UltimoCodigo() & " paso " & k & ": sin vertical " & ControlActivas(h): Exit Function
        If ControlDecodificar(v) <> h Then Test_ControlRevisar = "MAL " & UltimoCodigo() & " paso " & k & ": ida y vuelta " & ControlHex(h) & " -> " & ControlHex(ControlDecodificar(v)): Exit Function
        If ControlComparable(h) <> ControlObservado() Then
            Test_ControlRevisar = "MAL " & UltimoCodigo() & " paso " & k & ": derivada " & ControlActivas(ControlComparable(h)) & _
                                  " / buses " & ControlActivas(ControlObservado())
            Exit Function
        End If
        fila = CpuNum(R_LOGN) + 1
        If CStr(Hoja(HOJA_LOG).Cells(fila, 20).Value) <> ControlHex(h) Or CStr(Hoja(HOJA_LOG).Cells(fila, 22).Value) <> ControlHex(v) Then
            Test_ControlRevisar = "MAL " & UltimoCodigo() & " paso " & k & ": Log " & Hoja(HOJA_LOG).Cells(fila, 20).Value
            Exit Function
        End If
    Next k
    Test_ControlRevisar = "OK " & (k - 1) & " pasos, " & distintas.Count & " palabras distintas"
    Exit Function
fallo:
    Test_ControlRevisar = "ERR " & Err.Description
End Function

' Lo que muestra el panel: las cajas encendidas (por su color), su texto
' de bit y las palabras: "En_PC Ld_MAR | H 0x... | V 0x..."
Public Function Test_ControlPanel() As String
    Dim k As Long, s As String, sh As Shape, nom As String, mal As String
    On Error GoTo fallo
    For k = 1 To CW_N
        nom = Elemento(CW_NOMBRES, k - 1)
        Set sh = Forma("CW_" & nom)
        If sh Is Nothing Then
            mal = mal & " " & nom
        ElseIf sh.Fill.ForeColor.RGB <> C_CW_OFF Then
            s = s & IIf(Len(s) > 0, " ", "") & nom
            If Right$(sh.TextFrame2.TextRange.Text, 1) <> "1" Then mal = mal & " " & nom & "=0"
        ElseIf Right$(sh.TextFrame2.TextRange.Text, 1) <> "0" Then
            mal = mal & " " & nom & "=1"
        End If
    Next k
    If Len(s) = 0 Then s = "-"
    If Len(mal) > 0 Then s = s & " (MAL:" & mal & ")"
    Test_ControlPanel = s & " | " & Forma("CW_HEX").TextFrame2.TextRange.Text & " | " & Forma("CW_VERT").TextFrame2.TextRange.Text
    Exit Function
fallo:
    Test_ControlPanel = "ERR " & Err.Description
End Function

' Para las pruebas: la palabra de una accion en hex y su vertical
' ("A0000000 1100"), o "- " si no tiene vertical
Public Function Test_ControlAccion(ByVal accion As String, ByVal a1 As String, ByVal a2 As String, ByVal salto As Boolean) As String
    Dim h As String, v As String
    h = ControlDerivar(accion, a1, a2, salto)
    v = ControlCodificar(h)
    Test_ControlAccion = Mid$(ControlHex(h), 3) & " " & IIf(Len(v) > 0, Mid$(ControlHex(v), 3), "-")
End Function

Private Function UltimoCodigo() As String
    UltimoCodigo = CStr(Hoja(HOJA_LOG).Cells(CpuNum(R_LOGN) + 1, 4).Value)
End Function

' =====================================================================
'  ECUACIONES DE ACTIVACION (EF-29)
'  Cada bit de la palabra horizontal es una suma de productos de:
'    el micro-paso  F1-F5, D1-D6, E1-E3, S1 (el codigo de su fila de _Micro)
'    las lineas del Decoder (EcLineas):
'      clase      HLT NOP MOV LOAD STORE ALU CMP UNARY JMP JCC IN OUT
'                 (ALU: ADD SUB AND OR XOR, que guardan el resultado;
'                 UNARY: INC DEC NOT; JCC: los saltos condicionales)
'      operacion  ADD SUB AND OR XOR INC DEC NOT
'      modo       IMM (inmediato), MEM ([dir]) y BXI ([BX], EF-22)
'      registros  dAX-dDX (destino, primer operando), sAX-sDX (fuente)
'      COND       se cumple la condicion que evaluo CHK (cuenta en JMPIF)
'  EcGenerar recorre los microprogramas reales (MicroprogramaDe, de
'  ModSecuenciador) de los 256 opcodes con COND = 0 y 1 y deriva cada
'  palabra con ControlDerivar. Para cada bit y cada paso, el conjunto de
'  instrucciones en que la senal vale 1 se cubre con terminos que nunca la
'  encienden de mas: el paso solo, si vale en todas las que lo tienen; si
'  no, primero clases u operaciones, despues campos y por ultimo productos
'  de una clase u operacion por un campo, en cada nivel el que mas
'  instrucciones nuevas cubre. Los conjuntos son mapas de bits sobre el
'  universo opcode * 2 + COND (512). El texto agrupa por paso y saca factor
'  comun el campo: "S1*dAX*(MOV + LOAD + ALU + UNARY + IN)".
'  En_MAR no ocupa un bit: es el buffer del MAR hacia el bus externo (MARX,
'  ModBus), activo en cada ciclo de memoria o de E/S.
'    ControlEcuacion(senal)          el texto, con ChrW(183) como producto
'    Doc_EcuacionesMarkdown(idioma)  la tabla de README.md o README_EN.md
'    Test_EcuacionesRevisar          evalua el TEXTO de cada ecuacion en
'                                    cada micro-paso y lo compara con la
'                                    palabra de ControlDerivar
'    Test_EcuacionEvaluar(senal, texto)   lo mismo con otro texto (para el
'                                    control negativo)
'    Test_EnMarRevisar(n)            En_MAR frente al buffer MARX al ejecutar
' =====================================================================
' MicroprogramaDe abre y cierra la lista (Nothing la cierra); mientras
' esta abierta, AM anota en ella cada fila
Public Sub ControlListaAbrir(ByVal lista As Collection)
    Set mFilas = lista
End Sub

Public Function ControlListando() As Boolean
    ControlListando = Not (mFilas Is Nothing)
End Function

Public Sub ControlAnotarFila(ByVal fila As Variant)
    mFilas.Add fila
End Sub

' La ecuacion de una senal: uno de los 32 bits o En_MAR ("" si no existe)
Public Function ControlEcuacion(ByVal senal As String) As String
    Dim k As Long
    If IsEmpty(mEcuaciones) Then EcGenerar
    k = EcIndice(senal)
    If k > 0 Then ControlEcuacion = mEcuaciones(k)
End Function

' 1-32 los bits (1 = bit 31), 33 En_MAR; 0 si no es una senal
Private Function EcIndice(ByVal senal As String) As Long
    If senal = "En_MAR" Then EcIndice = CW_N + 1 Else EcIndice = Posicion(senal)
End Function

Private Function EcNombre(ByVal k As Long) As String
    If k = CW_N + 1 Then EcNombre = "En_MAR" Else EcNombre = Elemento(CW_NOMBRES, k - 1)
End Function

' Las lineas del Decoder que valen 1 para un opcode y un valor de COND,
' con un espacio a cada lado: " COND ALU ADD dAX sBX ". Un opcode invalido
' o reservado no activa ninguna (su microprograma acaba en D1)
Private Function EcLineas(ByVal op As Long, ByVal cond As Long) As String
    Dim i As TInstr, s As String, r As Variant
    If cond = 1 Then s = " COND"
    If IsaExiste(op) And Len(IsaReservado(op)) = 0 Then
        i = IsaInfo(op)
        Select Case i.Grupo
            Case "CTRL", "ES": s = s & " " & i.Mnem            ' HLT y NOP; IN y OUT
            Case "TRANS": s = s & " MOV"
            Case "MEMR": s = s & " LOAD"
            Case "MEMW": s = s & " STORE"
            Case "ALU": s = s & " ALU " & i.Mnem
            Case "CMP": s = s & " CMP"
            Case "UNARIA": s = s & " UNARY " & i.Mnem
            Case "SALTO": If Len(IsaCondicion(op)) = 0 Then s = s & " JMP" Else s = s & " JCC"
        End Select
        If i.Op2 = "IMM" Then s = s & " IMM"
        If i.Op1 = "MEM" Or i.Op2 = "MEM" Then s = s & " MEM"
        If i.Op1 = "BXI" Or i.Op2 = "BXI" Then s = s & " BXI"
        For Each r In Array("AX", "BX", "CX", "DX")
            If i.Op1 = r Then s = s & " d" & r
            If i.Op2 = r Then s = s & " s" & r
        Next r
    End If
    EcLineas = s & " "
End Function

' Genera las 33 ecuaciones en mEcuaciones (ver la cabecera de la seccion)
Private Sub EcGenerar()
    Dim pasos As Variant, nombres As Variant, np As Long, nl As Long, nc As Long
    Dim lin(0 To EC_U - 1) As String, pal() As String, cand() As Long, candNom() As String
    Dim pb(0 To EC_TROZOS - 1) As Long, ab(0 To EC_TROZOS - 1) As Long, resto(0 To EC_TROZOS - 1) As Long
    Dim bitU(0 To 15) As Long, pop(0 To 255) As Long, res(1 To CW_N + 1) As Variant
    Dim op As Long, cond As Long, u As Long, s As Long, k As Long, j As Long, tz As Long, c As Long
    Dim m As Long, nivel As Long, desde As Long, hasta As Long, mejor As Long, gana As Long, g As Long, q As Long
    Dim filas As Collection, f As Variant, terminos As Collection, ec As String
    Dim valido As Boolean, igual As Boolean, vacio As Boolean
    pasos = Split(EC_PASOS, " "): np = UBound(pasos) + 1
    nombres = Split(EC_LINEAS, " "): nl = UBound(nombres) + 1
    For k = 0 To 15: bitU(k) = 2 ^ k: Next k
    For k = 1 To 255: pop(k) = pop(k \ 2) + (k And 1): Next k
    ' 1. las lineas del Decoder y la palabra de cada paso, por (opcode, COND)
    ReDim pal(0 To EC_U - 1, 0 To np - 1)
    For op = 0 To 255
        Set filas = MicroprogramaDe(op)
        For cond = 0 To 1
            u = op * 2 + cond
            lin(u) = EcLineas(op, cond)
            For Each f In filas
                s = EcPaso(pasos, CStr(f(1)))
                pal(u, s) = ControlDerivar(CStr(f(3)), CStr(f(4)), CStr(f(5)), cond = 1)
            Next f
        Next cond
    Next op
    ' 2. candidatos: cada linea sola (clases y operaciones, y despues los
    ' campos) y cada clase u operacion por un campo
    nc = nl + EC_N_CLASES * (nl - EC_N_CLASES)
    ReDim cand(0 To nc - 1, 0 To EC_TROZOS - 1): ReDim candNom(0 To nc - 1)
    For k = 0 To nl - 1
        candNom(k) = nombres(k)
        For u = 0 To EC_U - 1
            If InStr(lin(u), " " & nombres(k) & " ") > 0 Then cand(k, u \ 16) = cand(k, u \ 16) Or bitU(u Mod 16)
        Next u
    Next k
    c = nl
    For k = 0 To EC_N_CLASES - 1
        For j = EC_N_CLASES To nl - 1
            candNom(c) = nombres(k) & " " & nombres(j)
            For tz = 0 To EC_TROZOS - 1
                cand(c, tz) = cand(k, tz) And cand(j, tz)
            Next tz
            c = c + 1
        Next j
    Next k
    ' 3. cada bit y cada paso: pb = las instrucciones que tienen el paso,
    ' ab = aquellas en que la senal vale 1
    For m = 1 To CW_N
        ec = ""
        For s = 0 To np - 1
            Erase pb: Erase ab
            For u = 0 To EC_U - 1
                If Len(pal(u, s)) > 0 Then
                    pb(u \ 16) = pb(u \ 16) Or bitU(u Mod 16)
                    If Mid$(pal(u, s), m, 1) = "1" Then ab(u \ 16) = ab(u \ 16) Or bitU(u Mod 16)
                End If
            Next u
            vacio = True: igual = True
            For tz = 0 To EC_TROZOS - 1
                If ab(tz) <> 0 Then vacio = False
                If ab(tz) <> pb(tz) Then igual = False
                resto(tz) = ab(tz)
            Next tz
            If Not vacio Then
                Set terminos = New Collection
                If igual Then
                    terminos.Add ""
                Else
                    Do
                        mejor = -1
                        For nivel = 1 To 3
                            Select Case nivel
                                Case 1: desde = 0: hasta = EC_N_CLASES - 1
                                Case 2: desde = EC_N_CLASES: hasta = nl - 1
                                Case Else: desde = nl: hasta = nc - 1
                            End Select
                            gana = 0
                            For c = desde To hasta
                                valido = True: g = 0
                                For tz = 0 To EC_TROZOS - 1
                                    q = cand(c, tz) And pb(tz)
                                    If (q And Not ab(tz)) <> 0 Then valido = False: Exit For
                                    q = q And resto(tz)
                                    g = g + pop(q And 255) + pop(q \ 256)
                                Next tz
                                If valido And g > gana Then mejor = c: gana = g
                            Next c
                            If mejor >= 0 Then Exit For
                        Next nivel
                        If mejor < 0 Then terminos.Add "?": Exit Do     ' sin cobertura: Test_EcuacionesRevisar lo dira
                        terminos.Add candNom(mejor)
                        vacio = True
                        For tz = 0 To EC_TROZOS - 1
                            resto(tz) = resto(tz) And Not (cand(mejor, tz) And pb(tz))
                            If resto(tz) <> 0 Then vacio = False
                        Next tz
                    Loop Until vacio
                End If
                ec = ec & IIf(Len(ec) > 0, " + ", "") & EcTexto(CStr(pasos(s)), terminos, nombres)
            End If
        Next s
        If Len(ec) = 0 Then ec = "0"
        res(m) = ec
    Next m
    res(CW_N + 1) = "MEM_R + MEM_W + IO_R + IO_W"
    mEcuaciones = res
End Sub

Private Function EcPaso(ByVal pasos As Variant, ByVal codigo As String) As Long
    Dim k As Long
    For k = 0 To UBound(pasos)
        If pasos(k) = codigo Then EcPaso = k: Exit Function
    Next k
    Err.Raise vbObjectError + 29, "EcPaso", "Micro-paso desconocido: " & codigo
End Function

' Los terminos de un paso como texto: el paso solo ("" -> "F1"); si no,
' las lineas sueltas y despues los productos agrupados por su campo, que
' sale factor comun, todo en el orden de EC_LINEAS:
' "E1*(JMP + IN + OUT + MEM)", "S1*dAX*(MOV + LOAD + ALU + UNARY + IN)"
Private Function EcTexto(ByVal paso As String, ByVal terminos As Collection, ByVal nombres As Variant) As String
    Dim y As String, x As Variant, it As Variant, items As Collection, k As Long, j As Long
    Dim juntos As String, ng As Long, s As String
    y = ChrW(183)
    If terminos.Count = 1 Then
        If terminos(1) = "" Then EcTexto = paso: Exit Function
    End If
    Set items = New Collection
    For k = 0 To UBound(nombres)
        For Each x In terminos
            If x = nombres(k) Then items.Add nombres(k)
        Next x
    Next k
    For j = 0 To UBound(nombres)
        juntos = "": ng = 0
        For k = 0 To UBound(nombres)
            For Each x In terminos
                If x = nombres(k) & " " & nombres(j) Then juntos = juntos & IIf(ng > 0, " + ", "") & nombres(k): ng = ng + 1
            Next x
        Next k
        If ng = 1 Then items.Add juntos & y & nombres(j)
        If ng > 1 Then items.Add nombres(j) & y & "(" & juntos & ")"
    Next j
    For Each x In terminos
        If x = "?" Then items.Add "?"
    Next x
    If items.Count = 1 Then
        EcTexto = paso & y & items(1)
    Else
        For Each it In items
            s = s & IIf(Len(s) > 0, " + ", "") & it
        Next it
        EcTexto = paso & y & "(" & s & ")"
    End If
End Function

' Tabla del README (EF-29): bit, senal y ecuacion, En_MAR y la leyenda de
' los terminos; en espanol (por defecto, README.md) o en ingles ("en",
' README_EN.md, como EF-14). Las ecuaciones son las mismas en los dos
Public Function Doc_EcuacionesMarkdown(Optional ByVal idioma As String = "es") As String
    Dim s As String, k As Long, y As String, r As String, raya As String, pasos As String, clases As String, ops As String
    y = ChrW(183): r = ChrW(8211): raya = ChrW(8212)
    If idioma = "en" Then s = "| Bit | Signal | Activation equation |" Else s = T("| Bit | Se~nal | Ecuaci~on de activaci~on |")
    s = s & vbLf & "|---:|---|---|" & vbLf
    For k = 1 To CW_N
        s = s & "| " & (CW_N - k) & " | `" & EcNombre(k) & "` | `" & ControlEcuacion(EcNombre(k)) & "` |" & vbLf
    Next k
    s = s & "| " & raya & " | `En_MAR` | `" & ControlEcuacion("En_MAR") & "` |" & vbLf & vbLf
    pasos = "| `F1`" & r & "`F5`, `D1`" & r & "`D6`, `E1`" & r & "`E3`, `S1` | "
    clases = "| `HLT`, `NOP`, `MOV`, `LOAD`, `STORE`, `CMP`, `JMP`, `IN`, `OUT` | "
    ops = "| `ADD`, `SUB`, `AND`, `OR`, `XOR`, `INC`, `DEC`, `NOT` | "
    If idioma = "en" Then
        s = s & "| Term | Equals 1 when |" & vbLf & "|---|---|" & vbLf
        s = s & pasos & "It is the micro-step being executed (the phase table above). `D2`" & r & "`D6` exist only for 2-byte instructions, and `E3` only for `ALU` and `CMP`. |" & vbLf
        s = s & clases & "The Decoder recognizes that instruction (`LOAD` and `STORE`, with `[dir]` or `[BX]`). |" & vbLf
        s = s & "| `ALU` | A two-operand operation that keeps its result: `ADD`, `SUB`, `AND`, `OR` or `XOR`. |" & vbLf
        s = s & "| `UNARY` | `INC`, `DEC` or `NOT`. |" & vbLf
        s = s & "| `JCC` | A conditional jump: `JZ`, `JNZ`, `JC`, `JNC`, `JS` or `JNS`. |" & vbLf
        s = s & ops & "That ALU operation (`CMP` subtracts like `SUB`). |" & vbLf
        s = s & "| `IMM` " & y & " `MEM` " & y & " `BXI` | The second operand is immediate " & y & " an operand is a direct address `[dir]` " & y & " an operand is `[BX]`. |" & vbLf
        s = s & "| `dAX`" & r & "`dDX` " & y & " `sAX`" & r & "`sDX` | The destination (first operand) " & y & " the source (second operand) is that register. |" & vbLf
        s = s & "| `COND` | The condition tested by `CHK` in `E1` holds; it only matters in `E2` of `JCC`. |" & vbLf
        s = s & "| `" & y & "` " & y & " `+` | Logical AND " & y & " OR. |" & vbLf
        s = s & "| `En_MAR` | It takes no bit: it is the MAR buffer towards the external bus, active in every memory or I/O cycle. |" & vbLf
    Else
        s = s & T("| T~ermino | Vale 1 cuando |") & vbLf & "|---|---|" & vbLf
        s = s & pasos & T("Es el micro-paso en curso (la tabla de fases de arriba). `D2`") & r & T("`D6` solo existen en las instrucciones de 2 bytes, y `E3`, en `ALU` y `CMP`. |") & vbLf
        s = s & clases & T("El Decoder reconoce esa instrucci~on (`LOAD` y `STORE`, con `[dir]` o con `[BX]`). |") & vbLf
        s = s & T("| `ALU` | Una operaci~on de dos operandos que guarda el resultado: `ADD`, `SUB`, `AND`, `OR` o `XOR`. |") & vbLf
        s = s & "| `UNARY` | `INC`, `DEC` o `NOT`. |" & vbLf
        s = s & "| `JCC` | Un salto condicional: `JZ`, `JNZ`, `JC`, `JNC`, `JS` o `JNS`. |" & vbLf
        s = s & ops & T("Esa operaci~on de la ALU (`CMP` resta como `SUB`). |") & vbLf
        s = s & "| `IMM` " & y & " `MEM` " & y & " `BXI` | El segundo operando es inmediato " & y & T(" un operando es una direcci~on directa `[dir]` ") & y & " un operando es `[BX]`. |" & vbLf
        s = s & "| `dAX`" & r & "`dDX` " & y & " `sAX`" & r & "`sDX` | El destino (primer operando) " & y & " la fuente (segundo operando) es ese registro. |" & vbLf
        s = s & T("| `COND` | Se cumple la condici~on que evalu~o `CHK` en `E1`; solo cuenta en el `E2` de `JCC`. |") & vbLf
        s = s & "| `" & y & "` " & y & " `+` | Y " & y & T(" O l~ogicos. |") & vbLf
        s = s & T("| `En_MAR` | No ocupa un bit: es el buffer del MAR hacia el bus externo, activo en cada ciclo de memoria o de E/S. |") & vbLf
    End If
    Doc_EcuacionesMarkdown = s
End Function

' --- evaluacion del texto de una ecuacion -----------------------------------
' Una ecuacion como suma de productos: Array de terminos, cada uno un Array
' de literales " a " (con un espacio a cada lado). Admite "+", el producto
' ChrW(183) y parentesis anidados; "0" no vale nunca
Private Function EcCompilar(ByVal texto As String) As Variant
    Dim pos As Long, dnf As Collection, r() As Variant, k As Long, term As Variant, v As Variant, j As Long
    pos = 1
    Set dnf = EcSuma(texto, pos)
    EcBlancos texto, pos
    If pos <= Len(texto) Then Err.Raise vbObjectError + 29, "EcCompilar", "Sobra texto en: " & texto
    ReDim r(0 To dnf.Count - 1)
    For Each term In dnf
        v = Split(Trim$(term), " ")
        For j = 0 To UBound(v)
            v(j) = " " & v(j) & " "
        Next j
        r(k) = v
        k = k + 1
    Next term
    EcCompilar = r
End Function

Private Function EcSuma(ByVal s As String, ByRef pos As Long) As Collection
    Dim r As Collection, x As Variant
    Set r = New Collection
    Do
        For Each x In EcProducto(s, pos)
            r.Add x
        Next x
        EcBlancos s, pos
        If pos > Len(s) Then Exit Do
        If Mid$(s, pos, 1) <> "+" Then Exit Do
        pos = pos + 1
    Loop
    Set EcSuma = r
End Function

' Cada termino es un String " a b " con sus literales
Private Function EcProducto(ByVal s As String, ByRef pos As Long) As Collection
    Dim r As Collection, n As Collection, a As Variant, b As Variant
    Set r = New Collection
    r.Add " "
    Do
        Set n = New Collection
        For Each b In EcFactor(s, pos)
            For Each a In r
                n.Add a & Mid$(b, 2)
            Next a
        Next b
        Set r = n
        EcBlancos s, pos
        If pos > Len(s) Then Exit Do
        If Mid$(s, pos, 1) <> ChrW(183) Then Exit Do
        pos = pos + 1
    Loop
    Set EcProducto = r
End Function

Private Function EcFactor(ByVal s As String, ByRef pos As Long) As Collection
    Dim r As Collection, ini As Long
    EcBlancos s, pos
    If Mid$(s, pos, 1) = "(" Then
        pos = pos + 1
        Set r = EcSuma(s, pos)
        EcBlancos s, pos
        If Mid$(s, pos, 1) <> ")" Then Err.Raise vbObjectError + 29, "EcFactor", "Falta ) en: " & s
        pos = pos + 1
    Else
        ini = pos
        Do While pos <= Len(s)
            If Not (Mid$(s, pos, 1) Like "[A-Za-z0-9_]") Then Exit Do
            pos = pos + 1
        Loop
        If pos = ini Then Err.Raise vbObjectError + 29, "EcFactor", "Se esperaba un nombre en: " & s
        Set r = New Collection
        r.Add " " & Mid$(s, ini, pos - ini) & " "
    End If
    Set EcFactor = r
End Function

Private Sub EcBlancos(ByVal s As String, ByRef pos As Long)
    Do While pos <= Len(s)
        If Mid$(s, pos, 1) <> " " Then Exit Do
        pos = pos + 1
    Loop
End Sub

' True si algun termino tiene todos sus literales en ctx (" F1 ALU dAX ")
Private Function EcVale(ByVal dnf As Variant, ByVal ctx As String) As Boolean
    Dim term As Variant, k As Long, bien As Boolean
    For Each term In dnf
        bien = True
        For k = 0 To UBound(term)
            If InStr(ctx, term(k)) = 0 Then bien = False: Exit For
        Next k
        If bien Then EcVale = True: Exit Function
    Next term
End Function

' Evalua ecuaciones en cada micro-paso de los opcodes pedidos ("" = los
' 256; si no, en hex separados por espacios: "C0 C8"), con COND = 0 y 1, y
' las compara con la palabra de ControlDerivar. senal = "": las 33, con su
' texto de ControlEcuacion; si no, solo esa, con el texto dado. En_MAR se
' evalua con las senales activas de la palabra. "opcodes|pasos|diferencias|primera"
Private Function EcRevisar(ByVal opcodes As String, ByVal senal As String, ByVal texto As String) As String
    Dim dnf(1 To CW_N + 1) As Variant, usar(1 To CW_N + 1) As Boolean, k As Long, lista As Variant, n As Long
    Dim op As Long, cond As Long, filas As Collection, f As Variant, base As String, ctx As String, activas As String
    Dim h As String, vale As Boolean, real As Boolean, pasos As Long, mal As Long, primera As String
    For k = 1 To CW_N + 1
        If Len(senal) = 0 Then
            dnf(k) = EcCompilar(ControlEcuacion(EcNombre(k))): usar(k) = True
        ElseIf EcNombre(k) = senal Then
            dnf(k) = EcCompilar(texto): usar(k) = True
        End If
    Next k
    If Len(Trim$(opcodes)) = 0 Then
        ReDim lista(0 To 255)
        For k = 0 To 255: lista(k) = k: Next k
    Else
        lista = Split(Trim$(opcodes), " ")
        For k = 0 To UBound(lista): lista(k) = CLng("&H" & lista(k)): Next k
    End If
    For n = 0 To UBound(lista)
        op = lista(n)
        Set filas = MicroprogramaDe(op)
        For cond = 0 To 1
            base = EcLineas(op, cond)
            For Each f In filas
                h = ControlDerivar(CStr(f(3)), CStr(f(4)), CStr(f(5)), cond = 1)
                ctx = " " & f(1) & base
                activas = " " & ControlActivas(h) & " "
                pasos = pasos + 1
                For k = 1 To CW_N + 1
                    If usar(k) Then
                        If k <= CW_N Then
                            vale = EcVale(dnf(k), ctx): real = (Mid$(h, k, 1) = "1")
                        Else
                            vale = EcVale(dnf(k), activas)
                            real = EstaActiva(h, "MEM_R") Or EstaActiva(h, "MEM_W") Or EstaActiva(h, "IO_R") Or EstaActiva(h, "IO_W")
                        End If
                        If vale <> real Then
                            mal = mal + 1
                            If Len(primera) = 0 Then primera = EcNombre(k) & " en " & HexH(op) & " " & f(1) & " COND=" & cond & _
                                                             ": la ecuacion da " & IIf(vale, 1, 0) & " y la palabra " & IIf(real, 1, 0)
                        End If
                    End If
                Next k
            Next f
        Next cond
    Next n
    EcRevisar = (UBound(lista) + 1) & "|" & pasos & "|" & mal & "|" & primera
End Function

' "OK 256 opcodes, 4436 micro-pasos (COND = 0 y 1), 33 ecuaciones: 0
' diferencias" o "MAL ..." con la primera diferencia
Public Function Test_EcuacionesRevisar(Optional ByVal opcodes As String = "") As String
    Dim r As Variant
    On Error GoTo fallo
    r = Split(EcRevisar(opcodes, "", ""), "|")
    Test_EcuacionesRevisar = IIf(r(2) = "0", "OK ", "MAL ") & r(0) & " opcodes, " & r(1) & " micro-pasos (COND = 0 y 1), 33 ecuaciones: " & _
                             r(2) & " diferencias" & IIf(Len(r(3)) > 0, " (primera: " & r(3) & ")", "")
    Exit Function
fallo:
    Test_EcuacionesRevisar = "ERR " & Err.Description
End Function

' Control negativo: un texto cualquiera para una senal, en los 256
' opcodes. "N diferencias en M micro-pasos (primera: ...)"
Public Function Test_EcuacionEvaluar(ByVal senal As String, ByVal texto As String) As String
    Dim r As Variant
    On Error GoTo fallo
    If EcIndice(senal) = 0 Then Test_EcuacionEvaluar = "ERR senal desconocida: " & senal: Exit Function
    r = Split(EcRevisar("", senal, texto), "|")
    Test_EcuacionEvaluar = r(2) & " diferencias en " & r(1) & " micro-pasos" & IIf(Len(r(3)) > 0, " (primera: " & r(3) & ")", "")
    Exit Function
fallo:
    Test_EcuacionEvaluar = "ERR " & Err.Description
End Function

' Ejecuta hasta n micro-operaciones (o hasta HLT) y comprueba en cada una
' que la ecuacion de En_MAR, con las senales de la palabra emitida, da lo
' mismo que el buffer MARX del bus externo. "OK 310 pasos, 41 con En_MAR"
Public Function Test_EnMarRevisar(ByVal n As Long) As String
    Dim dnf As Variant, k As Long, vale As Boolean, activos As Long
    On Error GoTo fallo
    dnf = EcCompilar(ControlEcuacion("En_MAR"))
    For k = 1 To n
        If Not MicroPaso() Then Exit For
        vale = EcVale(dnf, " " & ControlActivas(ControlPalabra()) & " ")
        If vale <> EmiteTri("MARX") Then
            Test_EnMarRevisar = "MAL " & UltimoCodigo() & " paso " & k & ": En_MAR = " & IIf(vale, 1, 0) & ", MARX " & TriComp("MARX")
            Exit Function
        End If
        If vale Then activos = activos + 1
    Next k
    Test_EnMarRevisar = "OK " & (k - 1) & " pasos, " & activos & " con En_MAR"
    Exit Function
fallo:
    Test_EnMarRevisar = "ERR " & Err.Description
End Function

' =====================================================================
'  AYUDAS
' =====================================================================
Private Sub Activar(ByRef h As String, ByVal senal As String)
    Dim p As Long
    p = Posicion(senal)
    If p > 0 Then Mid$(h, p, 1) = "1"
End Sub

Private Function EstaActiva(ByVal h As String, ByVal senal As String) As Boolean
    Dim p As Long
    p = Posicion(senal)
    If p > 0 Then EstaActiva = (Mid$(h, p, 1) = "1")
End Function

Private Function Bit(ByVal h As String, ByVal senal As String) As String
    If EstaActiva(h, senal) Then Bit = "1" Else Bit = "0"
End Function

' Posicion de una senal en la cadena (1 = bit 31); 0 si no existe
Private Function Posicion(ByVal senal As String) As Long
    Posicion = Indice(CW_NOMBRES, senal) + 1
End Function

' Posicion (desde 0) de una palabra en una lista separada por espacios; -1
' si no esta
Private Function Indice(ByVal lista As String, ByVal palabra As String) As Long
    Dim v As Variant, k As Long
    If Len(palabra) = 0 Then Indice = -1: Exit Function
    v = Split(lista, " ")
    For k = 0 To UBound(v)
        If v(k) = palabra Then Indice = k: Exit Function
    Next k
    Indice = -1
End Function

Private Function Elemento(ByVal lista As String, ByVal k As Long) As String
    Dim v As Variant
    v = Split(lista, " ")
    If k >= 0 And k <= UBound(v) Then Elemento = v(k)
End Function

Private Function Elementos(ByVal lista As String) As Long
    Elementos = UBound(Split(lista, " ")) + 1
End Function

' Valor de una cadena de bits ("1010" = 10)
Private Function Bits(ByVal b As String) As Long
    Dim k As Long
    For k = 1 To Len(b)
        Bits = Bits * 2 + IIf(Mid$(b, k, 1) = "1", 1, 0)
    Next k
End Function

Private Function Bin4(ByVal v As Long) As String
    Dim k As Long
    For k = 3 To 0 Step -1
        Bin4 = Bin4 & IIf((v And (2 ^ k)) <> 0, "1", "0")
    Next k
End Function
