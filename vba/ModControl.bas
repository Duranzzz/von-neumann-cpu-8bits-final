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
