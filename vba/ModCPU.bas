Attribute VB_Name = "ModCPU"
Option Explicit

' =====================================================================
'  ModCPU - registros, flags y ALU.
'
'  El estado vive en la hoja oculta _CPU (columna B, una fila por
'  registro). Asi sobrevive aunque el proyecto VBA se reinicie, y el
'  control deslizante y la casilla "Animar" pueden enlazarse a celdas.
'
'  Todos los registros son de 8 bits (0..255) salvo el MAR, de 9: lleva
'  direcciones virtuales 000h-1FFh. El PC sigue siendo de 8 bits porque
'  el codigo vive en 000h-0FFh.
'  Registros de proposito general: AX (acumulador), BX, CX (contador de
'  bucles) y DX (datos y E/S), todos enganchados al bus interno de datos.
' =====================================================================

Public Const R_PC As Long = 1
Public Const R_IROP As Long = 2        ' IR: byte de opcode
Public Const R_IRARG As Long = 3       ' IR: byte de operando (inmediato o direccion)
Public Const R_MAR As Long = 4
Public Const R_MDR As Long = 5
Public Const R_AX As Long = 6
Public Const R_BX As Long = 7
Public Const R_REN1 As Long = 8        ' registros de entrada de la ALU (temporales)
Public Const R_REN2 As Long = 9
Public Const R_ALU As Long = 10        ' latch de salida de la ALU
Public Const R_ZF As Long = 11
Public Const R_CF As Long = 12
Public Const R_SF As Long = 13
Public Const R_OF As Long = 14
Public Const R_FASE As Long = 15       ' FETCH | DECODE | EXECUTE | STORE | HALT | READY
Public Const R_MICRO As Long = 16      ' proxima micro-operacion a ejecutar (fila en _Micro)
Public Const R_NMICRO As Long = 17     ' micro-operaciones de la instruccion en curso
Public Const R_CICLOS As Long = 18     ' micro-operaciones ejecutadas (ciclos de reloj T)
Public Const R_INSTR As Long = 19      ' instrucciones completadas
Public Const R_HALT As Long = 20
Public Const R_CORRIENDO As Long = 21
Public Const R_PAUSA As Long = 22
Public Const R_VELOC As Long = 23      ' enlazada al control deslizante (1..10)
Public Const R_ANIMAR As Long = 24     ' enlazada a la casilla "Animar datos"
Public Const R_SALTO As Long = 25      ' 1 si el salto condicional se toma
Public Const R_PROGOK As Long = 26     ' 1 si hay un programa ensamblado en memoria
Public Const R_LOGN As Long = 27
Public Const R_PCINSTR As Long = 28    ' direccion donde empezo la instruccion en curso
Public Const R_ULTMEM As Long = 29     ' ultima celda accedida (-1 ninguna)
Public Const R_ULTMEMT As Long = 30    ' "R" lectura | "W" escritura
Public Const R_ULTPC As Long = 31      ' celda marcada como PC en la matriz
Public Const R_ULTLINEA As Long = 32   ' fila del editor resaltada
Public Const R_SEL As Long = 33        ' direccion en el Selector
' CX y DX van al final para no mover las filas anteriores, que enlazan los
' controles de la hoja (velocidad y "Animar datos")
Public Const R_CX As Long = 34
Public Const R_DX As Long = 35
Public Const R_ELEGIDO As Long = 36    ' 1 si se acaba de elegir un programa del catalogo: LOAD lo carga
Public Const R_ENCENDIDO As Long = 37  ' 1 encendido, 0 apagado (boton Power, T53)
' FAULT (EF-24): la causa del fallo que detuvo la CPU ("" ninguno) y su
' direccion (-1 ninguna); 1 si el PC paso de FFh a 00h al incrementarse y
' ningun salto lo cargo despues
Public Const R_FALLO As Long = 38
Public Const R_FALLODIR As Long = 39
Public Const R_PCVUELTA As Long = 40

' =====================================================================
'  ESTADO
' =====================================================================
Public Function CpuGet(ByVal r As Long) As Variant
    CpuGet = ThisWorkbook.Worksheets(HOJA_CPU).Cells(r, 2).Value
End Function

Public Function CpuNum(ByVal r As Long) As Long
    CpuNum = CLng(Val(CStr(ThisWorkbook.Worksheets(HOJA_CPU).Cells(r, 2).Value)))
End Function

Public Sub CpuSet(ByVal r As Long, ByVal v As Variant)
    ThisWorkbook.Worksheets(HOJA_CPU).Cells(r, 2).Value = v
End Sub

' Fila de estado de un registro visible por su nombre
Public Function FilaReg(ByVal reg As String) As Long
    Select Case UCase$(reg)
        Case "PC": FilaReg = R_PC
        Case "IROP": FilaReg = R_IROP
        Case "IRARG", "IR": FilaReg = R_IRARG
        Case "MAR": FilaReg = R_MAR
        Case "MDR": FilaReg = R_MDR
        Case "AX": FilaReg = R_AX
        Case "BX": FilaReg = R_BX
        Case "CX": FilaReg = R_CX
        Case "DX": FilaReg = R_DX
        Case "REN1": FilaReg = R_REN1
        Case "REN2": FilaReg = R_REN2
        Case "ALU": FilaReg = R_ALU
        Case "SEL": FilaReg = R_SEL
        Case "UNO": FilaReg = 0
        Case Else: FilaReg = -1
    End Select
End Function

Public Function RegLeer(ByVal reg As String) As Long
    Dim f As Long
    f = FilaReg(reg)
    If f = 0 Then RegLeer = 1: Exit Function        ' la constante "1" de INC/DEC
    If f < 0 Then Err.Raise vbObjectError + 1, "RegLeer", "Registro desconocido: " & reg
    RegLeer = CpuNum(f) And RegMascara(f)
End Function

' Bits de un registro: 9 el MAR (direccion virtual), 8 todos los demas
Private Function RegMascara(ByVal fila As Long) As Long
    If fila = R_MAR Then RegMascara = &H1FF Else RegMascara = &HFF
End Function

' Escribe un registro (8 bits; 9 el MAR) y refresca su chip en el diagrama
Public Sub RegEscribir(ByVal reg As String, ByVal v As Long)
    Dim f As Long
    f = FilaReg(reg)
    If f > 0 Then v = v And RegMascara(f)
    If f <= 0 Then Err.Raise vbObjectError + 2, "RegEscribir", "Registro no escribible: " & reg
    CpuSet f, v
    RegPintar reg
    If UCase$(reg) = "MAR" Then MemVentana v
End Sub

' True para los registros de proposito general (AX, BX, CX, DX)
Public Function EsRegGeneral(ByVal reg As String) As Boolean
    Select Case UCase$(reg)
        Case "AX", "BX", "CX", "DX": EsRegGeneral = True
    End Select
End Function

' Texto del chip de un registro
Public Function RegTexto(ByVal reg As String) As String
    Dim v As Long
    Select Case UCase$(reg)
        Case "AX", "BX", "CX", "DX"
            v = RegLeer(reg)
            RegTexto = HexH(v) & " (" & v & ")"
        Case "IROP", "IRARG", "IR"
            RegTexto = TextoIR()
        Case "MAR"
            RegTexto = HexV(RegLeer(reg))
        Case Else
            RegTexto = HexH(RegLeer(reg))
    End Select
End Function

' IR = opcode + operando. Si la instruccion es de 1 byte, el operando
' no se usa y se muestra "--".
Public Function TextoIR() As String
    Dim op As Long
    op = CpuNum(R_IROP) And &HFF
    If IsaExiste(op) Then
        If IsaInfo(op).Bytes = 1 Then TextoIR = Hex2(op) & " --": Exit Function
    End If
    TextoIR = Hex2(op) & " " & Hex2(CpuNum(R_IRARG))
End Function

Public Sub RegPintar(ByVal reg As String)
    Select Case UCase$(reg)
        Case "IROP", "IRARG", "IR": FijarTexto "VAL_IR", TextoIR()
        Case "ALU", "UNO": ' sin chip propio
        Case Else: FijarTexto "VAL_" & UCase$(reg), RegTexto(reg)
    End Select
End Sub

' =====================================================================
'  FLAGS
' =====================================================================
Public Sub FlagEscribir(ByVal flag As String, ByVal b As Boolean)
    Dim r As Long, s As Shape
    Select Case flag
        Case "ZF": r = R_ZF
        Case "CF": r = R_CF
        Case "SF": r = R_SF
        Case "OF": r = R_OF
    End Select
    CpuSet r, IIf(b, 1, 0)
    Set s = Forma("FLAG_" & flag)
    If s Is Nothing Then Exit Sub
    s.TextFrame2.TextRange.Text = IIf(b, "1", "0")
    If b Then
        s.Fill.ForeColor.RGB = RGB(30, 58, 95)
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    Else
        s.Fill.ForeColor.RGB = RGB(255, 255, 255)
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
    End If
End Sub

Public Function FlagLeer(ByVal flag As String) As Boolean
    Select Case flag
        Case "ZF": FlagLeer = (CpuNum(R_ZF) = 1)
        Case "CF": FlagLeer = (CpuNum(R_CF) = 1)
        Case "SF": FlagLeer = (CpuNum(R_SF) = 1)
        Case "OF": FlagLeer = (CpuNum(R_OF) = 1)
    End Select
End Function

Public Function TextoFlags() As String
    TextoFlags = "ZF=" & CpuNum(R_ZF) & " CF=" & CpuNum(R_CF) & _
                 " SF=" & CpuNum(R_SF) & " OF=" & CpuNum(R_OF)
End Function

' Evalua la condicion de un salto ("ZF=1", "CF=0"...). "" = incondicional.
Public Function CondicionCumple(ByVal cond As String) As Boolean
    If Len(cond) = 0 Then CondicionCumple = True: Exit Function
    CondicionCumple = (FlagLeer(Left$(cond, 2)) = (Right$(cond, 1) = "1"))
End Function

' =====================================================================
'  ALU
'  Calcula a <op> b en 8 bits y actualiza SOLO los flags que la
'  instruccion altera (semantica x86):
'    ADD        CF = acarreo (resultado > 255)
'    SUB / CMP  CF = prestamo (a < b)
'    OF         desbordamiento con signo (complemento a 2)
'    INC / DEC  no tocan CF
'    AND OR XOR CF = 0, OF = 0
'    NOT        no altera ningun flag
'
'  conFlags = False: la ALU calcula pero el Sequencer no habilita la carga
'  del registro de estado. Es el caso de PC <- PC + 1 en FETCH: si el
'  incremento tocara ZF, un CMP seguido de JZ perderia su resultado al
'  buscar el JZ.
' =====================================================================
Public Function AluOperar(ByVal mn As String, ByVal a As Long, ByVal b As Long, _
                          Optional ByVal conFlags As Boolean = True) As Long
    Dim r As Long, bruto As Long
    a = a And &HFF: b = b And &HFF

    If Not conFlags Then
        Select Case mn
            Case "INC": r = (a + 1) And &HFF
            Case "ADD": r = (a + b) And &HFF
            Case Else: Err.Raise vbObjectError + 4, "AluOperar", "Solo INC y ADD admiten operar sin flags: " & mn
        End Select
        CpuSet R_ALU, r
        AluOperar = r
        Exit Function
    End If

    Select Case mn
        Case "ADD"
            bruto = a + b
            r = bruto And &HFF
            FlagEscribir "CF", (bruto > 255)
            FlagEscribir "OF", (((a Xor r) And (b Xor r) And &H80) <> 0)
        Case "SUB", "CMP"
            bruto = a - b
            r = (bruto + 256) And &HFF
            FlagEscribir "CF", (a < b)
            FlagEscribir "OF", (((a Xor b) And (a Xor r) And &H80) <> 0)
        Case "INC"
            r = (a + 1) And &HFF
            FlagEscribir "OF", (a = &H7F)
        Case "DEC"
            r = (a + 255) And &HFF
            FlagEscribir "OF", (a = &H80)
        Case "AND": r = a And b: FlagEscribir "CF", False: FlagEscribir "OF", False
        Case "OR":  r = a Or b:  FlagEscribir "CF", False: FlagEscribir "OF", False
        Case "XOR": r = a Xor b: FlagEscribir "CF", False: FlagEscribir "OF", False
        Case "NOT"
            r = (Not a) And &HFF
            CpuSet R_ALU, r
            AluOperar = r
            Exit Function                  ' NOT no altera flags
        Case Else
            Err.Raise vbObjectError + 3, "AluOperar", "Operacion ALU desconocida: " & mn
    End Select

    FlagEscribir "ZF", (r = 0)
    FlagEscribir "SF", ((r And &H80) <> 0)
    CpuSet R_ALU, r
    AluOperar = r
End Function

' =====================================================================
'  REINICIO Y REPINTADO
' =====================================================================
' RESET: registros y PC a cero (la memoria no se toca).
Public Sub CpuReset()
    Dim r As Long
    For r = R_PC To R_OF
        CpuSet r, 0
    Next r
    CpuSet R_CX, 0
    CpuSet R_DX, 0
    CpuSet R_FASE, "READY"
    CpuSet R_MICRO, 0
    CpuSet R_NMICRO, 0
    CpuSet R_CICLOS, 0
    CpuSet R_INSTR, 0
    CpuSet R_HALT, 0
    CpuSet R_SALTO, 0
    CpuSet R_PCINSTR, 0
    CpuSet R_SEL, 0
    CpuSet R_FALLO, ""
    CpuSet R_FALLODIR, -1
    CpuSet R_PCVUELTA, 0
    FalloApagar                        ' la lampara FAULT y el recuadro de su celda (EF-24)
    CpuPintarTodo
End Sub

Public Sub CpuPintarTodo()
    Dim n As Variant
    For Each n In Array("PC", "IR", "MAR", "MDR", "AX", "BX", "CX", "DX", "REN1", "REN2", "SEL")
        RegPintar CStr(n)
    Next n
    FlagEscribir "ZF", FlagLeer("ZF")
    FlagEscribir "CF", FlagLeer("CF")
    FlagEscribir "SF", FlagLeer("SF")
    FlagEscribir "OF", FlagLeer("OF")
    MemVentana CpuNum(R_MAR)
End Sub
