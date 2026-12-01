Attribute VB_Name = "ModSecuenciador"
Option Explicit

' =====================================================================
'  ModSecuenciador - la Unidad de Control.
'
'  Cada instruccion se descompone en micro-operaciones agrupadas en las
'  4 fases del ciclo de instruccion:
'
'    FETCH    F1 MAR <- PC      F2 MDR <- M[MAR]   F3 IR <- MDR
'             F4-F5 PC <- PC+1 en la ALU (no hay incrementador propio):
'                   F4 ALU INC con Operand 1 = PC y Operand 2 = 1 (sin flags)
'                   F5 PC <- ALU
'    DECODE   D1 el Decodificador interpreta el opcode
'             (si la instruccion ocupa 2 bytes, prepara el operando:
'              D2 MAR <- PC  D3 MDR <- M[MAR]  D4 IR.op <- MDR  D5-D6 PC <- PC+1)
'
'  El Sequencer maneja la ALU con tres senales: Operand 1 (selector: TMP1 o
'  PC), Operand 2 (selector: TMP2 o la constante 1) y Operation (ADD, SUB,
'  INC, DEC, AND, OR, XOR, NOT).
'    EXECUTE  la ALU opera, se accede a memoria o se evalua el salto
'    STORE    write-back: resultado al registro destino o a memoria
'
'  El microprograma de la instruccion en curso se escribe en la hoja
'  oculta _Micro (A fase | B codigo | C texto RTL | D accion | E arg1 | F arg2)
'  y se ejecuta una fila por cada pulso de reloj (STEP).
'
'  Acciones:  XFER src dst | MEMREAD tipo | MEMWRITE | DECODE
'             (src IRDIR = direccion de 9 bits de LOAD/STORE: A8 del opcode
'              y el byte de operando; con [BX], XFER BX MAR, EF-22)
'             ALU op (INCPC = PC + 1 sin flags) | CHK cond | JMPIF | HALT | NOTA
'             IOREAD | IOWRITE   (src IRPORT = puerto del opcode de IN/OUT)
'  MEMREAD y MEMWRITE pasan por la interfaz de acceso (ModAcceso); tipo =
'  ACC_INSTR en la busqueda de la instruccion (F2, D3) y ACC_DATO en E2.
'  IOREAD e IOWRITE (T27) no pasan por ella: el puerto va en el bus de
'  direcciones y la linea es IO_R o IO_W. En la micro-palabra (T14):
'    IOREAD   IO_R + En_KBD + Ld_MDR   el teclado pone la cabeza de su cola
'                                      en el bus de datos (00h si esta vacia)
'    IOWRITE  IO_W + En_MDR + Ld_LCD   el latch del LCD toma el dato del MDR
'  En_KBD y Ld_LCD vuelven a 0 al empezar la micro-operacion siguiente.
'
'  Micro-palabra (T14): al terminar cada micro-operacion, ControlEmitir
'  (ModControl) deriva de su accion el vector horizontal de 32 senales,
'  pinta el panel y la fila del Log lleva la palabra en hex, binario y
'  vertical.
'
'  FAULT (EF-24): un fallo de ejecucion detiene la CPU, enciende en rojo la
'  lampara FAULT de la Unidad de Control con la causa y la direccion,
'  rodea en rojo la celda de la matriz y escribe una fila FAULT en el Log,
'  detras de la de su micro-operacion. Causas (R_FALLO):
'    OPCODE     opcode invalido o reservado (D1)
'    PUERTO     opcode B8h-BFh: del grupo de E/S, pero sin dispositivo; solo
'               B0h-B7h tienen puerto (KBD = 00h, LCD = 01h) (D1)
'    PC         el PC de 8 bits paso de FFh a 00h al incrementarse y ningun
'               salto lo cargo: la busqueda siguiente (F1 o D2) no sale al bus
'    DATO       F2 trae un byte que el cargador marco como dato (DB, el
'               origen de EF-13): el PC entro en la zona de datos
'    RESERVADA  un acceso de memoria (E2 de LOAD, S1 de STORE, tambien con
'               [BX]) cuya pagina estuviera en el marco 7 de E/S. La MMU
'               nunca le asigna una pagina, asi que es una guarda: no sale al
'               bus. F0h-FFh es la zona reservada; E0h-EFh, la cola y el
'               bufer del LCD, solo se usan con IN y OUT
'    BUS        colision de buses (T15, ModControl)
'  PC y RESERVADA se ven antes de la micro-operacion, que se sustituye por
'  FAULT (palabra a cero); las demas, al terminarla. RESET, LOAD y Power
'  la apagan (CpuReset -> FalloApagar).
' =====================================================================

Private Const N_MAX_MICRO As Long = 40

' FAULT (EF-24): causas (R_FALLO)
Public Const FALLO_OPCODE As String = "OPCODE"
Public Const FALLO_PUERTO As String = "PUERTO"
Public Const FALLO_PC As String = "PC"
Public Const FALLO_DATO As String = "DATO"
Public Const FALLO_RESERVADA As String = "RESERVADA"
Public Const FALLO_BUS As String = "BUS"
' colores de la lampara (BGR)
Private Const C_FALLO_ON As Long = 192            ' C00000 rojo
Private Const C_FALLO_ON_LINEA As Long = 127      ' 7F0000
Private Const C_FALLO_OFF As Long = 15921906      ' F2F2F2 gris
Private Const C_FALLO_OFF_LINEA As Long = 12566463   ' BFBFBF
Private Const C_FALLO_OFF_TEXTO As Long = 5855577    ' 595959
' una micro-operacion en curso: la fila FAULT del Log espera a la suya
Private mEnMicro As Boolean
Private mFalloLog As String

' =====================================================================
'  UN PULSO DE RELOJ = UNA MICRO-OPERACION
'  Devuelve False si la CPU no puede avanzar (HLT o sin programa).
' =====================================================================
Public Function MicroPaso() As Boolean
    If CpuNum(R_HALT) = 1 Then
        If Len(FalloCausa()) > 0 Then
            Estado T("CPU detenida por un FAULT (") & FalloNombre(FalloCausa()) & T("). RESET, LOAD o Power lo apagan."), True
        Else
            Estado T("CPU detenida por HLT. Pulsa RESET (o LOAD para recargar el programa)."), False
        End If
        MicroPaso = False: Exit Function
    End If
    If CpuNum(R_PROGOK) <> 1 Then
        Estado T("No hay programa en memoria: escr~ibelo y pulsa LOAD."), True
        MicroPaso = False: Exit Function
    End If

    If CpuNum(R_MICRO) < 1 Or CpuNum(R_MICRO) > CpuNum(R_NMICRO) Then IniciarInstruccion

    MicroEjecutar CpuNum(R_MICRO)
    CpuSet R_CICLOS, CpuNum(R_CICLOS) + 1
    CpuSet R_MICRO, CpuNum(R_MICRO) + 1

    If CpuNum(R_MICRO) > CpuNum(R_NMICRO) Then
        CpuSet R_INSTR, CpuNum(R_INSTR) + 1
        If CpuNum(R_HALT) = 1 Then CpuSet R_FASE, "HALT"
    End If
    RelojMostrar
    MicroPaso = True
End Function

' True si la proxima micro-operacion es la primera de una instruccion
Public Function EnFrontera() As Boolean
    EnFrontera = (CpuNum(R_MICRO) < 1 Or CpuNum(R_MICRO) > CpuNum(R_NMICRO))
End Function

' =====================================================================
'  CONSTRUCCION DEL MICROPROGRAMA
' =====================================================================
Private Sub LimpiarMicro()
    Hoja(HOJA_MICRO).Range("A2:F" & (N_MAX_MICRO + 1)).ClearContents
    CpuSet R_NMICRO, 0
End Sub

Private Sub AM(ByVal fase As String, ByVal codigo As String, ByVal texto As String, _
               ByVal accion As String, Optional ByVal a1 As String = "", Optional ByVal a2 As String = "")
    Dim f As Long
    ' MicroprogramaDe (EF-29): con la lista de ModControl abierta, la fila va
    ' a ella y no a la hoja _Micro
    If ControlListando() Then
        ControlAnotarFila Array(fase, codigo, texto, accion, a1, a2)
        Exit Sub
    End If
    f = CpuNum(R_NMICRO) + 2
    With Hoja(HOJA_MICRO)
        .Cells(f, 1).Value = fase
        .Cells(f, 2).Value = codigo
        .Cells(f, 3).Value = T(texto)
        .Cells(f, 4).Value = accion
        .Cells(f, 5).Value = a1
        .Cells(f, 6).Value = a2
    End With
    CpuSet R_NMICRO, CpuNum(R_NMICRO) + 1
End Sub

Private Sub IniciarInstruccion()
    Dim pc As Long, fila As Long
    pc = CpuNum(R_PC)
    CpuSet R_PCINSTR, pc
    LimpiarMicro
    AgregarBusqueda
    CpuSet R_MICRO, 1

    fila = MemFilaEditor(pc)
    EditorResaltar fila
    MemMarcarPC pc
    DecodLimpiar
    MicroTitulo T("Microprogram: instrucci~on en ") & HexH(pc)
    MicroListaMostrar
End Sub

' FETCH y D1, iguales en todas las instrucciones
Private Sub AgregarBusqueda()
    AM "FETCH", "F1", "MAR <- PC", "XFER", "PC", "MAR"
    AM "FETCH", "F2", "MDR <- M[MAR]", "MEMREAD", ACC_INSTR
    AM "FETCH", "F3", "IR <- MDR", "XFER", "MDR", "IROP"
    AgregarIncPC "FETCH", "F", 4
    AM "DECODE", "D1", "Decodificar el opcode del IR", "DECODE"
End Sub

' El microprograma completo de un opcode, sin ejecutarlo ni tocar la hoja
' _Micro (EF-29): las mismas filas que escriben IniciarInstruccion y
' CompletarMicroprograma, cada una Array(fase, codigo, texto, accion, a1,
' a2), con el texto sin T(). Un opcode invalido o reservado se queda en D1,
' como en la CPU. Lo usan las ecuaciones de la micro-palabra (ModControl)
Public Function MicroprogramaDe(ByVal op As Long) As Collection
    Dim lista As Collection
    On Error GoTo fallo
    Set lista = New Collection
    ControlListaAbrir lista
    AgregarBusqueda
    If IsaExiste(op) And Len(IsaReservado(op)) = 0 Then CompletarMicroprograma op
    ControlListaAbrir Nothing
    Set MicroprogramaDe = lista
    Exit Function
fallo:
    ControlListaAbrir Nothing
    Err.Raise Err.Number, "MicroprogramaDe", Err.Description
End Function

' Se llama al ejecutar D1: ya se conoce el opcode, se completa el resto
Private Sub CompletarMicroprograma(ByVal op As Long)
    Dim i As TInstr, d As String, src As String, cond As String
    i = IsaInfo(op)

    If i.Bytes = 2 Then
        AM "DECODE", "D2", "MAR <- PC", "XFER", "PC", "MAR"
        AM "DECODE", "D3", "MDR <- M[MAR]", "MEMREAD", ACC_INSTR
        AM "DECODE", "D4", "IR.op <- MDR", "XFER", "MDR", "IRARG"
        AgregarIncPC "DECODE", "D", 5
    End If

    If i.Op2 = "IMM" Then src = "IRARG" Else src = i.Op2
    d = i.Op1

    Select Case i.Grupo
        Case "CTRL"
            If i.Mnem = "HLT" Then
                ' HLT para el reloj en EXECUTE: no hay fase STORE detras
                AM "EXECUTE", "E1", "Detener el reloj", "HALT"
            Else
                AM "EXECUTE", "E1", "NOP: no hay operaci~on", "NOTA"
                AM "STORE", "S1", "Sin escritura", "NOTA"
            End If

        Case "TRANS"
            AM "EXECUTE", "E1", "MOV no usa la ALU: los flags no cambian", "NOTA"
            AM "STORE", "S1", d & " <- " & Nombre(src), "XFER", src, d

        ' E1 forma la direccion virtual de 9 bits: el bit A8 del opcode y
        ' los 8 bits bajos del operando (IRDIR). Con [BX] (EF-22), la
        ' direccion es BX: MAR <- BX por el camino de direcciones (En_BX,
        ' Ld_MAR), con A8 = 0
        Case "MEMR"            ' LOAD reg, [dir] | LOAD reg, [BX]
            If i.Op2 = "BXI" Then
                AM "EXECUTE", "E1", "MAR <- BX", "XFER", "BX", "MAR"
            Else
                AM "EXECUTE", "E1", "MAR <- (A8, IR.op)", "XFER", "IRDIR", "MAR"
            End If
            AM "EXECUTE", "E2", "MDR <- M[MAR]", "MEMREAD", ACC_DATO
            AM "STORE", "S1", d & " <- MDR", "XFER", "MDR", d

        Case "MEMW"            ' STORE [dir], reg | STORE [BX], reg
            If i.Op1 = "BXI" Then
                AM "EXECUTE", "E1", "MAR <- BX", "XFER", "BX", "MAR"
            Else
                AM "EXECUTE", "E1", "MAR <- (A8, IR.op)", "XFER", "IRDIR", "MAR"
            End If
            AM "EXECUTE", "E2", "MDR <- " & i.Op2, "XFER", i.Op2, "MDR"
            AM "STORE", "S1", "M[MAR] <- MDR", "MEMWRITE"

        Case "ALU", "CMP"
            AM "EXECUTE", "E1", "TMP1 <- " & d, "XFER", d, "REN1"
            AM "EXECUTE", "E2", "TMP2 <- " & Nombre(src), "XFER", src, "REN2"
            AM "EXECUTE", "E3", "ALU " & IIf(i.Mnem = "CMP", "SUB", i.Mnem) & ": Op1 = TMP1, Op2 = TMP2, flags", "ALU", i.Mnem
            If i.Grupo = "CMP" Then
                AM "STORE", "S1", "CMP descarta el resultado: solo quedan los flags", "NOTA"
            Else
                AM "STORE", "S1", d & " <- ALU", "XFER", "ALU", d
            End If

        Case "UNARIA"          ' INC, DEC, NOT
            AM "EXECUTE", "E1", "TMP1 <- " & d, "XFER", d, "REN1"
            If i.Mnem = "NOT" Then
                AM "EXECUTE", "E2", "ALU NOT: Op1 = TMP1 (sin flags)", "ALU", "NOT"
            Else
                ' el 1 llega por el selector del Operand 2: no hace falta cargarlo en TMP2
                AM "EXECUTE", "E2", "ALU " & i.Mnem & ": Op1 = TMP1, Op2 = 1 (CF intacto)", "ALU", i.Mnem
            End If
            AM "STORE", "S1", d & " <- ALU", "XFER", "ALU", d

        Case "SALTO"
            cond = IsaCondicion(op)
            If Len(cond) = 0 Then
                AM "EXECUTE", "E1", "PC <- IR.op (salto incondicional)", "XFER", "IRARG", "PC"
            Else
                AM "EXECUTE", "E1", "Sequencer consulta " & cond, "CHK", cond
                AM "EXECUTE", "E2", "Si se cumple: PC <- IR.op", "JMPIF"
            End If
            AM "STORE", "S1", "Sin escritura (el PC ya apunta a la siguiente)", "NOTA"

        ' E/S (T27): E1 pone el puerto (KBD = 00h, LCD = 01h) en el MAR, que
        ' saldra por el bus de direcciones con IO_R o IO_W
        Case "ES"
            If i.Mnem = "IN" Then
                AM "EXECUTE", "E1", "MAR <- puerto KBD (00h)", "XFER", "IRPORT", "MAR"
                AM "EXECUTE", "E2", "MDR <- KBD (IO_R, En_KBD)", "IOREAD"
                AM "STORE", "S1", d & " <- MDR", "XFER", "MDR", d
            Else
                AM "EXECUTE", "E1", "MAR <- puerto LCD (01h)", "XFER", "IRPORT", "MAR"
                AM "EXECUTE", "E2", "MDR <- " & i.Op2, "XFER", i.Op2, "MDR"
                AM "STORE", "S1", "LCD <- MDR (IO_W, Ld_LCD)", "IOWRITE"
            End If
    End Select
End Sub

' PC <- PC + 1 hecho por la ALU, como en el paso 5 de la busqueda de la
' lamina, en dos pulsos: el Sequencer pone Operand 1 = PC, Operand 2 = 1 y
' Operation = INC (la ALU no carga los flags), y luego el resultado vuelve
' al PC por el bus interno. Codigos n y n+1 con la letra de la fase.
Private Sub AgregarIncPC(ByVal fase As String, ByVal letra As String, ByVal n As Long)
    AM fase, letra & n, "ALU INC: Op1 = PC, Op2 = 1 (sin flags)", "ALU", "INCPC"
    AM fase, letra & (n + 1), "PC <- ALU", "XFER", "ALU", "PC"
End Sub

Private Function Nombre(ByVal reg As String) As String
    Select Case reg
        Case "IRARG": Nombre = "IR.op"
        Case "IRDIR": Nombre = "(A8, IR.op)"
        Case "IRPORT": Nombre = "puerto"
        Case "IROP": Nombre = "IR"
        Case "UNO": Nombre = "1"
        Case "REN1": Nombre = "TMP1"
        Case "REN2": Nombre = "TMP2"
        Case Else: Nombre = reg
    End Select
End Function

' Componente del bus/diagrama asociado a un registro (para elegir la ruta)
Private Function Comp(ByVal reg As String) As String
    Select Case reg
        Case "IROP", "IRARG", "IRDIR", "IRPORT": Comp = "IR"
        Case Else: Comp = reg
    End Select
End Function

' =====================================================================
'  EJECUCION DE UNA MICRO-OPERACION
' =====================================================================
Private Sub MicroEjecutar(ByVal k As Long)
    Dim ws As Worksheet, fase As String, codigo As String, texto As String
    Dim accion As String, a1 As String, a2 As String
    Dim v As Long, d As Long, r As Long, op As Long, b As Long, detalle As String, narr As String
    Dim pa As Long, txt As String
    Dim enCola As Long, enRam As Boolean

    Set ws = Hoja(HOJA_MICRO)
    fase = ws.Cells(k + 1, 1).Value
    codigo = ws.Cells(k + 1, 2).Value
    texto = ws.Cells(k + 1, 3).Value
    accion = ws.Cells(k + 1, 4).Value
    a1 = ws.Cells(k + 1, 5).Value
    a2 = ws.Cells(k + 1, 6).Value

    CpuSet R_FASE, fase
    FaseMostrar fase
    MicroListaResaltar k
    ApagarRutas
    EsReposo                           ' En_KBD y Ld_LCD a 0 (ModES)
    AluSenalesReposo
    MemVentanaResaltar ""
    mEnMicro = True
    mFalloLog = ""
    ' EF-24: un fallo que se ve antes de la micro-operacion la sustituye y
    ' no sale nada a los buses (el PC que paso de FFh y la guarda del marco 7)
    If FalloAntes(fase, texto, accion, a1, a2) Then accion = "FAULT"

    Select Case accion
        Case "FAULT"
            detalle = "FAULT " & FalloCausa() & " " & HexH(CpuNum(R_FALLODIR))

        Case "XFER"
            Select Case a1
                Case "ALU": v = CpuNum(R_ALU)
                Case "IRDIR": v = IsaDireccion(CpuNum(R_IROP), CpuNum(R_IRARG))
                Case "IRPORT": v = IsaPuerto(CpuNum(R_IROP))
                Case Else: v = RegLeer(a1)
            End Select
            Narrar fase & " | " & texto & ": " & ExplicarXfer(codigo, a1, a2, v)
            ' el MAR lleva direcciones virtuales de 9 bits: tres cifras
            If a2 = "MAR" Then txt = HexV(v) Else txt = HexH(v)
            ' EF-24: el PC de 8 bits pasa de FFh a 00h si F5 o D6 lo incrementan
            ' desde FFh; un salto que lo carga despues lo deja en su destino
            If a2 = "PC" Then CpuSet R_PCVUELTA, IIf(a1 = "ALU" And CpuNum(R_PC) = &HFF, 1, 0)
            Transferir Comp(a1) & ">" & Comp(a2), txt
            If a2 = "IROP" Then
                CpuSet R_IROP, v: RegPintar "IR"
            ElseIf a2 = "IRARG" Then
                CpuSet R_IRARG, v: RegPintar "IR"
            Else
                RegEscribir a2, v
            End If
            If a2 = "PC" Then MemMarcarPC v
            Destello ChipDe(a2)
            If a2 = "MAR" Then detalle = "MAR=" & Hex0xV(v) Else detalle = Nombre(a2) & "=" & Hex0x(v)

        ' d = direccion virtual (MAR, 9 bits); pa = la celda fisica que le
        ' da la MMU al traducir (tras un fallo de pagina, si lo hubo). Read y
        ' Write son las primitivas de la RAM, asi que llevan la direccion
        ' fisica. El ciclo del bus externo (ModBus): direccion y MEM_R o
        ' MEM_W, y luego el dato.
        ' T56: la narracion dice que nivel atendio el acceso (CacheNarracion) y
        ' la RAM solo se dibuja leyendo si ninguna cache tenia la linea; con
        ' "Animar datos", el panel de cache y su recorrido van despues de la
        ' direccion en el bus (CacheAnimarDespues / CacheMostrar)
        Case "MEMREAD"
            d = CpuNum(R_MAR)
            CacheAnimarDespues
            v = AccesoLeer(d, a1)
            pa = AccesoDireccionFisica(d)
            enRam = (CacheFuente() = "RAM" Or CacheFuente() = "E/S")
            PrimitivaMostrar "Read(" & HexH(pa) & T(") -> ") & HexH(v), "R"
            Narrar fase & " | " & texto & T(": direcci~on virtual ") & HexV(d) & T(" -> celda ") & HexH(pa) & _
                   ". Read(" & HexH(pa) & "): " & CacheNarracion() & T(" El byte (") & HexH(v) & T(") llega al MDR por el bus de datos.")
            BusCiclo "MEM_R", pa, d
            Transferir "MAR>SEL", HexH(pa)
            RegEscribir "SEL", pa
            If enRam Then Transferir "SEL>MEM", HexH(pa)
            CacheMostrar
            MemMarcarAcceso pa, "R"
            MemVentanaResaltar "R"
            BusDato v
            If enRam Then Transferir "MEM>MDR", HexH(v)
            RegEscribir "MDR", v
            Destello "VAL_MDR"
            detalle = "MAR=" & Hex0xV(d) & ", MDR=" & Hex0x(v) & "  Read(" & Hex0x(pa) & ")"
            ' EF-24: F2 trae un byte que el cargador marco como dato (DB)
            If codigo = "F2" And SwapTipo(d) = "D" Then
                Narrar fase & " | " & texto & T(": el byte de ") & HexH(d) & " (" & HexH(v) & T(") es un dato (DB), no una instrucci~on: ") & _
                       T("el PC entr~o en la zona de datos. FAULT: la CPU se detiene.")
                Estado T("FAULT en ") & HexH(d) & T(": el PC busca un dato (DB) como instrucci~on. ~?Falta un HLT o un salto antes de los datos?"), True
                FalloDisparar FALLO_DATO, d, pa, "Fetched data" & vbCr & "at " & HexH(d), _
                              T("El PC busca el dato (DB) de ") & HexH(d) & T(" como si fuera una instrucci~on")
            End If

        Case "MEMWRITE"
            d = CpuNum(R_MAR)
            v = CpuNum(R_MDR)
            ' primero el acceso (la MMU traduce y atiende un fallo de pagina):
            ' la celda que se muestra es la de despues de traducir (T20). La
            ' escritura siempre llega a la RAM (write-through); antes, las
            ' caches que tienen la linea (T56)
            CacheAnimarDespues
            AccesoEscribir d, v
            pa = AccesoDireccionFisica(d)
            Narrar fase & " | " & texto & T(": direcci~on virtual ") & HexV(d) & T(" -> celda ") & HexH(pa) & _
                   ". Write(" & HexH(pa) & ", " & HexH(v) & "): " & CacheNarracion()
            BusCiclo "MEM_W", pa, d
            Transferir "MAR>SEL", HexH(pa)
            RegEscribir "SEL", pa
            Transferir "SEL>MEM", HexH(pa)
            BusDato v
            CacheMostrar
            Transferir "MDR>MEM", HexH(v)
            PrimitivaMostrar "Write(" & HexH(pa) & ", " & HexH(v) & ")", "W"
            MemMarcarAcceso pa, "W"
            MemVentanaResaltar "W"
            detalle = "RAM[" & Hex0x(pa) & "] <- " & Hex0x(v) & "  (MAR=" & Hex0xV(d) & ")  Write(" & Hex0x(pa) & ", " & Hex0x(v) & ")"

        Case "DECODE"
            op = CpuNum(R_IROP)
            Transferir "IR>DEC", HexH(op)
            DecodMostrar op
            If Len(IsaReservado(op)) > 0 Then
                ' en la ISA, pero todavia sin microprograma: se detiene igual
                Narrar fase & " | Opcode " & HexH(op) & " = " & IsaReservado(op) & _
                       T(": est~a reservado en la ISA y a~un no se ejecuta. FAULT: la CPU se detiene.")
                Estado "Opcode " & HexH(op) & " (" & IsaReservado(op) & T(") reservado, a~un sin implementar, en ") & _
                       HexH(CpuNum(R_PCINSTR)) & ".", True
                detalle = "opcode reservado " & Hex0x(op)
                FalloDisparar FALLO_OPCODE, CpuNum(R_PCINSTR), AccesoDireccionFisica(CpuNum(R_PCINSTR)), _
                              "Reserved opcode " & HexH(op) & vbCr & "at " & HexH(CpuNum(R_PCINSTR)), _
                              "Opcode " & HexH(op) & " (" & IsaReservado(op) & T(") reservado en ") & HexH(CpuNum(R_PCINSTR))
            ElseIf Not IsaExiste(op) And (op And &HF8) = &HB8 Then
                ' EF-24: el nibble alto B es el grupo de E/S, pero solo B0h-B7h
                ' tienen puerto: IN con el KBD (00h) y OUT con el LCD (01h)
                Narrar fase & " | Opcode " & HexH(op) & T(": es del grupo de E/S (Bxh), pero solo B0h-B7h tienen puerto, ") & _
                       T("KBD = 00h para IN y LCD = 01h para OUT. Ning~un dispositivo responde: FAULT, la CPU se detiene.")
                Estado T("FAULT en ") & HexH(CpuNum(R_PCINSTR)) & ": opcode " & HexH(op) & T(" de E/S sin dispositivo (solo KBD y LCD tienen puerto)."), True
                detalle = "E/S sin puerto " & Hex0x(op)
                FalloDisparar FALLO_PUERTO, CpuNum(R_PCINSTR), AccesoDireccionFisica(CpuNum(R_PCINSTR)), _
                              "No I/O port: " & HexH(op) & vbCr & "at " & HexH(CpuNum(R_PCINSTR)), _
                              "Opcode " & HexH(op) & T(" de E/S sin dispositivo en ") & HexH(CpuNum(R_PCINSTR))
            ElseIf Not IsaExiste(op) Then
                Narrar fase & " | Opcode " & HexH(op) & T(" desconocido: FAULT, la CPU se detiene.")
                Estado T("Opcode inv~alido ") & HexH(op) & " en " & HexH(CpuNum(R_PCINSTR)) & T(". ~?Se est~a ejecutando un dato?"), True
                detalle = "opcode invalido " & Hex0x(op)
                FalloDisparar FALLO_OPCODE, CpuNum(R_PCINSTR), AccesoDireccionFisica(CpuNum(R_PCINSTR)), _
                              "Invalid opcode " & HexH(op) & vbCr & "at " & HexH(CpuNum(R_PCINSTR)), _
                              T("Opcode inv~alido ") & HexH(op) & " en " & HexH(CpuNum(R_PCINSTR))
            Else
                ' el Decodificador comunica al Secuenciador QUE operacion
                ' hay que secuenciar: el dato que viaja es la mnemonica
                Transferir "DEC>SEC", IsaInfo(op).Mnem
                CompletarMicroprograma op
                MicroListaMostrar
                MicroListaResaltar k
                MicroTitulo "Microprogram: " & IsaFormato(op)
                Narrar fase & " | " & T("El Decoder interpreta el opcode ") & HexH(op) & ": " & _
                       IsaFormato(op) & " (" & IsaInfo(op).Bytes & T(" byte(s), modo ") & IsaModo(op) & _
                       T(") y avisa al Sequencer, que prepara las control signals.")
                detalle = "IR=" & Hex0x(op) & " -> " & IsaFormato(op)
            End If

        Case "ALU"
            ' las tres senales del Sequencer a la ALU: Operand 1, Operand 2 y Operation
            If a1 = "INCPC" Then
                ' PC + 1: la ALU incrementa, pero el Sequencer no habilita la
                ' carga del registro de estado (los flags de la instruccion
                ' anterior tienen que llegar intactos a un salto condicional)
                v = CpuNum(R_PC): b = 1
                MuxElegir "A", "PC": EncenderRuta "PC>ALU"
                MuxElegir "B", "1": EncenderRuta "UNO>ALU"
                AluOperacion "INC": EncenderRuta "OP>ALU"
                Pausa 0.1
                r = AluOperar("INC", v, b, False)
                ChipAlu "+1"
                Narrar fase & " | " & texto & ": el Sequencer elige Operand 1 = PC (" & HexH(v) & _
                       "), Operand 2 = 1 y Operation = INC. La ALU da " & HexH(r) & _
                       " sin cargar el registro de estado: los flags no cambian."
                detalle = "Op1=PC=" & Hex0x(v) & " Op2=1 INC -> ALU=" & Hex0x(r) & " (flags sin cambios)"
            Else
                v = CpuNum(R_REN1)
                MuxElegir "A", "TMP1": EncenderRuta "REN1>ALU"
                If a1 = "INC" Or a1 = "DEC" Then
                    b = 1: MuxElegir "B", "1": EncenderRuta "UNO>ALU"
                ElseIf a1 <> "NOT" Then                        ' NOT es unaria: solo Operand 1
                    b = CpuNum(R_REN2): MuxElegir "B", "TMP2": EncenderRuta "REN2>ALU"
                End If
                AluOperacion IIf(a1 = "CMP", "SUB", a1): EncenderRuta "OP>ALU"
                Pausa 0.1
                r = AluOperar(a1, v, b)
                ChipAlu IsaSimbolo(CpuNum(R_IROP))
                Transferir "ALU>FLG", TextoFlagsCorto()
                Narrar fase & " | " & texto & ": " & ExplicarAlu(a1, v, b, r)
                detalle = "ALU=" & Hex0x(r) & "  " & TextoFlags()
            End If

        Case "CHK"
            CpuSet R_SALTO, IIf(CondicionCumple(a1), 1, 0)
            Transferir "FLG>SEC", a1
            Narrar fase & " | " & T("El Sequencer consulta el flag ") & Left$(a1, 2) & "=" & _
                   IIf(FlagLeer(Left$(a1, 2)), 1, 0) & T(": la condici~on ") & a1 & _
                   IIf(CpuNum(R_SALTO) = 1, T(" SE CUMPLE, se tomar~a el salto."), T(" NO se cumple, no se salta."))
            detalle = a1 & " -> " & IIf(CpuNum(R_SALTO) = 1, "salta", "no salta")

        Case "JMPIF"
            If CpuNum(R_SALTO) = 1 Then
                v = CpuNum(R_IRARG)
                Narrar fase & " | " & T("Salto tomado: PC <- IR.op = ") & HexH(v) & "."
                Transferir "IR>PC", HexH(v)
                CpuSet R_PCVUELTA, 0           ' el salto deja el PC en su destino (EF-24)
                RegEscribir "PC", v
                MemMarcarPC v
                Destello "VAL_PC"
                detalle = "PC=" & Hex0x(v) & " (salto)"
            Else
                Narrar fase & " | " & T("No se salta: el PC sigue en ") & HexH(CpuNum(R_PC)) & "."
                detalle = "sin salto"
            End If

        Case "HALT"
            CpuSet R_HALT, 1
            Narrar fase & " | " & T("HLT: el reloj se detiene. Fin del programa.")
            Estado T("Programa terminado (HLT) tras ") & (CpuNum(R_INSTR) + 1) & T(" instrucciones y ") & _
                   (CpuNum(R_CICLOS) + 1) & " ciclos."
            detalle = "reloj detenido"

        Case "NOTA"
            Narrar fase & " | " & texto & "."
            detalle = "-"

        ' E/S (T27): ciclos del bus con IO_R / IO_W y el puerto del MAR. Los
        ' flags no cambian y la interfaz de memoria no interviene
        Case "IOREAD"
            d = CpuNum(R_MAR)
            enCola = TecladoCuenta()
            TecladoEnKbd True
            v = TecladoDesencolar()                      ' 00h con la cola vacia
            Narrar fase & " | " & texto & T(": IO_R con el puerto ") & HexH(d) & T(" (KBD). El buffer tri-estado del teclado ") & _
                   T("(En_KBD = 1) pone en el bus de datos ") & IIf(enCola > 0, T("la cabeza de la cola, ") & HexH(v) & ".", _
                   T("00h: la cola est~a vac~ia."))
            BusCiclo "IO_R", d
            BusDato v
            RegEscribir "MDR", v
            Destello "VAL_MDR"
            detalle = "IO_R port=" & Hex0x(d) & " En_KBD=1 -> MDR=" & Hex0x(v) & IIf(enCola = 0, T(" (cola vac~ia)"), "")

        Case "IOWRITE"
            d = CpuNum(R_MAR)
            v = CpuNum(R_MDR)
            LcdLd True
            BusCiclo "IO_W", d
            BusDato v
            LcdEscribir v
            Narrar fase & " | " & texto & T(": IO_W con el puerto ") & HexH(d) & T(" (LCD). El MDR pone ") & HexH(v) & _
                   T(" en el bus de datos y el latch del LCD (Ld_LCD = 1) lo guarda en la posici~on del cursor.")
            detalle = "IO_W port=" & Hex0x(d) & " Ld_LCD=1 <- MDR=" & Hex0x(v)
    End Select

    RecorridoPaso accion, a1, a2, v, d     ' por donde va la tecla que leyo IN (T55, ModRecorrido)
    ControlEmitir accion, a1, a2           ' micro-palabra de este pulso (ModControl)
    LogAgregar fase, codigo, texto, detalle
    mEnMicro = False
    FalloLogPendiente                      ' la fila FAULT, detras de la de su micro-operacion (EF-24)
End Sub

Private Function TextoFlagsCorto() As String
    TextoFlagsCorto = CpuNum(R_ZF) & CpuNum(R_CF) & CpuNum(R_SF) & CpuNum(R_OF)
End Function

Private Function ExplicarXfer(ByVal cod As String, ByVal src As String, ByVal dst As String, ByVal v As Long) As String
    Select Case True
        Case cod = "F1"
            ExplicarXfer = T("la direcci~on de la siguiente instrucci~on (") & HexH(v) & T(") sale por el address bus.")
        Case cod = "F3"
            ExplicarXfer = T("el opcode (") & HexH(v) & T(") pasa del MDR al IR (Instruction Register).")
        Case cod = "D2"
            ExplicarXfer = T("la instrucci~on ocupa 2 bytes, as~i que se busca tambi~en su operando en ") & HexH(v) & "."
        Case cod = "D4"
            ExplicarXfer = T("el operando (") & HexH(v) & T(") se guarda en la segunda mitad del IR.")
        Case src = "ALU" And dst = "PC"
            ExplicarXfer = T("el resultado de la ALU (") & HexH(v) & T(") vuelve al PC, que ya apunta a la siguiente direcci~on.")
        Case src = "IRPORT"
            ExplicarXfer = T("el n~umero de puerto del IR (") & HexH(v) & IIf(v = PUERTO_LCD, " = LCD", " = KBD") & _
                           T(") pasa al MAR: saldr~a por el bus de direcciones con IO_R o IO_W.")
        Case src = "IRDIR"
            ExplicarXfer = T("el bit A8 del opcode (") & (v \ 256) & T(") y el operando (") & HexH(v And &HFF) & _
                           T(") forman la direcci~on virtual de 9 bits ") & HexV(v) & T(", que pasa al MAR.")
        Case src = "BX" And dst = "MAR"
            ExplicarXfer = T("direccionamiento indirecto: BX (") & HexH(v) & T(") es la direcci~on del dato; pasa al MAR por el camino de direcciones (En_BX, Ld_MAR), con A8 = 0: ") & HexV(v) & "."
        Case dst = "MAR"
            ExplicarXfer = T("la direcci~on del operando (") & HexV(v) & T(") pasa al MAR.")
        Case src = "IRARG" And EsRegGeneral(dst)
            ExplicarXfer = T("el dato inmediato ") & HexH(v) & " (" & v & T(") del IR se copia en ") & dst & _
                           T(" por el internal data bus, sin pasar por la ALU.")
        Case EsRegGeneral(src) And EsRegGeneral(dst)
            ExplicarXfer = T("el contenido de ") & src & " (" & HexH(v) & T(") se copia en ") & dst & "."
        Case dst = "REN1" Or dst = "REN2"
            ExplicarXfer = T("el valor ") & HexH(v) & " (" & v & T(") entra en ") & Nombre(dst) & T(" de la ALU.")
        Case src = "ALU"
            ExplicarXfer = T("write-back: el resultado ") & HexH(v) & " (" & v & T(") se guarda en ") & dst & "."
        Case src = "MDR"
            ExplicarXfer = T("write-back: el dato le~ido (") & HexH(v) & T(") se guarda en ") & dst & "."
        Case dst = "MDR"
            ExplicarXfer = T("el dato de ") & src & " (" & HexH(v) & T(") pasa al MDR para escribirse en memoria.")
        Case dst = "PC"
            ExplicarXfer = T("salto incondicional: el PC pasa a ") & HexH(v) & "."
        Case Else
            ExplicarXfer = T("el valor ") & HexH(v) & T(" pasa de ") & Nombre(src) & " a " & dst & "."
    End Select
End Function

Private Function ExplicarAlu(ByVal mn As String, ByVal a As Long, ByVal b As Long, ByVal r As Long) As String
    Dim s As String
    Select Case mn
        Case "NOT": s = "NOT " & HexH(a) & " = " & HexH(r)
        Case "INC": s = HexH(a) & " + 1 = " & HexH(r)
        Case "DEC": s = HexH(a) & " - 1 = " & HexH(r)
        Case "ADD": s = HexH(a) & " + " & HexH(b) & " = " & HexH(r) & " (" & a & " + " & b & " = " & r & IIf(a + b > 255, T(", con acarreo"), "") & ")"
        Case "SUB", "CMP": s = HexH(a) & " - " & HexH(b) & " = " & HexH(r) & " (" & a & " - " & b & T(" = ") & ConSigno(r) & ")"
        Case Else: s = HexH(a) & " " & mn & " " & HexH(b) & " = " & HexH(r)
    End Select
    ExplicarAlu = s & ". Flags: " & TextoFlags() & "."
End Function

' =====================================================================
'  LOG DE MICRO-OPERACIONES (hoja Log)
'  A # | B instr | C fase | D micro | E operacion | F detalle |
'  G..N PC IR MAR MDR AX BX CX DX | O..R ZF CF SF OF | S linea formateada |
'  T..V micro-palabra: horizontal en hex y en binario, y vertical (T14)
' =====================================================================
Public Sub LogAgregar(ByVal fase As String, ByVal codigo As String, ByVal texto As String, ByVal detalle As String)
    Dim ws As Worksheet, n As Long, f As Long, linea As String, fila(1 To 22) As Variant, cw As String
    Set ws = Hoja(HOJA_LOG)
    n = CpuNum(R_LOGN) + 1
    CpuSet R_LOGN, n
    f = n + 1
    linea = "[" & Format$(n, "0000") & "] " & fase & " " & codigo & "  " & texto & "   " & detalle
    fila(1) = n: fila(2) = CpuNum(R_INSTR) + 1: fila(3) = fase: fila(4) = codigo
    fila(5) = texto: fila(6) = detalle
    ' con el prefijo 0x (el formato del enunciado) Excel ya no lo toma por
    ' un numero guardado como texto
    fila(7) = Hex0x(CpuNum(R_PC)): fila(8) = "'" & TextoIR()
    fila(9) = Hex0xV(CpuNum(R_MAR)): fila(10) = Hex0x(CpuNum(R_MDR))
    fila(11) = Hex0x(CpuNum(R_AX)): fila(12) = Hex0x(CpuNum(R_BX))
    fila(13) = Hex0x(CpuNum(R_CX)): fila(14) = Hex0x(CpuNum(R_DX))
    fila(15) = CpuNum(R_ZF): fila(16) = CpuNum(R_CF): fila(17) = CpuNum(R_SF): fila(18) = CpuNum(R_OF)
    fila(19) = linea
    cw = ControlPalabra()
    fila(20) = ControlHex(cw): fila(21) = ControlBin(cw): fila(22) = ControlHex(ControlCodificar(cw))
    ws.Range(ws.Cells(f, 1), ws.Cells(f, 22)).Value = fila
    ' el IR ("10 00") si parece un numero en configuraciones regionales que
    ' separan los miles con espacio: se marca el aviso como ignorado
    On Error Resume Next
    ws.Cells(f, 8).Errors.Item(xlNumberAsText).Ignore = True
    On Error GoTo 0
End Sub

Public Sub LogLimpiar()
    With Hoja(HOJA_LOG)
        .Range("A2:V" & .Rows.Count).ClearContents
    End With
    CpuSet R_LOGN, 0
End Sub

' =====================================================================
'  FAULT (EF-24)
' =====================================================================
' Antes de la micro-operacion: el PC que paso de FFh (F1 o D2 irian a
' buscar codigo en 00h) y la guarda del marco 7 (E2 de LOAD, S1 de STORE).
' True si hay fallo: la micro-operacion no se hace
Private Function FalloAntes(ByVal fase As String, ByVal texto As String, ByVal accion As String, _
                            ByVal a1 As String, ByVal a2 As String) As Boolean
    Dim d As Long, pa As Long, zona As String
    If accion = "XFER" And a1 = "PC" And a2 = "MAR" Then
        If CpuNum(R_PCVUELTA) <> 1 Then Exit Function
        Narrar fase & " | " & texto & T(": el PC de 8 bits pas~o de FFh a 00h y ninguna instrucci~on salt~o. ") & _
               T("El c~odigo termina en 0FFh, as~i que la b~usqueda no sale al bus. FAULT: la CPU se detiene.")
        Estado T("FAULT: el PC pas~o de FFh a 00h sin un salto. ~?Falta un HLT al final del c~odigo?"), True
        FalloDisparar FALLO_PC, &HFF, AccesoDireccionFisica(&HFF), "PC ran past FFh" & vbCr & "FFh " & ChrW(8594) & " 00h", _
                      T("El PC pas~o de FFh a 00h sin un salto")
        FalloAntes = True
    ElseIf accion = "MEMREAD" Or accion = "MEMWRITE" Then
        d = CpuNum(R_MAR)
        pa = AccesoDireccionFisica(d)
        If pa < KBD_BASE Then Exit Function          ' -1 (la pagina no esta en la RAM) o los marcos 0-6
        If pa >= &HF0 Then zona = T("la zona reservada F0h-FFh") Else zona = T("la cola o el b~ufer del LCD, que solo se usan con IN y OUT")
        Narrar fase & " | " & texto & T(": la direcci~on virtual ") & HexV(d) & T(" cae en el marco 7 (PA ") & HexH(pa) & _
               T("), el de E/S, que la MMU no pagina: es ") & zona & T(". El acceso no sale al bus. FAULT: la CPU se detiene.")
        Estado T("FAULT: acceso de memoria a ") & HexH(pa) & T(" (VA ") & HexV(d) & T("), en el marco 7 de E/S."), True
        FalloDisparar FALLO_RESERVADA, pa, pa, IIf(pa >= &HF0, "Reserved area ", "I/O buffer ") & HexH(pa) & vbCr & "VA " & HexV(d), _
                      T("Acceso de memoria al marco 7 de E/S: PA ") & HexH(pa) & ", VA " & HexV(d)
        FalloAntes = True
    End If
End Function

' Detiene la CPU por un fallo: la causa y su direccion, la lampara en rojo
' ("FAULT" y debajo lampara, dos lineas), el recuadro de la celda pa de la
' matriz (-1: ninguna, su pagina no esta en la RAM) y la fila FAULT del Log
' con el texto (dentro de una micro-operacion, detras de la suya)
Public Sub FalloDisparar(ByVal causa As String, ByVal direccion As Long, ByVal pa As Long, _
                         ByVal lampara As String, ByVal texto As String)
    CpuSet R_HALT, 1
    CpuSet R_FALLO, causa
    CpuSet R_FALLODIR, direccion
    FalloPintar "FAULT" & vbCr & lampara
    MemSenalarFallo pa
    mFalloLog = texto
    If Not mEnMicro Then FalloLogPendiente
End Sub

' La fila FAULT del Log, si hay una pendiente
Public Sub FalloLogPendiente()
    If Len(mFalloLog) = 0 Then Exit Sub
    LogAgregar "FAULT", FalloCausa(), mFalloLog, "FAULT " & FalloCausa() & " @ " & HexH(CpuNum(R_FALLODIR))
    mFalloLog = ""
End Sub

' RESET, LOAD y Power (CpuReset): la lampara apagada y sin recuadro. Solo
' repinta si estaba encendida: CpuReset se llama cientos de veces en la
' seccion 6 de las pruebas
Public Sub FalloApagar()
    Dim sh As Shape
    mFalloLog = ""
    Set sh = Forma("FAULT_LAMP")
    If Not sh Is Nothing Then
        If sh.Fill.ForeColor.RGB <> C_FALLO_OFF Then FalloPintar ""
    End If
    MemSenalarFallo -1
End Sub

' La lampara: con texto, en rojo; sin el, gris y "FAULT / none". Las lineas
' van separadas por vbCr (parrafos de la forma). Conserva los tamanos que le
' dio el generador: el del titulo (los 5 caracteres de "FAULT") y el del resto
Private Sub FalloPintar(ByVal texto As String)
    Dim sh As Shape, encendida As Boolean, tamTitulo As Single, tamTexto As Single
    Set sh = Forma("FAULT_LAMP")
    If sh Is Nothing Then Exit Sub
    encendida = (Len(texto) > 0)
    If Not encendida Then texto = "FAULT" & vbCr & "none"
    sh.Fill.ForeColor.RGB = IIf(encendida, C_FALLO_ON, C_FALLO_OFF)
    sh.Line.ForeColor.RGB = IIf(encendida, C_FALLO_ON_LINEA, C_FALLO_OFF_LINEA)
    With sh.TextFrame2.TextRange
        tamTitulo = .Characters(1, 1).Font.Size
        tamTexto = .Characters(.Length, 1).Font.Size
        .Text = texto
        .Font.Size = tamTexto
        .Font.Bold = msoFalse
        .Font.Fill.ForeColor.RGB = IIf(encendida, RGB(255, 255, 255), C_FALLO_OFF_TEXTO)
        .Characters(1, 5).Font.Size = tamTitulo
        .Characters(1, 5).Font.Bold = msoTrue
    End With
End Sub

' Causa del fallo que detuvo la CPU ("" ninguno)
Public Function FalloCausa() As String
    FalloCausa = CStr(CpuGet(R_FALLO))
End Function

' La causa para la barra de estado
Public Function FalloNombre(ByVal causa As String) As String
    Select Case causa
        Case FALLO_OPCODE: FalloNombre = T("opcode inv~alido")
        Case FALLO_PUERTO: FalloNombre = T("E/S sin dispositivo")
        Case FALLO_PC: FalloNombre = T("el PC pas~o de FFh")
        Case FALLO_DATO: FalloNombre = T("un dato ejecutado")
        Case FALLO_RESERVADA: FalloNombre = T("acceso al marco 7 de E/S")
        Case FALLO_BUS: FalloNombre = T("colisi~on de buses")
        Case Else: FalloNombre = causa
    End Select
End Function

' Pruebas (seccion 54): "causa | direccion | lampara (color) | celda
' rodeada | ultima fila del Log", con "-" donde no hay nada. La lampara en
' una linea: "FAULT / Invalid opcode 02h / at 00h (red)"
Public Function Test_Fallo() As String
    Dim sh As Shape, lampara As String, ultima As String, n As Long
    On Error GoTo fallo
    Set sh = Forma("FAULT_LAMP")
    If sh Is Nothing Then
        lampara = "sin lampara"
    Else
        lampara = Replace(Replace(Replace(sh.TextFrame2.TextRange.Text, vbCrLf, " / "), vbCr, " / "), vbLf, " / ") & _
                  IIf(sh.Fill.ForeColor.RGB = C_FALLO_ON, " (red)", IIf(sh.Fill.ForeColor.RGB = C_FALLO_OFF, " (grey)", " (?)"))
    End If
    n = CpuNum(R_LOGN)
    If n > 0 Then
        With Hoja(HOJA_LOG)
            ultima = CStr(.Cells(n + 1, 3).Value) & " " & CStr(.Cells(n + 1, 4).Value) & " " & CStr(.Cells(n + 1, 5).Value)
        End With
    Else
        ultima = "-"
    End If
    Test_Fallo = IIf(Len(FalloCausa()) > 0, FalloCausa(), "-") & " | " & _
                 IIf(CpuNum(R_FALLODIR) >= 0, HexH(CpuNum(R_FALLODIR)), "-") & " | " & lampara & " | " & _
                 MemFalloCelda() & " | " & ultima
    Exit Function
fallo:
    Test_Fallo = "ERR " & Err.Description
End Function
