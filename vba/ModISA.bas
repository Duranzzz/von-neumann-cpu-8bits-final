Attribute VB_Name = "ModISA"
Option Explicit

' =====================================================================
'  ModISA - Conjunto de instrucciones (ISA) de la CPU de 8 bits.
'
'  Es la "ROM de decodificacion": para cada opcode dice que instruccion
'  es, cuantos bytes ocupa, sus operandos y que flags altera. La usan el
'  Decodificador (fase DECODE), el ensamblador y el desensamblador.
'
'  Codificacion del Segundo Parcial (diseno de #4), cuatro registros:
'     nibble alto = operacion, nibble bajo = modo / registros
'       0  HLT (00h), NOP (01h)
'       1 MOV  3 ADD  4 SUB  5 CMP  7 AND  8 OR  9 XOR
'            x0-x3  reg, imm   (AX, BX, CX, DX; 2 bytes)
'            x4-xF  reg, reg   (los 12 pares de registros distintos; 1 byte)
'       2  LOAD / STORE  bit 3: 0 LOAD, 1 STORE | bit 2: A8 | bits 1-0: reg
'       6  INC (60-63), DEC (64-67), NOT (68-6B)
'       A  saltos: JMP JZ JNZ JC JNC JS JNS (A0-A6)
'       B  E/S: IN reg, [KBD] (B0-B3) y OUT [LCD], reg (B4-B7), de 1 byte;
'          el puerto va implicito en el opcode: KBD = 00h, LCD = 01h
'       C  indirecto por BX (EF-22): LOAD reg, [BX] (C0-C3) y
'          STORE [BX], reg (C8-CB), de 1 byte; mismos bits que el grupo 2
'  Codigos de registro: AX = 0, BX = 1, CX = 2, DX = 3.
'  Pares reg, reg: k = nibble - 4; destino = k \ 3; fuente = k Mod 3,
'  mas 1 si es >= destino.
'  HLT vale 00h a proposito: una zona de memoria vacia detiene la CPU.
'
'  LOAD y STORE forman una direccion virtual de 9 bits: A8 (bit 2 del
'  opcode) y los 8 bits bajos en el byte de operando. A8 = 0: 000h-0FFh
'  (20h-23h, 28h-2Bh); A8 = 1: 100h-1FFh (24h-27h, 2Ch-2Fh).
'
'  Direccionamiento indirecto por registro (EF-22): en LOAD reg, [BX] y
'  STORE [BX], reg la direccion efectiva es el valor de BX (8 bits). El
'  opcode sigue la disposicion del grupo 2 (bit 3: 0 LOAD, 1 STORE; bit 2:
'  A8; bits 1-0: registro) con el nibble alto C, y A8 vale 0: [BX] llega a
'  000h-0FFh, las paginas 0-7, donde estan el codigo y los datos de los
'  programas. C4-C7 y CC-CF (los de A8 = 1) quedan libres; para 100h-1FFh
'  siguen LOAD y STORE directos. Solo BX sirve de base: [AX], [CX] y [DX]
'  son un error del ensamblador.
'
'  Ya no quedan opcodes reservados: IN y OUT (T27) completaron los 157 del
'  diseno y [BX] (EF-22) suma 8: 165. Ninguno de ellos toca los flags.
'
'  Tipos de operando:  AX | BX | CX | DX | IMM (inmediato) | MEM ([dir]) | DIR (destino de salto)
'                      KBD ([KBD], puerto del teclado) | LCD ([LCD], puerto del LCD)
'                      BXI ([BX], indirecto por BX)
' =====================================================================

Public Type TInstr
    Opcode As Long
    Mnem As String
    Op1 As String
    Op2 As String
    Bytes As Long
    Flags As String      ' letras de los flags que altera: Z C S O
    Grupo As String      ' CTRL | TRANS | MEMR | MEMW | ALU | CMP | UNARIA | SALTO | ES
    Desc As String       ' semantica en notacion RTL (con marcadores de T())
    DescEn As String     ' la misma en ingles, solo ASCII (EF-14): README_EN.md
End Type

Public Const PUERTO_KBD As Long = &H0      ' puerto del teclado (IN)
Public Const PUERTO_LCD As Long = &H1      ' puerto del LCD (OUT)

Private mTabla(0 To 255) As TInstr
Private mDefinido(0 To 255) As Boolean
Private mListo As Boolean

' =====================================================================
'  DEFINICION DE LA TABLA
' =====================================================================
' dsEn: la semantica en ingles; sin ella, la misma ds (la notacion RTL no
' depende del idioma: "AX <- AX + BX")
Private Sub Def(ByVal op As Long, ByVal mn As String, ByVal o1 As String, ByVal o2 As String, _
                ByVal nb As Long, ByVal fl As String, ByVal gr As String, ByVal ds As String, _
                Optional ByVal dsEn As String = "")
    With mTabla(op)
        .Opcode = op: .Mnem = mn: .Op1 = o1: .Op2 = o2
        .Bytes = nb: .Flags = fl: .Grupo = gr: .Desc = ds
        .DescEn = IIf(Len(dsEn) > 0, dsEn, ds)
    End With
    mDefinido(op) = True
End Sub

' Nombre del registro con codigo r (0..3)
Public Function IsaRegistro(ByVal r As Long) As String
    IsaRegistro = Choose((r And 3) + 1, "AX", "BX", "CX", "DX")
End Function

' Las 16 variantes de una operacion de dos operandos: x0-x3 reg, imm y
' x4-xF los 12 pares (destino, fuente) de registros distintos.
' rtl = semantica con {d} = destino y {s} = fuente: "{d} <- {d} + {s}" para
' ADD, "{d} <- {s}" para MOV, "flags <- {d} - {s}" para CMP
Private Sub Def16(ByVal base As Long, ByVal mn As String, ByVal fl As String, _
                  ByVal gr As String, ByVal rtl As String)
    Dim r As Long, k As Long, d As Long, s As Long
    For r = 0 To 3
        Def base + r, mn, IsaRegistro(r), "IMM", 2, fl, gr, Replace(Replace(rtl, "{d}", IsaRegistro(r)), "{s}", "imm")
    Next r
    For k = 0 To 11
        d = k \ 3
        s = k Mod 3
        If s >= d Then s = s + 1
        Def base + 4 + k, mn, IsaRegistro(d), IsaRegistro(s), 1, fl, gr, _
            Replace(Replace(rtl, "{d}", IsaRegistro(d)), "{s}", IsaRegistro(s))
    Next k
End Sub

Public Sub IsaInit()
    Dim r As Long
    If mListo Then Exit Sub

    Def &H0, "HLT", "", "", 1, "", "CTRL", "Detiene el reloj (fin del programa)", "Stops the clock (end of program)"
    Def &H1, "NOP", "", "", 1, "", "CTRL", "No opera", "No operation"

    Def16 &H10, "MOV", "", "TRANS", "{d} <- {s}"

    ' LOAD/STORE: A8 = 0 para 000h-0FFh y A8 = 1 para 100h-1FFh (dir = byte
    ' de operando). IsaBuscar devuelve el de A8 = 0; el ensamblador pone A8
    For r = 0 To 3
        Def &H20 + r, "LOAD", IsaRegistro(r), "MEM", 2, "", "MEMR", IsaRegistro(r) & " <- M[dir]"
        Def &H24 + r, "LOAD", IsaRegistro(r), "MEM", 2, "", "MEMR", IsaRegistro(r) & " <- M[100h + dir]"
        Def &H28 + r, "STORE", "MEM", IsaRegistro(r), 2, "", "MEMW", "M[dir] <- " & IsaRegistro(r)
        Def &H2C + r, "STORE", "MEM", IsaRegistro(r), 2, "", "MEMW", "M[100h + dir] <- " & IsaRegistro(r)
    Next r

    Def16 &H30, "ADD", "ZCSO", "ALU", "{d} <- {d} + {s}"
    Def16 &H40, "SUB", "ZCSO", "ALU", "{d} <- {d} - {s}"
    Def16 &H50, "CMP", "ZCSO", "CMP", "flags <- {d} - {s}"      ' CMP no guarda el resultado

    For r = 0 To 3
        Def &H60 + r, "INC", IsaRegistro(r), "", 1, "ZSO", "UNARIA", IsaRegistro(r) & " <- " & IsaRegistro(r) & " + 1"
        Def &H64 + r, "DEC", IsaRegistro(r), "", 1, "ZSO", "UNARIA", IsaRegistro(r) & " <- " & IsaRegistro(r) & " - 1"
        Def &H68 + r, "NOT", IsaRegistro(r), "", 1, "", "UNARIA", IsaRegistro(r) & " <- NOT " & IsaRegistro(r)
    Next r

    Def16 &H70, "AND", "ZCSO", "ALU", "{d} <- {d} AND {s}"
    Def16 &H80, "OR", "ZCSO", "ALU", "{d} <- {d} OR {s}"
    Def16 &H90, "XOR", "ZCSO", "ALU", "{d} <- {d} XOR {s}"

    Def &HA0, "JMP", "DIR", "", 2, "", "SALTO", "PC <- dir"
    Def &HA1, "JZ", "DIR", "", 2, "", "SALTO", "si ZF=1: PC <- dir", "if ZF=1: PC <- dir"
    Def &HA2, "JNZ", "DIR", "", 2, "", "SALTO", "si ZF=0: PC <- dir", "if ZF=0: PC <- dir"
    Def &HA3, "JC", "DIR", "", 2, "", "SALTO", "si CF=1: PC <- dir", "if CF=1: PC <- dir"
    Def &HA4, "JNC", "DIR", "", 2, "", "SALTO", "si CF=0: PC <- dir", "if CF=0: PC <- dir"
    Def &HA5, "JS", "DIR", "", 2, "", "SALTO", "si SF=1: PC <- dir", "if SF=1: PC <- dir"
    Def &HA6, "JNS", "DIR", "", 2, "", "SALTO", "si SF=0: PC <- dir", "if SF=0: PC <- dir"

    ' E/S (T27): IN lee la cabeza de la cola del teclado y OUT escribe en el
    ' LCD, por IO_R / IO_W. 1 byte; no tocan los flags
    For r = 0 To 3
        Def &HB0 + r, "IN", IsaRegistro(r), "KBD", 1, "", "ES", IsaRegistro(r) & " <- cola de teclado", IsaRegistro(r) & " <- keyboard queue"
        Def &HB4 + r, "OUT", "LCD", IsaRegistro(r), 1, "", "ES", "LCD <- " & IsaRegistro(r)
    Next r

    ' indirecto por BX (EF-22): la direccion es BX, con A8 = 0 (000h-0FFh);
    ' 1 byte y sin flags, como LOAD y STORE
    For r = 0 To 3
        Def &HC0 + r, "LOAD", IsaRegistro(r), "BXI", 1, "", "MEMR", IsaRegistro(r) & " <- M[BX]"
        Def &HC8 + r, "STORE", "BXI", IsaRegistro(r), 1, "", "MEMW", "M[BX] <- " & IsaRegistro(r)
    Next r

    mListo = True
End Sub

' =====================================================================
'  CONSULTAS
' =====================================================================
Public Function IsaExiste(ByVal op As Long) As Boolean
    IsaInit
    If op < 0 Or op > 255 Then IsaExiste = False Else IsaExiste = mDefinido(op)
End Function

' Opcode reservado: la ISA lo define pero aun no se ejecuta. Devuelve la
' instruccion que sera, o "". Desde T27 no queda ninguno (B0h-B7h son IN y
' OUT); el Decoder y el Sequencer conservan el aviso por si el diseno
' reserva otros
Public Function IsaReservado(ByVal op As Long) As String
    IsaReservado = ""
End Function

' Puerto de una instruccion de E/S: KBD (00h) para IN, LCD (01h) para OUT
Public Function IsaPuerto(ByVal op As Long) As Long
    If (op And &HFC) = &HB4 Then IsaPuerto = PUERTO_LCD Else IsaPuerto = PUERTO_KBD
End Function

Public Function IsaInfo(ByVal op As Long) As TInstr
    IsaInit
    IsaInfo = mTabla(op And &HFF)
End Function

' Opcode para una mnemonica y tipos de operando; -1 si no existe
Public Function IsaBuscar(ByVal mn As String, ByVal t1 As String, ByVal t2 As String) As Long
    Dim op As Long
    IsaInit
    For op = 0 To 255
        If mDefinido(op) Then
            With mTabla(op)
                If .Mnem = mn And .Op1 = t1 And .Op2 = t2 Then IsaBuscar = op: Exit Function
            End With
        End If
    Next op
    IsaBuscar = -1
End Function

' Grupo al que pertenece una mnemonica (lo usa el coloreado del editor)
Public Function IsaGrupoDeMnemonica(ByVal mn As String) As String
    Dim op As Long
    IsaInit
    For op = 0 To 255
        If mDefinido(op) Then
            If mTabla(op).Mnem = mn Then IsaGrupoDeMnemonica = mTabla(op).Grupo: Exit Function
        End If
    Next op
    IsaGrupoDeMnemonica = ""
End Function

Public Function IsaEsMnemonica(ByVal mn As String) As Boolean
    Dim op As Long
    IsaInit
    For op = 0 To 255
        If mDefinido(op) Then
            If mTabla(op).Mnem = mn Then IsaEsMnemonica = True: Exit Function
        End If
    Next op
    IsaEsMnemonica = False
End Function

' Direccion virtual de 9 bits de un LOAD/STORE directo: A8 (bit 2 del
' opcode) y los 8 bits bajos del byte de operando
Public Function IsaDireccion(ByVal op As Long, ByVal arg As Long) As Long
    IsaDireccion = (op And 4) * 64 + (arg And &HFF)
End Function

' True si el opcode accede a memoria por [BX] (EF-22)
Public Function IsaIndirecto(ByVal op As Long) As Boolean
    IsaInit
    If op < 0 Or op > 255 Then Exit Function
    IsaIndirecto = mDefinido(op) And (mTabla(op).Op1 = "BXI" Or mTabla(op).Op2 = "BXI")
End Function

' Direccion virtual de un acceso indirecto: BX con A8 = 0 (000h-0FFh)
Public Function IsaDireccionIndirecta(ByVal valorBase As Long) As Long
    IsaDireccionIndirecta = valorBase And &HFF
End Function

' Texto de un operando para el desensamblado
Private Function TextoOperando(ByVal tipo As String, ByVal op As Long, ByVal arg As Long) As String
    Select Case tipo
        Case "AX", "BX", "CX", "DX": TextoOperando = tipo
        Case "IMM": TextoOperando = HexH(arg)
        Case "MEM": TextoOperando = "[" & HexV(IsaDireccion(op, arg)) & "]"
        Case "DIR": TextoOperando = HexH(arg)
        Case "KBD", "LCD": TextoOperando = "[" & tipo & "]"
        Case "BXI": TextoOperando = "[BX]"
        Case Else: TextoOperando = ""
    End Select
End Function

' Desensamblado: "ADD AX, 05h"  "LOAD BX, [080h]"  "STORE [1A0h], CX"  "JZ 0Ah"
' "LOAD DX, [BX]"
Public Function IsaTexto(ByVal op As Long, ByVal arg As Long) As String
    Dim s As String
    If Not IsaExiste(op) Then IsaTexto = "DB " & HexH(op): Exit Function
    With mTabla(op)
        s = .Mnem
        If Len(.Op1) > 0 Then s = s & " " & TextoOperando(.Op1, op, arg)
        If Len(.Op2) > 0 Then s = s & ", " & TextoOperando(.Op2, op, arg)
    End With
    IsaTexto = s
End Function

' Formato generico: "ADD AX, imm8"  "LOAD AX, [1xxh]"
Public Function IsaFormato(ByVal op As Long) As String
    Dim s As String
    If Not IsaExiste(op) Then IsaFormato = "?": Exit Function
    With mTabla(op)
        s = .Mnem
        If Len(.Op1) > 0 Then s = s & " " & NombreTipo(.Op1, op)
        If Len(.Op2) > 0 Then s = s & ", " & NombreTipo(.Op2, op)
    End With
    IsaFormato = s
End Function

Private Function NombreTipo(ByVal tipo As String, ByVal op As Long) As String
    Select Case tipo
        Case "IMM": NombreTipo = "imm8"
        Case "MEM": NombreTipo = IIf((op And 4) <> 0, "[1xxh]", "[0xxh]")
        Case "DIR": NombreTipo = "dir"
        Case "KBD", "LCD": NombreTipo = "[" & tipo & "]"
        Case "BXI": NombreTipo = "[BX]"
        Case Else: NombreTipo = tipo
    End Select
End Function

' Semantica de un opcode para la documentacion, con los marcadores de T()
' resueltos: en espanol (por defecto) o en ingles ("en", EF-14)
Public Function IsaDescripcion(ByVal op As Long, Optional ByVal idioma As String = "es") As String
    IsaInit
    If idioma = "en" Then
        IsaDescripcion = T(mTabla(op And &HFF).DescEn)
    Else
        IsaDescripcion = T(mTabla(op And &HFF).Desc)
    End If
End Function

' Modo de direccionamiento, para el Decodificador; en ingles ("en") para
' README_EN.md (EF-14)
Public Function IsaModo(ByVal op As Long, Optional ByVal idioma As String = "es") As String
    Dim ingles As Boolean
    If Not IsaExiste(op) Then IsaModo = "?": Exit Function
    ingles = (idioma = "en")
    With mTabla(op)
        If .Grupo = "ES" Then
            If ingles Then
                IsaModo = "I/O (" & IIf(IsaPuerto(op) = PUERTO_LCD, "LCD", "KBD") & " port)"
            Else
                IsaModo = "E/S (puerto " & IIf(IsaPuerto(op) = PUERTO_LCD, "LCD", "KBD") & ")"
            End If
        ElseIf .Op1 = "BXI" Or .Op2 = "BXI" Then
            IsaModo = IIf(ingles, "register indirect (BX), A8 = 0", "indirecto por registro (BX), A8 = 0")
        ElseIf .Op1 = "MEM" Or .Op2 = "MEM" Then
            IsaModo = IIf(ingles, "direct, A8 = ", "directo, A8 = ") & IIf((op And 4) <> 0, "1", "0")
        ElseIf .Op1 = "DIR" Then
            IsaModo = IIf(ingles, "direct jump", "salto directo")
        ElseIf .Op2 = "IMM" Then
            IsaModo = IIf(ingles, "immediate", "inmediato")
        ElseIf Len(.Op1) > 0 Then
            IsaModo = IIf(ingles, "register", "registro")
        Else
            IsaModo = IIf(ingles, "implicit", T("impl~icito"))
        End If
    End With
End Function

' Condicion de un salto: "" (incondicional), "ZF=1", "CF=0"...
Public Function IsaCondicion(ByVal op As Long) As String
    Select Case op
        Case &HA1: IsaCondicion = "ZF=1"
        Case &HA2: IsaCondicion = "ZF=0"
        Case &HA3: IsaCondicion = "CF=1"
        Case &HA4: IsaCondicion = "CF=0"
        Case &HA5: IsaCondicion = "SF=1"
        Case &HA6: IsaCondicion = "SF=0"
        Case Else: IsaCondicion = ""
    End Select
End Function

' Simbolo que se muestra dentro de la ALU (C.OP)
Public Function IsaSimbolo(ByVal op As Long) As String
    IsaInit
    Select Case mTabla(op And &HFF).Mnem
        Case "ADD": IsaSimbolo = "+"
        Case "SUB", "CMP": IsaSimbolo = "-"
        Case "INC": IsaSimbolo = "+1"
        Case "DEC": IsaSimbolo = "-1"
        Case Else: IsaSimbolo = mTabla(op And &HFF).Mnem
    End Select
End Function

' Numero de opcodes definidos (para la tabla de la hoja Teoria)
Public Function IsaListaOpcodes() As Variant
    Dim op As Long, n As Long, r() As Long
    IsaInit
    ReDim r(0 To 255)
    For op = 0 To 255
        If mDefinido(op) Then r(n) = op: n = n + 1
    Next op
    ReDim Preserve r(0 To n - 1)
    IsaListaOpcodes = r
End Function
