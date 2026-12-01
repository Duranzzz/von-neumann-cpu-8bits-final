Attribute VB_Name = "ModMemoria"
Option Explicit

' =====================================================================
'  ModMemoria - Memoria principal: 256 posiciones de 8 bits (00h-FFh).
'
'  Almacen: hoja oculta _RAM, fila = direccion + 1
'     A  valor (0..255)
'  El origen de cada byte (fila del editor y tipo I/O/D) se guarda por
'  direccion virtual en el swap (SwapMarcarOrigen, T21): MemTipo lo busca
'  en la pagina que guarda hoy el marco de la celda.
'
'  Primitivas del enunciado: Read(address) y Write(address, value).
'  (En VBA "Write" es una palabra reservada, por eso se llaman
'  MemRead y MemWrite.)
'  La CPU no las llama directamente: sus accesos pasan por la interfaz de
'  ModAcceso (MMU, cache y RAM). La pantalla si las usa; el cargador
'  escribe en el swap (T21).
'  Aqui todas las direcciones son fisicas (8 bits); las virtuales de la CPU
'  (9 bits, MAR) se pasan a celda con AccesoDireccionFisica.
'
'  Marcos fisicos (mapa de memoria de T05): 8 marcos de 32 B, dos filas de
'  la matriz cada uno. marco = direccion \ 32, desplazamiento = Mod 32.
'     marcos 0-6  00h-DFh  paginables: guardan paginas virtuales
'     marco 7     E0h-FFh  fijo, de E/S: E0h-E7h cola de teclado,
'                          E8h-EFh bufer del LCD, F0h-FFh reservado
'  Al lado de cada marco, la pagina que guarda segun las marcas de
'  residencia del swap (SwapResidente, T16); la paginacion (T18, T20) las
'  mantiene al dia.
'
'  Formato de la matriz (T32): los botones del inspector la pasan entera a
'  hexadecimal (por defecto), binario, decimal o mnemonico; LOAD y RESET
'  la devuelven a hexadecimal. Solo cambia el texto de las celdas: el
'  tinte, el marco de E/S, la pagina de cada marco y el borde del PC son
'  los mismos en los cuatro.
'
'  Tinte de cada byte por su origen (EF-13, la segmentacion codigo/datos
'  del Primer Parcial): azul = codigo (opcode mas intenso, operando mas
'  claro), verde = dato (DB, o un byte distinto de 00h que no viene del
'  programa: lo escribio STORE o se edito a mano, el "Dato" del
'  inspector). Lo libre conserva el tinte de su marco (par o impar) y el
'  marco 7 de E/S el suyo; el resalte del ultimo acceso, las lineas entre
'  marcos y el borde del PC van encima. El origen sale del swap (MemTipo).
' =====================================================================

Public Const MARCO_ES As Long = 7            ' marco fijo de E/S

' colores de la matriz
Private Const C_MARCO_PAR As Long = 16446446    ' EEF3FA: libre en los marcos 0, 2, 4 y 6
Private Const C_MARCO_IMPAR As Long = 16777215  ' FFFFFF: libre en los marcos 1, 3 y 5
Private Const C_OPCODE As Long = 15123357       ' 9DC3E6 azul: inicio de instruccion (I)
Private Const C_OPERANDO As Long = 15652797     ' BDD7EE azul claro: operando (O)
Private Const C_DATO As Long = 9359529          ' A9D08E verde: dato (D, o escrito en ejecucion)
Private Const C_MARCO_ES As Long = 15333102     ' EEF6E9 verde claro: marco 7 de E/S
Private Const C_RESIDENTE As Long = 13626050    ' C2EACF: marco con una pagina
Private Const C_LIBRE As Long = 15921906        ' F2F2F2: marco sin pagina
Private Const C_LEER As Long = 10086143      ' 99E6FF -> amarillo claro (BGR de FFE699)
Private Const C_ESCR As Long = 11389944      ' ADCBF8 -> salmon (BGR de F8CBAD)
Private Const C_BASE As Long = 16447220      ' F4F6FA gris azulado: sin acceso todavia

' formatos de la matriz (T32); el elegido se guarda en _RAM!C1
Public Const FMT_HEX As String = "HEX"
Public Const FMT_BIN As String = "BIN"
Public Const FMT_DEC As String = "DEC"
Public Const FMT_MNEM As String = "MNEM"
Private Const RAM_FORMATO As String = "C1"
Private Const C_FMT_ACTIVO As Long = 6567967   ' 1F3864: boton del formato elegido
Private Const C_FMT_BOTON As Long = 15721436   ' DCE3EF: los otros tres
Private Const C_FMT_TEXTO As Long = 6567967    ' 1F3864

Private mFormato As String     ' "" = sin leer (proyecto VBA reiniciado)

' =====================================================================
'  PRIMITIVAS
' =====================================================================
Public Function MemRead(ByVal direccion As Long) As Long
    direccion = direccion And &HFF
    MemRead = CLng(Val(CStr(ThisWorkbook.Worksheets(HOJA_RAM).Cells(direccion + 1, 1).Value))) And &HFF
End Function

Public Sub MemWrite(ByVal direccion As Long, ByVal v As Long)
    direccion = direccion And &HFF
    ThisWorkbook.Worksheets(HOJA_RAM).Cells(direccion + 1, 1).Value = v And &HFF
    MemPintar direccion
    If Abs(direccion - AccesoDireccionFisica(CpuNum(R_MAR))) <= 4 Then MemVentana CpuNum(R_MAR)
End Sub

' Fila del editor del byte de la direccion virtual va (el PC al decodificar)
Public Function MemFilaEditor(ByVal va As Long) As Long
    MemFilaEditor = SwapFilaEditor(va)
End Function

' Tipo del byte de una celda fisica: el de la direccion virtual que guarda
' hoy (la pagina de su marco); "" si el marco no guarda ninguna
Public Function MemTipo(ByVal direccion As Long) As String
    Dim vpn As Long
    direccion = direccion And &HFF
    vpn = SwapPaginaEnMarco(direccion \ PAG_TAM)
    If vpn >= 0 Then MemTipo = SwapTipo(vpn * PAG_TAM + direccion Mod PAG_TAM)
End Function

' RESET (T46): los marcos 0-6 (000h-0DFh) a 00h. AccesoReiniciar la llama
' DESPUES del write-back de las paginas con D = 1, que leen estos bytes. El
' marco 7 de E/S lo reinician sus dispositivos (cola y bufer del LCD); su
' zona reservada F0h-FFh no se toca. Solo repinta las celdas que cambian
Public Sub MemVaciarMarcos()
    Dim v As Variant, d As Long
    With ThisWorkbook.Worksheets(HOJA_RAM).Range("A1:A" & (MARCO_ES * PAG_TAM))
        v = .Value
        .Value = 0
    End With
    ' y las que ya valian 00h pero tenian el tinte de su origen (un operando
    ' o un dato a 0, o un HLT en negrita): sin pagina en el marco, vuelven al
    ' tinte de libre (EF-13). AccesoReiniciar ya quito las marcas de residencia
    For d = 0 To MARCO_ES * PAG_TAM - 1
        If Val(CStr(v(d + 1, 1))) <> 0 Then
            MemPintar d
        ElseIf MemCelda(d).Interior.Color <> MemTinte(d, 0, "") Or MemCelda(d).Font.Bold Then
            MemPintar d
        End If
    Next d
    ' LOAD y RESET pasan por aqui: la matriz vuelve a hexadecimal (T32)
    If MemFormato() <> FMT_HEX Then MemFormatoFijar FMT_HEX
End Sub

' Borra toda la memoria
Public Sub MemReset()
    With ThisWorkbook.Worksheets(HOJA_RAM)
        .Range("A1:A256").Value = 0
    End With
    CpuSet R_ULTMEM, -1
    CpuSet R_ULTPC, -1
    MemPintarTodo
End Sub

' =====================================================================
'  MATRIZ 16 x 16 EN LA HOJA
' =====================================================================
Public Function MemCelda(ByVal direccion As Long) As Range
    direccion = direccion And &HFF
    Set MemCelda = Sim().Range("MEM_GRID").Cells((direccion \ 16) + 1, (direccion Mod 16) + 1)
End Function

Public Sub MemPintar(ByVal direccion As Long)
    Dim c As Range, v As Long, tipo As String
    Application.EnableEvents = False
    Set c = MemCelda(direccion)
    v = MemRead(direccion)
    tipo = MemTipo(direccion)
    EscribirTexto c, MemTextoCelda(direccion, v, tipo)

    ' fondo: resaltado si es la ultima celda accedida; si no, el del marco 7
    ' de E/S o el del origen del byte (EF-13), y lo libre con el de su marco
    If direccion = CpuNum(R_ULTMEM) Then
        If CStr(CpuGet(R_ULTMEMT)) = "W" Then c.Interior.Color = C_ESCR Else c.Interior.Color = C_LEER
    Else
        c.Interior.Color = MemTinte(direccion, v, tipo)
    End If

    ' texto: los ceros en gris, lo ocupado en negro
    If v = 0 And tipo = "" Then
        c.Font.Color = RGB(128, 128, 128): c.Font.Bold = False
    Else
        c.Font.Color = RGB(0, 0, 0): c.Font.Bold = (tipo = "I")
    End If

    ' borde azul grueso en la celda a la que apunta el PC; si no, el fino y,
    ' en la primera y la ultima fila de cada marco, la linea entre marcos
    If direccion = CpuNum(R_ULTPC) Then
        c.BorderAround xlContinuous, xlThick, , RGB(31, 78, 121)
    Else
        c.BorderAround xlContinuous, xlThin, , RGB(191, 191, 191)
        If (direccion \ 16) Mod 2 = 1 And direccion < &HF0 Then
            With c.Borders(xlEdgeBottom): .LineStyle = xlContinuous: .Weight = xlMedium: .Color = RGB(31, 56, 100): End With
        ElseIf (direccion \ 16) Mod 2 = 0 And direccion >= &H10 Then
            With c.Borders(xlEdgeTop): .LineStyle = xlContinuous: .Weight = xlMedium: .Color = RGB(31, 56, 100): End With
        End If
    End If
    Application.EnableEvents = True
End Sub

' Origen de un byte para su tinte (EF-13): "I" inicio de instruccion, "O"
' operando, "D" dato (DB, o un byte distinto de 00h que no viene del
' programa: lo escribio STORE o se edito a mano), "" libre; "E" en el
' marco 7 de E/S, que tiene su propio color sea cual sea su contenido
Public Function MemOrigen(ByVal direccion As Long, ByVal v As Long, ByVal tipo As String) As String
    If (direccion And &HFF) \ PAG_TAM = MARCO_ES Then
        MemOrigen = "E"
    ElseIf tipo = "I" Or tipo = "O" Or tipo = "D" Then
        MemOrigen = tipo
    ElseIf v <> 0 Then
        MemOrigen = "D"
    End If
End Function

' Color de fondo de una celda sin resaltar: el de su origen; lo libre, el
' de su marco (par o impar), como en T17
Private Function MemTinte(ByVal direccion As Long, ByVal v As Long, ByVal tipo As String) As Long
    Select Case MemOrigen(direccion, v, tipo)
        Case "E": MemTinte = C_MARCO_ES
        Case "I": MemTinte = C_OPCODE
        Case "O": MemTinte = C_OPERANDO
        Case "D": MemTinte = C_DATO
        Case Else
            If (((direccion And &HFF) \ PAG_TAM) Mod 2) = 0 Then MemTinte = C_MARCO_PAR Else MemTinte = C_MARCO_IMPAR
    End Select
End Function

' Para las pruebas y la leyenda (EF-13): el color de cada origen, en el
' orden "I O D libre-par libre-impar E leido escrito"
Public Function Test_MatrizColores() As String
    Test_MatrizColores = C_OPCODE & " " & C_OPERANDO & " " & C_DATO & " " & C_MARCO_PAR & " " & _
                         C_MARCO_IMPAR & " " & C_MARCO_ES & " " & C_LEER & " " & C_ESCR
End Function

' Los 32 bytes del marco pfn: su tinte depende de la pagina que guarda
' (EF-13). SwapMarcarResidente lo llama al entrar una pagina en el marco:
' en un fallo de pagina, la copia (SwapPaginaAMarco) repinta cada byte
' antes de que la tabla marque la pagina en su marco
Public Sub MemPintarMarco(ByVal pfn As Long)
    Dim k As Long
    For k = 0 To PAG_TAM - 1
        MemPintar (pfn And 7) * PAG_TAM + k
    Next k
End Sub

Public Sub MemPintarTodo()
    Dim d As Long
    Application.ScreenUpdating = False
    For d = 0 To 255
        MemPintar d
    Next d
    MemPintarMarcos
    Application.ScreenUpdating = True
End Sub

' Columna de marcos: "M3" y debajo la pagina que guarda ("P9"), "-" si no
' guarda ninguna, o "E/S" en el marco 7
Public Sub MemPintarMarcos()
    Dim pfn As Long, vpn As Long, pagina As Long, c As Range, eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    For pfn = 0 To 7
        Set c = Sim().Range("MEM_MARCOS").Cells(pfn * 2 + 1, 1).MergeArea
        pagina = -1
        For vpn = 0 To PAG_NUM - 1
            If SwapResidente(vpn) = pfn Then pagina = vpn: Exit For
        Next vpn
        If pfn = MARCO_ES Then
            c.Value = "M7" & vbLf & "E/S"
            c.Interior.Color = C_MARCO_ES
        ElseIf pagina >= 0 Then
            c.Value = "M" & pfn & vbLf & "P" & pagina
            c.Interior.Color = C_RESIDENTE
        Else
            c.Value = "M" & pfn & vbLf & "-"
            c.Interior.Color = C_LIBRE
        End If
    Next pfn
    Application.EnableEvents = eventos
End Sub

' Marco y desplazamiento de una direccion fisica: "marco 4 + 00h", y en el
' marco 7 la parte de E/S que ocupa
Public Function MemTextoMarco(ByVal direccion As Long) As String
    Dim s As String
    direccion = direccion And &HFF
    s = "marco " & (direccion \ PAG_TAM) & " + " & HexH(direccion Mod PAG_TAM)
    If direccion \ PAG_TAM = MARCO_ES Then
        Select Case direccion
            Case &HE0 To &HE7: s = s & " (E/S: cola de teclado)"
            Case &HE8 To &HEF: s = s & T(" (E/S: b~ufer del LCD)")
            Case Else: s = s & " (E/S: reservado)"
        End Select
    End If
    MemTextoMarco = s
End Function

' Resalta la celda leida ("R") o escrita ("W") y quita el resalte anterior
Public Sub MemMarcarAcceso(ByVal direccion As Long, ByVal tipo As String)
    Dim anterior As Long
    TablaSeleccionOcultar              ' el siguiente acceso quita la consulta de la tabla (EF-12)
    anterior = CpuNum(R_ULTMEM)
    CpuSet R_ULTMEM, direccion And &HFF
    CpuSet R_ULTMEMT, tipo
    If anterior >= 0 And anterior <> direccion Then MemPintar anterior
    MemPintar direccion
End Sub

' Mueve el marco del PC en la matriz
Public Sub MemMarcarPC(ByVal direccion As Long)
    Dim anterior As Long
    anterior = CpuNum(R_ULTPC)
    CpuSet R_ULTPC, direccion And &HFF
    If anterior >= 0 And anterior <> direccion Then MemPintar anterior
    MemPintar direccion
End Sub

' FAULT (EF-24): recuadro rojo sobre la celda fisica pa del fallo, encima
' del tinte y del borde del PC; con pa < 0 se oculta. La forma FAULT_CELDA
' se crea la primera vez, como los recuadros de la tabla de marcos (EF-12),
' y guarda su celda en el texto alternativo
Public Sub MemSenalarFallo(ByVal pa As Long)
    Dim sh As Shape, c As Range
    Set sh = Forma("FAULT_CELDA")
    If pa < 0 Then
        If Not sh Is Nothing Then
            If sh.Visible Then sh.Visible = msoFalse
        End If
        Exit Sub
    End If
    Set c = MemCelda(pa)
    If sh Is Nothing Then
        Set sh = Sim().Shapes.AddShape(msoShapeRectangle, c.Left, c.Top, c.Width, c.Height)
        sh.Name = "FAULT_CELDA"
        sh.Fill.Visible = msoFalse
        sh.Line.ForeColor.RGB = RGB(192, 0, 0)       ' C00000, el rojo de la lampara FAULT
        sh.Line.Weight = 3
        sh.Shadow.Visible = msoFalse
        sh.Placement = xlMoveAndSize                 ' sigue a su celda
    Else
        sh.Left = c.Left: sh.Top = c.Top: sh.Width = c.Width: sh.Height = c.Height
    End If
    sh.AlternativeText = HexH(pa)
    sh.Visible = msoTrue
End Sub

' La celda que rodea el recuadro FAULT ("05h"), comprobada por su
' posicion; "-" si no hay recuadro
Public Function MemFalloCelda() As String
    Dim sh As Shape, c As Range, pa As Long
    Set sh = Forma("FAULT_CELDA")
    MemFalloCelda = "-"
    If sh Is Nothing Then Exit Function
    If Not sh.Visible Then Exit Function
    pa = CLng("&H" & Left$(sh.AlternativeText, 2))
    Set c = MemCelda(pa)
    If Abs(sh.Left - c.Left) < 1 And Abs(sh.Top - c.Top) < 1 Then
        MemFalloCelda = HexH(pa)
    Else
        MemFalloCelda = HexH(pa) & " (desplazado)"
    End If
End Function

' =====================================================================
'  FORMATO DE LA MATRIZ (T32)
' =====================================================================
Public Function MemFormato() As String
    If Len(mFormato) = 0 Then
        mFormato = CStr(ThisWorkbook.Worksheets(HOJA_RAM).Range(RAM_FORMATO).Value)
        If Len(mFormato) = 0 Then mFormato = FMT_HEX
    End If
    MemFormato = mFormato
End Function

' Pasa toda la matriz a un formato: binario y mnemonico van en dos lineas
' de letra compacta, 4,5 pt (8 cifras no caben en una celda de 24 pt con la
' letra normal, y con 5 pt dos lineas ya piden 18 pt de alto y la fila
' tiene 15,75); hexadecimal y decimal, en una. Repinta las 256 celdas y
' marca el boton del formato elegido
Public Sub MemFormatoFijar(ByVal formato As String)
    Dim compacto As Boolean, eventos As Boolean
    formato = UCase$(formato)
    If formato <> FMT_BIN And formato <> FMT_DEC And formato <> FMT_MNEM Then formato = FMT_HEX
    mFormato = formato
    ThisWorkbook.Worksheets(HOJA_RAM).Range(RAM_FORMATO).Value = formato
    compacto = (formato = FMT_BIN Or formato = FMT_MNEM)
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    With Sim().Range("MEM_GRID")
        .WrapText = compacto
        .Font.Size = IIf(compacto, 4.5, 9.5)
    End With
    Application.EnableEvents = eventos
    MemPintarTodo
    MemFormatoBotones
End Sub

' Botones del inspector: el del formato elegido, en oscuro
Public Sub MemFormatoBotones()
    Dim f As Variant, s As Shape, activo As Boolean
    For Each f In Array(FMT_HEX, FMT_BIN, FMT_DEC, FMT_MNEM)
        Set s = Forma("BTN_FMT_" & f)
        If Not s Is Nothing Then
            activo = (f = MemFormato())
            s.Fill.ForeColor.RGB = IIf(activo, C_FMT_ACTIVO, C_FMT_BOTON)
            s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = IIf(activo, RGB(255, 255, 255), C_FMT_TEXTO)
        End If
    Next f
End Sub

Public Sub Btn_FormatoHex()
    MemFormatoFijar FMT_HEX
End Sub

Public Sub Btn_FormatoBin()
    MemFormatoFijar FMT_BIN
End Sub

Public Sub Btn_FormatoDec()
    MemFormatoFijar FMT_DEC
End Sub

Public Sub Btn_FormatoMnem()
    MemFormatoFijar FMT_MNEM
End Sub

' Texto de una celda en el formato de la matriz:
'   HEX  "2A" | BIN "0010" sobre "1010" | DEC "42"
'   MNEM la instruccion ("MOV" sobre "AX"), su operando ("00h", "[82h]",
'        "->16h" en los saltos) o el dato ("DB" sobre "05h"); una celda sin
'        programa, en hexadecimal
Public Function MemTextoCelda(ByVal direccion As Long, ByVal v As Long, ByVal tipo As String) As String
    Select Case MemFormato()
        Case FMT_BIN: MemTextoCelda = Left$(Bin8(v), 4) & vbLf & Right$(Bin8(v), 4)
        Case FMT_DEC: MemTextoCelda = CStr(v)
        Case FMT_MNEM: MemTextoCelda = TextoMnemonico(direccion, v, tipo)
        Case Else: MemTextoCelda = Hex2(v)
    End Select
End Function

Private Function TextoMnemonico(ByVal direccion As Long, ByVal v As Long, ByVal tipo As String) As String
    Dim ins As TInstr, regs As String
    Select Case tipo
        Case "I"
            If Not IsaExiste(v) Then TextoMnemonico = Hex2(v): Exit Function
            ins = IsaInfo(v)
            If ins.Op1 Like "[A-D]X" Then regs = ins.Op1
            If ins.Op1 = "BXI" Then regs = "[BX]"                  ' STORE [BX], reg (EF-22)
            If ins.Op2 Like "[A-D]X" Then regs = regs & IIf(Len(regs) > 0, ",", "") & ins.Op2
            If ins.Op2 = "BXI" Then regs = regs & ",[BX]"          ' LOAD reg, [BX]
            TextoMnemonico = ins.Mnem & IIf(Len(regs) > 0, vbLf & regs, "")
        Case "O"
            ins = IsaInfo(MemRead(direccion - 1))
            If ins.Op1 = "MEM" Or ins.Op2 = "MEM" Then
                TextoMnemonico = "[" & IIf((ins.Opcode And 4) <> 0, "1", "") & Hex2(v) & "h]"
            ElseIf ins.Op1 = "DIR" Then
                TextoMnemonico = T("->") & Hex2(v) & "h"
            Else
                TextoMnemonico = Hex2(v) & "h"
            End If
        Case "D"
            TextoMnemonico = "DB" & vbLf & Hex2(v) & "h"
        Case Else
            TextoMnemonico = Hex2(v)
    End Select
End Function

' Para las pruebas: elige el formato con su boton ("" = no pulsa ninguno)
' y devuelve "formato | celdas 00h-03h | celda 20h | lineas y letra |
' boton activo" (el salto de linea de una celda, como "/")
Public Function Test_MatrizFormato(ByVal formato As String) As String
    Dim d As Variant, s As String, f As Variant, activo As String
    On Error GoTo fallo
    If Len(formato) > 0 Then Application.Run "Btn_Formato" & formato
    For Each d In Array(0, 1, 2, 3)
        s = s & IIf(Len(s) > 0, " ", "") & Replace(MemCelda(CLng(d)).Text, vbLf, "/")
    Next d
    For Each f In Array(FMT_HEX, FMT_BIN, FMT_DEC, FMT_MNEM)
        If Forma("BTN_FMT_" & f).Fill.ForeColor.RGB = C_FMT_ACTIVO Then activo = activo & CStr(f)
    Next f
    With Sim().Range("MEM_GRID")
        Test_MatrizFormato = MemFormato() & " | " & s & " | " & Replace(MemCelda(&H20).Text, vbLf, "/") & " | " & _
                             IIf(.WrapText, T("2 l~ineas"), T("1 l~inea")) & " letra " & Replace(CStr(.Font.Size), ",", ".") & _
                             " | boton " & activo
    End With
    Exit Function
fallo:
    Test_MatrizFormato = "ERR " & Err.Description
End Function

' Para las pruebas: lo que no depende del formato (tinte, bordes, negrita y
' color de letra de las 256 celdas, y la columna de marcos)
Public Function Test_MatrizFoto() As String
    Dim d As Long, s As String, c As Range
    On Error GoTo fallo
    For d = 0 To 255
        Set c = MemCelda(d)
        s = s & c.Interior.Color & "," & c.Borders(xlEdgeTop).Weight & "," & c.Borders(xlEdgeBottom).Weight & "," & _
            c.Borders(xlEdgeLeft).Weight & "," & c.Font.Bold & "," & c.Font.Color & ";"
    Next d
    For d = 0 To 7
        s = s & Sim().Range("MEM_MARCOS").Cells(d * 2 + 1, 1).Value & ";"
    Next d
    Test_MatrizFoto = s
    Exit Function
fallo:
    Test_MatrizFoto = "ERR " & Err.Description
End Function

' =====================================================================
'  PANEL "PRIMITIVAS DE MEMORIA" DEL DIAGRAMA
'  Muestra la ultima llamada a Read(address) o Write(address, value):
'  amarillo = lectura, salmon = escritura (los colores de la matriz).
' =====================================================================
Public Sub PrimitivaMostrar(ByVal texto As String, ByVal tipo As String)
    Dim s As Shape
    Set s = Forma("PRIM_ULT")
    If s Is Nothing Then Exit Sub
    If Len(texto) = 0 Then texto = ChrW(8211)
    s.TextFrame2.TextRange.Text = texto
    Select Case tipo
        Case "R": s.Fill.ForeColor.RGB = C_LEER
        Case "W": s.Fill.ForeColor.RGB = C_ESCR
        Case Else: s.Fill.ForeColor.RGB = C_BASE
    End Select
End Sub

' =====================================================================
'  VENTANA DE MEMORIA DEL DIAGRAMA (8 filas; la 4a es la celda del MAR)
'  centro = direccion virtual del MAR. Cada fila muestra su direccion
'  virtual y su byte: el de su celda fisica o, si la pagina esta fuera de
'  la RAM, el del swap (MmuLeerVirtual).
' =====================================================================
Public Sub MemVentana(ByVal centro As Long)
    Dim i As Long, d As Long, v As Long
    For i = 1 To 8
        d = centro + i - 4
        If d < 0 Or d > &H1FF Then
            FijarTexto "MEMW_D" & i, ""
            FijarTexto "MEMW_H" & i, ""
            FijarTexto "MEMW_B" & i, ""
        Else
            v = MmuLeerVirtual(d)
            FijarTexto "MEMW_D" & i, HexV(d)
            FijarTexto "MEMW_H" & i, Hex2(v)
            FijarTexto "MEMW_B" & i, Bin8(v)
        End If
    Next i
End Sub

' Resalta (o no) la fila del MAR en la ventana del diagrama
Public Sub MemVentanaResaltar(ByVal tipo As String)
    Dim n As Variant, s As Shape, tinte As Long
    Select Case tipo
        Case "R": tinte = RGB(255, 230, 153)
        Case "W": tinte = RGB(248, 203, 173)
        Case Else: tinte = RGB(255, 242, 204)
    End Select
    For Each n In Array("MEMW_D4", "MEMW_H4", "MEMW_B4")
        Set s = Forma(CStr(n))
        If Not s Is Nothing Then s.Fill.ForeColor.RGB = tinte
    Next n
End Sub

' =====================================================================
'  INSPECTOR (celda seleccionada de la matriz)
' =====================================================================
Public Sub MemInspeccionar(ByVal direccion As Long)
    Dim v As Long, ws As Worksheet, detalle As String, tipo As String, op As Long
    Set ws = Sim()
    direccion = direccion And &HFF
    v = MemRead(direccion)
    tipo = MemTipo(direccion)

    Select Case tipo
        Case "I"
            detalle = T("Instrucci~on: ") & IsaTexto(v, MemRead(direccion + 1))
        Case "O"
            op = MemRead(direccion - 1)
            detalle = T("Operando de ") & IsaTexto(op, v)
        Case "D"
            detalle = "Dato (DB)"
        Case Else
            If IsaExiste(v) And direccion \ PAG_TAM <> MARCO_ES And v <> 0 Then
                detalle = T("Como instrucci~on ser~ia: ") & IsaTexto(v, MemRead(direccion + 1))
            ElseIf v = 0 Then
                detalle = T("Libre (00h = HLT si se ejecutara)")
            Else
                detalle = "Dato"
            End If
    End Select

    Application.EnableEvents = False
    ws.Range("INSP_DIR").Value = "'" & HexH(direccion) & "  (" & direccion & ")  " & _
                                 MemTextoMarco(direccion) & "  " & TextoVirtuales(direccion)
    ws.Range("INSP_HEX").Value = "'" & HexH(v)
    ws.Range("INSP_BIN").Value = "'" & Bin8(v) & "b"
    ws.Range("INSP_DEC").Value = "'" & v & T("   (con signo: ") & ConSigno(v) & ")"
    ws.Range("INSP_MNEM").Value = detalle
    Application.EnableEvents = True
End Sub

' Direccion virtual que guarda hoy la celda fisica pa: "VA 082h" (la de la
' pagina de su marco; nada si el marco no guarda ninguna)
Private Function TextoVirtuales(ByVal pa As Long) As String
    Dim va As Long, s As String
    For va = 0 To &H1FF
        If AccesoDireccionFisica(va) = pa Then s = s & IIf(Len(s) > 0, " y ", "VA ") & HexV(va)
    Next va
    TextoVirtuales = s
End Function

' Lo que el usuario escribe en una celda de la matriz:
'   hexadecimal por defecto (0A, 3F, 0x3F, 3Fh) | #123 decimal | 00101010b binario
'   (el decimal va con prefijo # porque un sufijo "d" chocaria con el digito hex D)
'   Sin prefijo ni sufijo manda el formato de la matriz (T32): en decimal,
'   42 es 42; en binario, hasta 8 cifras 0/1 (Excel quita los ceros de la
'   izquierda de 00101010; las dos lineas de la celda tambien valen); en
'   hexadecimal y mnemonico, hexadecimal
Public Function MemLeerEntrada(ByVal s As String, ByRef v As Long) As Boolean
    Dim u As String
    u = UCase$(Replace(Replace(Trim$(s), vbLf, ""), " ", ""))
    If Len(u) = 0 Then v = 0: MemLeerEntrada = True: Exit Function
    If Left$(u, 1) = "#" Then
        MemLeerEntrada = LeerNumero(Mid$(u, 2), v)
    ElseIf Right$(u, 1) = "B" And Len(u) >= 3 Then
        MemLeerEntrada = LeerNumero(u, v)
    ElseIf Right$(u, 1) = "H" Or Left$(u, 2) = "0X" Then
        MemLeerEntrada = LeerNumero(u, v)
    ElseIf MemFormato() = FMT_DEC And Not u Like "*[!0-9]*" Then
        MemLeerEntrada = LeerNumero(u, v)
    ElseIf MemFormato() = FMT_BIN And Len(u) <= 8 And Not u Like "*[!01]*" Then
        MemLeerEntrada = LeerNumero(u & "B", v)
    Else
        MemLeerEntrada = LeerNumero(u & "H", v)
    End If
    If MemLeerEntrada And v > 255 Then MemLeerEntrada = False
End Function

' Direccion de una celda de la matriz, o -1 si la celda no es de la matriz
Public Function MemDireccionDeCelda(ByVal c As Range) As Long
    Dim g As Range, f As Long, k As Long
    Set g = Sim().Range("MEM_GRID")
    If Intersect(c, g) Is Nothing Then MemDireccionDeCelda = -1: Exit Function
    f = c.Row - g.Row
    k = c.Column - g.Column
    MemDireccionDeCelda = f * 16 + k
End Function

' Para las pruebas (T33): rotulos de fila de la matriz (la columna a la
' izquierda de MEM_GRID) con el aviso de numero como texto ignorado, y la
' alineacion de los bytes: "n de 16 | 00 10 ... F0 | horizontal vertical"
Public Function Test_MatrizRotulos() As String
    Dim rot As Range, c As Range, n As Long, s As String
    On Error GoTo fallo
    Set rot = Sim().Range("MEM_GRID").Columns(1).Offset(0, -1)
    For Each c In rot.Cells
        If c.Errors.Item(xlNumberAsText).Ignore Then n = n + 1
        s = s & IIf(Len(s) > 0, " ", "") & c.Text
    Next c
    With Sim().Range("MEM_GRID")
        Test_MatrizRotulos = n & " de " & rot.Cells.Count & " | " & s & " | " & .HorizontalAlignment & " " & .VerticalAlignment
    End With
    Exit Function
fallo:
    Test_MatrizRotulos = "ERR " & Err.Description
End Function

' Para las pruebas (T33): celdas con el triangulito verde de "numero
' almacenado como texto" (el aviso existe y no esta ignorado; Value solo
' dice que existe): "n" y las cinco primeras. soloMatriz = la matriz con
' su cabecera y sus rotulos de fila; si no, toda la hoja Simulador
Public Function Test_AvisosTexto(ByVal soloMatriz As Boolean) As String
    Dim c As Range, n As Long, s As String, aviso As Boolean, zona As Range
    On Error Resume Next
    Set zona = Sim().UsedRange
    If soloMatriz Then Set zona = Sim().Range("MEM_GRID").Offset(-1, -1).Resize(17, 17)
    For Each c In zona.Cells
        aviso = False
        aviso = c.Errors.Item(xlNumberAsText).Value And Not c.Errors.Item(xlNumberAsText).Ignore
        If aviso Then
            n = n + 1
            If n <= 5 Then s = s & " " & c.Address(False, False)
        End If
    Next c
    On Error GoTo 0
    Test_AvisosTexto = n & IIf(n > 0, ":" & s, "")
End Function
