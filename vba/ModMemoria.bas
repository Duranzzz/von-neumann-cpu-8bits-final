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
' =====================================================================

Public Const MARCO_ES As Long = 7            ' marco fijo de E/S

' colores de la matriz
Private Const C_MARCO_PAR As Long = 16446446    ' EEF3FA: marcos 0, 2, 4 y 6
Private Const C_MARCO_IMPAR As Long = 16777215  ' FFFFFF: marcos 1, 3 y 5
Private Const C_MARCO_ES As Long = 15333102     ' EEF6E9 verde claro: marco 7 de E/S
Private Const C_RESIDENTE As Long = 13626050    ' C2EACF: marco con una pagina
Private Const C_LIBRE As Long = 15921906        ' F2F2F2: marco sin pagina
Private Const C_LEER As Long = 10086143      ' 99E6FF -> amarillo claro (BGR de FFE699)
Private Const C_ESCR As Long = 11389944      ' ADCBF8 -> salmon (BGR de F8CBAD)
Private Const C_BASE As Long = 16447220      ' F4F6FA gris azulado: sin acceso todavia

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
    For d = 0 To MARCO_ES * PAG_TAM - 1
        If Val(CStr(v(d + 1, 1))) <> 0 Then MemPintar d
    Next d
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
    EscribirTexto c, Hex2(v)

    ' fondo: el del marco, o resaltado si es la ultima celda accedida
    If direccion = CpuNum(R_ULTMEM) Then
        If CStr(CpuGet(R_ULTMEMT)) = "W" Then c.Interior.Color = C_ESCR Else c.Interior.Color = C_LEER
    ElseIf direccion \ PAG_TAM = MARCO_ES Then
        c.Interior.Color = C_MARCO_ES
    ElseIf ((direccion \ PAG_TAM) Mod 2) = 0 Then
        c.Interior.Color = C_MARCO_PAR
    Else
        c.Interior.Color = C_MARCO_IMPAR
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
Public Function MemLeerEntrada(ByVal s As String, ByRef v As Long) As Boolean
    Dim u As String
    u = UCase$(Trim$(s))
    If Len(u) = 0 Then v = 0: MemLeerEntrada = True: Exit Function
    If Left$(u, 1) = "#" Then
        MemLeerEntrada = LeerNumero(Mid$(u, 2), v)
    ElseIf Right$(u, 1) = "B" And Len(u) >= 3 Then
        MemLeerEntrada = LeerNumero(u, v)
    ElseIf Right$(u, 1) = "H" Or Left$(u, 2) = "0X" Then
        MemLeerEntrada = LeerNumero(u, v)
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
