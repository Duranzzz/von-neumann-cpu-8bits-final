Attribute VB_Name = "ModAnimacion"
Option Explicit

' =====================================================================
'  ModAnimacion - todo lo que se ve moverse en el diagrama.
'
'  Cableado = grafo de aristas (formas E_*). Una RUTA es una secuencia
'  de aristas (hoja oculta _Rutas). Encender una ruta:
'    - pinta sus aristas de naranja SIN cambiar el grosor,
'    - las trae al frente (quedan por encima de las grises),
'    - deja una sola punta de flecha, en el destino.
'  Al apagarla, cada arista recupera su color y sus puntas de reposo
'  (hoja oculta _Aristas).
'
'  Velocidad: el dato viaja a velocidad CONSTANTE (puntos/segundo), asi
'  un bus largo y uno corto se recorren al mismo ritmo. El control
'  deslizante (1..10) escala esa velocidad; 10 es el maximo.
' =====================================================================

Private Const COL_ON As Long = 3243501       ' ED7D31 naranja
Private Const COL_FLASH As Long = 49407      ' FFC000 ambar
Private Const COL_CHIP As Long = 6240798     ' 1E3A5F azul marino (valor actual)
Private Const VEL_MAX As Double = 900        ' puntos por segundo con el control al maximo
Private Const T_MIN_TRAMO As Double = 0.12   ' duracion minima de un recorrido (s) al maximo
Private Const N_FILAS_MICRO As Long = 15      ' filas del panel Microprogram (MICROP_01..15)

' =====================================================================
'  VELOCIDAD
' =====================================================================
' Factor 0.15 (nivel 1, muy lento) .. 1.0 (nivel 10, maximo)
Public Function Factor() As Double
    Dim v As Long
    v = CpuNum(R_VELOC)
    If v < 1 Then v = 1
    If v > 10 Then v = 10
    Factor = 0.15 + 0.85 * (v - 1) / 9
End Function

Public Function Animando() As Boolean
    Dim a As Variant
    a = CpuGet(R_ANIMAR)
    If VarType(a) = vbBoolean Then Animando = a Else Animando = (CStr(a) <> "False" And CStr(a) <> "0" And CStr(a) <> "")
End Function

' Pausa escalada por la velocidad
Public Sub Pausa(ByVal segundosAlMaximo As Double)
    Espera segundosAlMaximo / Factor()
End Sub

' =====================================================================
'  RUTAS
' =====================================================================
Private Function FilaRuta(ByVal id As String) As Long
    Dim ws As Worksheet, f As Variant
    Set ws = Hoja(HOJA_RUTAS)
    f = Application.Match(id, ws.Range("A:A"), 0)
    If IsError(f) Then FilaRuta = 0 Else FilaRuta = CLng(f)
End Function

Public Sub EncenderRuta(ByVal id As String)
    Dim ws As Worksheet, f As Long, partes As Variant, k As Long
    Dim nom As String, dirn As Long, s As Shape, p As Long

    Set ws = Hoja(HOJA_RUTAS)
    f = FilaRuta(id)
    If f = 0 Then Traza "Ruta inexistente: " & id: Exit Sub
    VistaSeguirRuta id                  ' con "Seguir la accion", la vista va a la ruta
    partes = Split(CStr(ws.Cells(f, 2).Value), ";")
    For k = LBound(partes) To UBound(partes)
        p = InStr(partes(k), ":")
        nom = Left$(partes(k), p - 1)
        dirn = CLng(Mid$(partes(k), p + 1))
        Set s = Forma(nom)
        If Not s Is Nothing Then
            s.Line.ForeColor.RGB = COL_ON
            s.Line.DashStyle = msoLineSolid
            s.Line.BeginArrowheadStyle = msoArrowheadNone
            s.Line.EndArrowheadStyle = msoArrowheadNone
            If k = UBound(partes) Then
                If dirn > 0 Then s.Line.EndArrowheadStyle = msoArrowheadTriangle _
                            Else s.Line.BeginArrowheadStyle = msoArrowheadTriangle
            End If
            s.ZOrder msoBringToFront
        End If
    Next k
End Sub

Public Sub ApagarRutas()
    Dim ws As Worksheet, r As Long, ultima As Long, s As Shape
    Set ws = Hoja(HOJA_ARISTAS)
    ultima = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To ultima
        Set s = Forma(CStr(ws.Cells(r, 1).Value))
        If Not s Is Nothing Then
            If s.Line.ForeColor.RGB = COL_ON Then
                s.Line.ForeColor.RGB = CLng(ws.Cells(r, 4).Value)
                s.Line.BeginArrowheadStyle = IIf(ws.Cells(r, 2).Value = 1, msoArrowheadTriangle, msoArrowheadNone)
                s.Line.EndArrowheadStyle = IIf(ws.Cells(r, 3).Value = 1, msoArrowheadTriangle, msoArrowheadNone)
                If ws.Cells(r, 5).Value = 1 Then s.Line.DashStyle = msoLineDash
            End If
        End If
    Next r
    BusReposo                          ' el bus externo tambien queda libre (ModBus)
    MmuReposo                          ' y el panel MMU, en gris hasta otro acceso (ModVirtual)
End Sub

' Enciende la ruta y, si la animacion esta activa, hace viajar el dato
Public Sub Transferir(ByVal id As String, ByVal texto As String)
    TriRuta id, texto                  ' buffers tri-estado del bus (ModBus)
    EncenderRuta id
    If Animando() Then
        Pausa 0.05
        Viajar id, texto
    End If
End Sub

' _Rutas guarda las coordenadas del momento en que se genero el libro, pero
' los cables estan anclados a las celdas: con otra escala de pantalla las
' columnas miden distinto y los cables se mueven con ellas. Cada punto se
' reescala del recuadro guardado al recuadro actual de las aristas de la ruta.
' Es el camino de respaldo de PuntosRuta (EF-10): el normal lee los vertices
' de los cables (PuntosCables). Aproxima, porque Excel mueve cada forma con
' su celda y no escala su desplazamiento dentro de ella: con las columnas un
' 25 % mas anchas queda a menos de 3 pt de los cables.
Private Sub AjustarAlCable(ByVal aristas As String, ByRef xs() As Double, ByRef ys() As Double, ByVal n As Long)
    Dim partes As Variant, k As Long, s As Shape, hay As Boolean, p As Long
    Dim ax0 As Double, ax1 As Double, ay0 As Double, ay1 As Double
    Dim gx0 As Double, gx1 As Double, gy0 As Double, gy1 As Double

    If Len(aristas) = 0 Then Exit Sub
    partes = Split(aristas, ";")
    For k = LBound(partes) To UBound(partes)
        ' cada parte es "nombre:sentido"; una sin ":" no nombra ninguna arista
        p = InStr(partes(k), ":")
        Set s = Nothing
        If p > 1 Then Set s = Forma(Left$(partes(k), p - 1))
        If Not s Is Nothing Then
            If Not hay Then
                ax0 = s.Left: ax1 = s.Left + s.Width
                ay0 = s.Top: ay1 = s.Top + s.Height
                hay = True
            Else
                If s.Left < ax0 Then ax0 = s.Left
                If s.Left + s.Width > ax1 Then ax1 = s.Left + s.Width
                If s.Top < ay0 Then ay0 = s.Top
                If s.Top + s.Height > ay1 Then ay1 = s.Top + s.Height
            End If
        End If
    Next k
    If Not hay Then Exit Sub

    gx0 = xs(0): gx1 = xs(0)
    gy0 = ys(0): gy1 = ys(0)
    For k = 1 To n - 1
        If xs(k) < gx0 Then gx0 = xs(k)
        If xs(k) > gx1 Then gx1 = xs(k)
        If ys(k) < gy0 Then gy0 = ys(k)
        If ys(k) > gy1 Then gy1 = ys(k)
    Next k
    For k = 0 To n - 1
        xs(k) = Reescalar(xs(k), gx0, gx1, ax0, ax1)
        ys(k) = Reescalar(ys(k), gy0, gy1, ay0, ay1)
    Next k
End Sub

' Lleva v del intervalo [g0, g1] al [a0, a1]; si la ruta no se extiende en
' ese eje (un cable recto), va al centro del intervalo actual
Private Function Reescalar(ByVal v As Double, ByVal g0 As Double, ByVal g1 As Double, ByVal a0 As Double, ByVal a1 As Double) As Double
    If g1 - g0 < 0.01 Then
        Reescalar = (a0 + a1) / 2
    Else
        Reescalar = a0 + (v - g0) * (a1 - a0) / (g1 - g0)
    End If
End Function

' Los puntos de una ruta sacados de sus cables tal como estan ahora: los
' vertices de cada forma E_*, en el sentido de la ruta ("nombre:1" de a a b,
' "nombre:-1" al reves), con el punto de union de dos aristas seguidas una
' sola vez. Siguen a los cables con cualquier escala de pantalla, porque son
' los cables. Dentro de un selector no hay arista: el dato salta de la
' entrada a la salida, como en la polilinea guardada. Devuelve cuantos
' puntos hay; 0 si falta alguna arista o no se pueden leer sus vertices.
Private Function PuntosCables(ByVal aristas As String, ByRef xs() As Double, ByRef ys() As Double) As Long
    Dim partes As Variant, k As Long, p As Long, s As Shape, v As Variant
    Dim i As Long, i0 As Long, i1 As Long, paso As Long, n As Long
    Dim vx As Double, vy As Double, nuevo As Boolean
    On Error GoTo fallo
    If Len(aristas) = 0 Then Exit Function
    partes = Split(aristas, ";")
    ReDim xs(0 To 31): ReDim ys(0 To 31)
    For k = LBound(partes) To UBound(partes)
        p = InStr(partes(k), ":")
        If p < 2 Then Exit Function
        Set s = Forma(Left$(partes(k), p - 1))
        If s Is Nothing Then Exit Function
        v = s.Vertices
        If Val(Mid$(partes(k), p + 1)) > 0 Then
            i0 = LBound(v, 1): i1 = UBound(v, 1): paso = 1
        Else
            i0 = UBound(v, 1): i1 = LBound(v, 1): paso = -1
        End If
        For i = i0 To i1 Step paso
            vx = v(i, LBound(v, 2)): vy = v(i, LBound(v, 2) + 1)
            nuevo = True
            If n > 0 Then nuevo = (Abs(vx - xs(n - 1)) + Abs(vy - ys(n - 1)) > 0.5)
            If nuevo Then
                If n > UBound(xs) Then ReDim Preserve xs(0 To 2 * n): ReDim Preserve ys(0 To 2 * n)
                xs(n) = vx: ys(n) = vy: n = n + 1
            End If
        Next i
    Next k
    If n >= 2 Then PuntosCables = n
    Exit Function
fallo:
    PuntosCables = 0
End Function

' Los puntos de la polilinea de una ruta; devuelve cuantos hay (0 si la ruta
' no existe o tiene menos de 2). Primero, los de sus cables (PuntosCables);
' si no se pueden leer, la polilinea que _Rutas guardo al generar el libro,
' llevada al recuadro actual de los cables (AjustarAlCable). Lo usan Viajar y
' las pruebas, asi que las pruebas miden el mismo recorrido que se anima.
Private Function PuntosRuta(ByVal id As String, ByRef xs() As Double, ByRef ys() As Double, _
                            Optional ByVal conCables As Boolean = True) As Long
    Dim ws As Worksheet, f As Long, n As Long, k As Long
    Set ws = Hoja(HOJA_RUTAS)
    f = FilaRuta(id)
    If f = 0 Then Exit Function
    If conCables Then
        n = PuntosCables(CStr(ws.Cells(f, 2).Value), xs, ys)
        If n >= 2 Then PuntosRuta = n: Exit Function
    End If
    n = CLng(ws.Cells(f, 3).Value)
    If n < 2 Then Exit Function
    ReDim xs(0 To n - 1): ReDim ys(0 To n - 1)
    For k = 0 To n - 1
        xs(k) = ws.Cells(f, 4 + 2 * k).Value
        ys(k) = ws.Cells(f, 5 + 2 * k).Value
    Next k
    AjustarAlCable CStr(ws.Cells(f, 2).Value), xs, ys, n
    PuntosRuta = n
End Function

' Pruebas (EF-10): los puntos que recorre el dato en una ruta, "x y;x y;...",
' con punto decimal (Str$ no depende del idioma de Windows); "" si la ruta no
' existe. Con respaldo = True, los del camino de respaldo (AjustarAlCable).
Public Function Test_ViajePuntos(ByVal id As String, Optional ByVal respaldo As Boolean = False) As String
    Dim xs() As Double, ys() As Double, n As Long, k As Long, s As String
    n = PuntosRuta(id, xs, ys, Not respaldo)
    For k = 0 To n - 1
        s = s & IIf(k > 0, ";", "") & Trim$(Str$(Round(xs(k), 2))) & " " & Trim$(Str$(Round(ys(k), 2)))
    Next k
    Test_ViajePuntos = s
End Function

' Pruebas (EF-10): AjustarAlCable con cualquier lista de aristas sobre un
' tramo fijo de (10, 20) a (30, 20): "OK x0 y0;x1 y1", o "ERR ..." si falla
Public Function Test_AjustarAristas(ByVal aristas As String) As String
    Dim xs(0 To 1) As Double, ys(0 To 1) As Double
    On Error GoTo fallo
    xs(0) = 10: ys(0) = 20: xs(1) = 30: ys(1) = 20
    AjustarAlCable aristas, xs, ys, 2
    Test_AjustarAristas = "OK " & Trim$(Str$(xs(0))) & " " & Trim$(Str$(ys(0))) & ";" & Trim$(Str$(xs(1))) & " " & Trim$(Str$(ys(1)))
    Exit Function
fallo:
    Test_AjustarAristas = "ERR " & Err.Description
End Function

' Mueve DATO_VIAJERO por la polilinea de la ruta a velocidad constante
Public Sub Viajar(ByVal id As String, ByVal texto As String)
    Dim n As Long, k As Long
    Dim xs() As Double, ys() As Double, seg() As Double, total As Double
    Dim v As Shape, dur As Double, t0 As Double, u As Double, d As Double, acum As Double, q As Double

    ' sin valor no hay nada que mostrar: se ilumina la ruta y ya
    If Len(texto) = 0 Then Exit Sub

    n = PuntosRuta(id, xs, ys)
    If n < 2 Then Exit Sub
    ReDim seg(0 To n - 2)
    For k = 0 To n - 2
        seg(k) = Sqr((xs(k + 1) - xs(k)) ^ 2 + (ys(k + 1) - ys(k)) ^ 2)
        total = total + seg(k)
    Next k
    If total <= 0 Then Exit Sub

    Set v = Forma("DATO_VIAJERO")
    If v Is Nothing Then Exit Sub
    v.TextFrame2.TextRange.Text = texto
    v.Visible = msoTrue
    v.ZOrder msoBringToFront

    dur = total / VEL_MAX
    If dur < T_MIN_TRAMO Then dur = T_MIN_TRAMO
    dur = dur / Factor()

    t0 = Timer
    Do
        u = (Timer - t0) / dur
        If u > 1 Or u < 0 Then u = 1
        d = u * total: acum = 0
        For k = 0 To n - 2
            If acum + seg(k) >= d Or k = n - 2 Then
                If seg(k) > 0 Then q = (d - acum) / seg(k) Else q = 0
                If q > 1 Then q = 1
                v.Left = xs(k) + (xs(k + 1) - xs(k)) * q - v.Width / 2
                v.Top = ys(k) + (ys(k + 1) - ys(k)) * q - v.Height / 2
                Exit For
            End If
            acum = acum + seg(k)
        Next k
        DoEvents
    Loop While u < 1
    v.Visible = msoFalse
End Sub

' =====================================================================
'  CHIPS Y DESTELLOS
' =====================================================================
Public Sub Destello(ByVal nombreChip As String)
    Dim s As Shape
    If Not Animando() Then Exit Sub
    Set s = Forma(nombreChip)
    If s Is Nothing Then Exit Sub
    s.Fill.ForeColor.RGB = COL_FLASH
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
    Pausa 0.12
    s.Fill.ForeColor.RGB = COL_CHIP
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
End Sub

' Nombre del chip que muestra un registro
Public Function ChipDe(ByVal reg As String) As String
    Select Case UCase$(reg)
        Case "IROP", "IRARG": ChipDe = "VAL_IR"
        Case "ALU": ChipDe = "VAL_COP"
        Case Else: ChipDe = "VAL_" & UCase$(reg)
    End Select
End Function

' =====================================================================
'  PANELES
' =====================================================================
Public Sub FaseMostrar(ByVal fase As String)
    Dim nombres As Variant, colores As Variant, k As Long, s As Shape
    nombres = Array("FETCH", "DECODE", "EXECUTE", "STORE")
    colores = Array(RGB(91, 155, 213), RGB(255, 192, 0), RGB(142, 124, 195), RGB(112, 173, 71))   ' colores de la diapositiva "Ciclos maquina"
    For k = 0 To 3
        Set s = Forma("FASE_" & nombres(k))
        If Not s Is Nothing Then
            If nombres(k) = fase Then
                s.Fill.ForeColor.RGB = colores(k)
                s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            Else
                s.Fill.ForeColor.RGB = RGB(231, 230, 230)
                s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(127, 127, 127)
            End If
        End If
    Next k
    FijarTexto "SEC_TXT", fase
End Sub

' Rellena la lista del microprograma con el contenido de _Micro
Public Sub MicroListaMostrar()
    Dim ws As Worksheet, i As Long, n As Long, s As Shape
    Set ws = Hoja(HOJA_MICRO)
    n = CpuNum(R_NMICRO)
    For i = 1 To N_FILAS_MICRO
        Set s = Forma("MICROP_" & Format$(i, "00"))
        If Not s Is Nothing Then
            If i <= n Then
                s.Visible = msoTrue
                s.TextFrame2.TextRange.Text = ws.Cells(i + 1, 2).Value & "   " & ws.Cells(i + 1, 3).Value
            Else
                s.TextFrame2.TextRange.Text = ""
                s.Visible = msoFalse
            End If
        End If
    Next i
End Sub

Public Sub MicroListaResaltar(ByVal actual As Long)
    Dim i As Long, s As Shape
    For i = 1 To N_FILAS_MICRO
        Set s = Forma("MICROP_" & Format$(i, "00"))
        If Not s Is Nothing Then
            If i = actual Then
                s.Fill.ForeColor.RGB = COL_ON
                s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            ElseIf i < actual Then
                s.Fill.ForeColor.RGB = RGB(242, 242, 242)
                s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(128, 128, 128)
            Else
                s.Fill.ForeColor.RGB = RGB(255, 255, 255)
                s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
            End If
        End If
    Next i
End Sub

Public Sub MicroTitulo(ByVal texto As String)
    FijarTexto "LBL_MICROPROG", texto
End Sub

Public Sub DecodMostrar(ByVal op As Long)
    Dim i As TInstr
    If IsaExiste(op) Then
        i = IsaInfo(op)
        FijarTexto "DECOD_TXT", "Opcode " & HexH(op) & " -> " & IsaFormato(op) & " | " & _
                   i.Bytes & IIf(i.Bytes = 1, " byte", " bytes") & " | modo " & IsaModo(op) & _
                   IIf(Len(i.Flags) > 0, " | flags: " & Replace(Replace(Replace(Replace(i.Flags, "Z", "ZF "), "C", "CF "), "S", "SF "), "O", "OF "), "")
        FijarTexto "VAL_DEC", IsaFormato(op)
        ChipAlu IIf(i.Grupo = "ALU" Or i.Grupo = "CMP" Or i.Grupo = "UNARIA", IsaSimbolo(op), "")
    ElseIf Len(IsaReservado(op)) > 0 Then
        FijarTexto "DECOD_TXT", "Opcode " & HexH(op) & " -> " & IsaReservado(op) & T(": reservado, a~un sin implementar")
        FijarTexto "VAL_DEC", "??"
    Else
        FijarTexto "DECOD_TXT", "Opcode " & HexH(op) & T(" no pertenece a la ISA: instrucci~on inv~alida")
        FijarTexto "VAL_DEC", "??"
    End If
End Sub

Public Sub DecodLimpiar()
    FijarTexto "DECOD_TXT", T("Esperando una instrucci~on en el IR.")
    FijarTexto "VAL_DEC", "-"
    ChipAlu ""
End Sub

' Chip de la ALU: muestra la operacion; gris cuando la instruccion no la usa
Public Sub ChipAlu(ByVal simbolo As String)
    Dim s As Shape
    Set s = Forma("VAL_COP")
    If s Is Nothing Then Exit Sub
    s.TextFrame2.TextRange.Text = simbolo
    If Len(simbolo) = 0 Then
        s.Fill.ForeColor.RGB = RGB(217, 217, 217)
        s.Line.ForeColor.RGB = RGB(166, 166, 166)
    Else
        s.Fill.ForeColor.RGB = COL_CHIP
        s.Line.ForeColor.RGB = RGB(18, 38, 63)
    End If
End Sub

' =====================================================================
'  SENALES DEL SEQUENCER A LA ALU
'  Operation (que operacion hace la ALU) y los dos selectores de operando.
'  Solo estan activas en la micro-operacion que usa la ALU.
' =====================================================================
Public Sub AluOperacion(ByVal op As String)
    Dim s As Shape
    Set s = Forma("VAL_ALUOP")
    If s Is Nothing Then Exit Sub
    If Len(op) = 0 Then
        s.TextFrame2.TextRange.Text = ChrW(8211)
        s.Fill.ForeColor.RGB = RGB(217, 217, 217)
        s.Line.ForeColor.RGB = RGB(166, 166, 166)
    Else
        s.TextFrame2.TextRange.Text = op
        s.Fill.ForeColor.RGB = COL_CHIP
        s.Line.ForeColor.RGB = COL_ON
    End If
End Sub

' Selector "A" (Operand 1) o "B" (Operand 2): muestra la entrada elegida
Public Sub MuxElegir(ByVal cual As String, ByVal entrada As String)
    Dim s As Shape
    FijarTexto "TXT_MUX" & cual, entrada
    Set s = Forma("CAJA_MUX" & cual)
    If s Is Nothing Then Exit Sub
    s.Line.ForeColor.RGB = COL_ON
    s.Line.Weight = 2
    s.Fill.ForeColor.RGB = RGB(252, 228, 214)
End Sub

Public Sub AluSenalesReposo()
    Dim k As Variant, s As Shape
    For Each k In Array("A", "B")
        FijarTexto "TXT_MUX" & k, IIf(k = "A", "Op 1", "Op 2")
        Set s = Forma("CAJA_MUX" & k)
        If Not s Is Nothing Then
            s.Line.ForeColor.RGB = RGB(0, 0, 0)
            s.Line.Weight = 1
            s.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End If
    Next k
    AluOperacion ""
End Sub

Public Sub Narrar(ByVal texto As String)
    FijarTexto "NARRA_TXT", texto
End Sub

Public Sub RelojMostrar()
    If CpuNum(R_HALT) = 1 Then
        FijarTexto "VAL_RELOJ", "HLT"
    Else
        FijarTexto "VAL_RELOJ", "T " & CpuNum(R_CICLOS)
    End If
    FijarTexto "LBL_CONTADOR", T("Instrucciones: ") & CpuNum(R_INSTR) & "    Ciclos T: " & CpuNum(R_CICLOS)
    BusRelojPintar                     ' CLK en el bus de control (EF-11)
End Sub

' El resaltado de la linea en ejecucion vive ahora en ModEditor, junto al
' coloreado de sintaxis (tocar la negrita aqui lo destruiria).
