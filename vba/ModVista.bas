Attribute VB_Name = "ModVista"
Option Explicit

' =====================================================================
'  ModVista - navegacion por el mapa del sistema (T43).
'
'  La hoja Simulador es un mapa grande y plano: nada queda fijo, y se
'  recorre desplazando y con el zoom de siempre, o bien:
'    - con los botones de vista, que ajustan zoom y desplazamiento a un
'      rango VISTA_* (nombres ocultos que crea el generador);
'    - con "Seguir la accion": si la ruta que se ilumina queda fuera de
'      la vista, el mapa se desplaza para centrarla, sin cambiar el zoom.
' =====================================================================

Private Const ZOOM_MIN As Double = 25
' el de Excel: la vista Memoria (solo la matriz, T49) se acerca todo lo que
' quepa en la ventana; las demas vistas son mayores que ella y quedan por
' debajo del 100 %
Private Const ZOOM_MAX As Double = 400
Private Const HOLGURA As Double = 0.97      ' margen para barras y bordes

Public Sub Btn_VistaTodo()
    VistaIr "VISTA_TODO"
End Sub

Public Sub Btn_VistaCPU()
    VistaIr "VISTA_CPU"
End Sub

Public Sub Btn_VistaMemoria()
    VistaIr "VISTA_MEMORIA"
End Sub

Public Sub Btn_VistaDisco()
    VistaIr "VISTA_DISCO"
End Sub

Public Sub Btn_VistaES()
    VistaIr "VISTA_ES"
End Sub

' Elige el zoom con el que el rango cabe en la ventana y lo lleva a la
' esquina superior izquierda. Si hubiera paneles inmovilizados, descuenta
' su tamano.
Public Sub VistaIr(ByVal nombreRango As String)
    Dim ws As Worksheet, r As Range, ev As Boolean
    Dim anchoFijo As Double, altoFijo As Double, z As Double, zh As Double
    ev = Application.EnableEvents
    On Error GoTo fin
    Set ws = Sim()
    Set r = ws.Range(nombreRango)
    Application.EnableEvents = False
    If Not ActiveSheet Is ws Then ws.Activate
    With ActiveWindow
        If .SplitColumn > 0 Then anchoFijo = ws.Range(ws.Cells(1, 1), ws.Cells(1, .SplitColumn)).Width
        If .SplitRow > 0 Then altoFijo = ws.Range(ws.Cells(1, 1), ws.Cells(.SplitRow, 1)).Height
        ' UsableWidth/UsableHeight miden la ventana en puntos de pantalla,
        ' sin depender del zoom: al 100 % un punto de la hoja ocupa uno
        z = 100 * HOLGURA * .UsableWidth / (r.Width + anchoFijo)
        zh = 100 * HOLGURA * .UsableHeight / (r.Height + altoFijo)
        If zh < z Then z = zh
        If z > ZOOM_MAX Then z = ZOOM_MAX
        If z < ZOOM_MIN Then z = ZOOM_MIN
        .Zoom = Int(z)
        .ScrollRow = r.Row
        .ScrollColumn = r.Column
    End With
fin:
    Application.EnableEvents = ev
End Sub

Public Function VistaSiguiendo() As Boolean
    On Error Resume Next
    VistaSiguiendo = (Sim().Shapes("CTL_SEGUIR").ControlFormat.Value = xlOn)
End Function

' Si la ruta que se ilumina queda fuera de la vista, desplaza el mapa para
' centrarla. Nunca interrumpe la simulacion: ante cualquier error, no hace nada.
Public Sub VistaSeguirRuta(ByVal id As String)
    Dim rt As Worksheet, sh As Worksheet, f As Variant, n As Long, k As Long
    Dim x As Double, y As Double, x0 As Double, y0 As Double, x1 As Double, y1 As Double
    On Error GoTo fin
    If Not VistaSiguiendo() Then Exit Sub
    Set sh = Sim()
    If Not ActiveSheet Is sh Then Exit Sub
    Set rt = Hoja(HOJA_RUTAS)
    f = Application.Match(id, rt.Range("A:A"), 0)
    If IsError(f) Then Exit Sub
    n = CLng(rt.Cells(f, 3).Value)
    If n < 1 Then Exit Sub
    x0 = rt.Cells(f, 4).Value: x1 = x0
    y0 = rt.Cells(f, 5).Value: y1 = y0
    For k = 1 To n - 1
        x = rt.Cells(f, 4 + 2 * k).Value
        y = rt.Cells(f, 5 + 2 * k).Value
        If x < x0 Then x0 = x
        If x > x1 Then x1 = x
        If y < y0 Then y0 = y
        If y > y1 Then y1 = y
    Next k
    VistaCentrar sh, x0, y0, x1, y1
fin:
End Sub

' Lo mismo para unas celdas del mapa: la cola o el swap por donde pasa la
' tecla que sigue ModRecorrido (T55)
Public Sub VistaSeguirRango(ByVal r As Range)
    On Error GoTo fin
    If Not VistaSiguiendo() Then Exit Sub
    If Not ActiveSheet Is Sim() Then Exit Sub
    VistaCentrar Sim(), r.Left, r.Top, r.Left + r.Width, r.Top + r.Height
fin:
End Sub

' Desplaza el mapa para centrar el rectangulo (en puntos de la hoja) si no
' esta ya entero a la vista; el zoom no cambia
Private Sub VistaCentrar(ByVal sh As Worksheet, ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double)
    Dim vr As Range
    With ActiveWindow
        Set vr = .Panes(.Panes.Count).VisibleRange
        If x0 >= vr.Left And x1 <= vr.Left + vr.Width And y0 >= vr.Top And y1 <= vr.Top + vr.Height Then Exit Sub
        .ScrollColumn = ColumnaEn(sh, (x0 + x1) / 2 - vr.Width / 2, .SplitColumn + 1)
        .ScrollRow = FilaEn(sh, (y0 + y1) / 2 - vr.Height / 2, .SplitRow + 1)
    End With
End Sub

' Columna de la hoja que contiene la coordenada x, sin bajar de la primera
' del area desplazable
Private Function ColumnaEn(ByVal ws As Worksheet, ByVal x As Double, ByVal primera As Long) As Long
    Dim c As Long
    c = primera
    Do While c < ws.Columns.Count And ws.Columns(c).Left + ws.Columns(c).Width <= x
        c = c + 1
    Loop
    ColumnaEn = c
End Function

' Fila de la hoja que contiene la coordenada y, sin subir de la primera
' del area desplazable
Private Function FilaEn(ByVal ws As Worksheet, ByVal y As Double, ByVal primera As Long) As Long
    Dim r As Long
    r = primera
    Do While r < ws.Rows.Count And ws.Rows(r).Top + ws.Rows(r).Height <= y
        r = r + 1
    Loop
    FilaEn = r
End Function
