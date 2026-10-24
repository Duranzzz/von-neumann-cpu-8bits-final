Attribute VB_Name = "ModBus"
Option Explicit

' =====================================================================
'  ModBus - el bus externo del sistema (T12).
'
'  Une la CPU (MAR y MDR) con la MMU, las caches, la RAM y la E/S. Son
'  los carriles BUSX_* que dibuja el generador:
'    BUSX_VA    direccion virtual, del MAR a la MMU (9 bits)
'    BUSX_DIR   bus de direcciones (direccion fisica): sale de la CPU
'    BUSX_DATR  bus de datos, lectura (hacia la CPU)
'    BUSX_DATW  bus de datos, escritura (desde la CPU)
'    BUSX_CTL   bus de control: MEM_R, MEM_W, IO_R, IO_W y CLK
'  Carril discontinuo = libre; continuo y mas grueso = en uso. Al final
'  de cada bus, la etiqueta TAG_BUSX_* muestra el valor que lleva.
'
'  Un ciclo de bus: BusCiclo pone la direccion y la linea de control, y
'  BusDato el dato, en el sentido de esa linea. Cada micro-operacion
'  empieza en reposo (ApagarRutas llama a BusReposo), asi que las internas
'  (la ALU, los XFER entre registros) dejan libre todo el bus externo.
'  El bus interno, el que une la ALU con los registros, son las rutas de
'  ModAnimacion: se encienden en naranja dentro de la CPU.
'
'  Para T13 (tri-estado), T14 (micro-palabra) y T27 (IN/OUT con IO_R e
'  IO_W): BusCiclo, BusDato, BusLinea y BusEstado.
' =====================================================================

Private Const COL_TAG_ON As Long = 6240798     ' 1E3A5F azul marino, como los chips de valor
Private Const COL_TAG_OFF As Long = 15921906   ' F2F2F2
Private Const COL_TXT_OFF As Long = 8355711    ' 7F7F7F

' Ciclo en curso. mPintado es False al reiniciarse el proyecto VBA: el
' siguiente BusReposo repinta todo, por si el dibujo quedo a medias.
Private mPintado As Boolean
Private mLinea As String        ' "" en reposo; MEM_R, MEM_W, IO_R o IO_W
Private mVa As Long             ' direccion virtual (-1 si no pasa por la MMU)
Private mPa As Long             ' valor del bus de direcciones
Private mDato As Long           ' valor del bus de datos (-1 = aun sin dato)

' =====================================================================
'  CICLO DE BUS
' =====================================================================
' Todo el bus externo libre: carriles discontinuos y etiquetas en gris
Public Sub BusReposo()
    If mPintado And Len(mLinea) = 0 Then Exit Sub
    mLinea = "": mVa = -1: mPa = -1: mDato = -1
    BusPintar
End Sub

' Abre un ciclo: la direccion en el bus de direcciones (y, si va >= 0, la
' direccion virtual entre el MAR y la MMU) y la linea de control activa
Public Sub BusCiclo(ByVal linea As String, ByVal pa As Long, Optional ByVal va As Long = -1)
    mLinea = linea: mPa = pa: mVa = va: mDato = -1
    BusPintar
End Sub

' El dato del ciclo abierto: hacia la CPU con *_R, desde ella con *_W
Public Sub BusDato(ByVal v As Long)
    If Len(mLinea) = 0 Then Exit Sub
    mDato = v
    BusPintar
End Sub

' Linea de control activa ("" en reposo)
Public Function BusLinea() As String
    BusLinea = mLinea
End Function

' "MEM_R VA 080h PA 80h R 07h"; "--" en reposo
Public Function BusEstado() As String
    Dim s As String
    If Len(mLinea) = 0 Then BusEstado = "--": Exit Function
    s = mLinea
    If mVa >= 0 Then s = s & " VA " & HexV(mVa)
    s = s & " PA " & HexH(mPa)
    If mDato >= 0 Then s = s & IIf(BusLectura(), " R ", " W ") & HexH(mDato)
    BusEstado = s
End Function

' =====================================================================
'  DIBUJO
' =====================================================================
Private Sub BusPintar()
    Dim enUso As Boolean, lee As Boolean
    enUso = (Len(mLinea) > 0)
    lee = BusLectura()
    PintarCarril "BUSX_VA", mVa >= 0
    PintarCarril "BUSX_DIR", enUso
    PintarCarril "BUSX_DATR", mDato >= 0 And lee
    PintarCarril "BUSX_DATW", mDato >= 0 And Not lee
    PintarCarril "BUSX_CTL", enUso

    If mVa >= 0 Then
        PintarTag "TAG_BUSX_VA", "VA " & HexV(mVa), True
    Else
        PintarTag "TAG_BUSX_VA", "VA ---", False
    End If
    If Not enUso Then
        PintarTag "TAG_BUSX_DIR", "PA --", False
    ElseIf Left$(mLinea, 2) = "IO" Then
        PintarTag "TAG_BUSX_DIR", "Port " & HexH(mPa), True
    Else
        PintarTag "TAG_BUSX_DIR", "PA " & HexH(mPa), True
    End If
    If mDato >= 0 Then
        PintarTag "TAG_BUSX_DAT", IIf(lee, "Read ", "Write ") & HexH(mDato), True
    Else
        PintarTag "TAG_BUSX_DAT", "D --", False
    End If
    PintarTag "TAG_BUSX_CTL", "MEM_R=" & Abs(mLinea = "MEM_R") & "  MEM_W=" & Abs(mLinea = "MEM_W") & _
              "  IO_R=" & Abs(mLinea = "IO_R") & "  IO_W=" & Abs(mLinea = "IO_W"), enUso
    mPintado = True
End Sub

Private Function BusLectura() As Boolean
    BusLectura = (Right$(mLinea, 2) = "_R")
End Function

Private Sub PintarCarril(ByVal cual As String, ByVal enUso As Boolean)
    Dim s As Shape
    Set s = Forma(cual)
    If s Is Nothing Then Exit Sub
    With s.Line
        If enUso Then
            .DashStyle = msoLineSolid: .Weight = 2.25: .Transparency = 0
        Else
            .DashStyle = msoLineDash: .Weight = 1: .Transparency = 0.25
        End If
    End With
End Sub

Private Sub PintarTag(ByVal cual As String, ByVal texto As String, ByVal enUso As Boolean)
    Dim s As Shape
    Set s = Forma(cual)
    If s Is Nothing Then Exit Sub
    s.TextFrame2.TextRange.Text = texto
    s.Fill.ForeColor.RGB = IIf(enUso, COL_TAG_ON, COL_TAG_OFF)
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = IIf(enUso, vbWhite, COL_TXT_OFF)
End Sub

' =====================================================================
'  API DE PRUEBAS
' =====================================================================
' Ejecuta hasta n micro-operaciones sin animar y devuelve, de cada una, su
' codigo y el estado del bus al terminarla:
'   "F1 -- | F2 MEM_R VA 004h PA 04h R 34h | F3 -- | ..."
Public Function Test_BusPasos(ByVal n As Long) As String
    Dim k As Long, s As String, res As String
    For k = 1 To n
        res = Test_Correr(1)
        If Left$(res, 3) = "ERR" Then Test_BusPasos = s & " | " & res: Exit Function
        If InStr(res, "micro=0") > 0 Then Exit For
        If Len(s) > 0 Then s = s & " | "
        ' la micro-operacion recien ejecutada es la R_MICRO - 1 (fila R_MICRO)
        s = s & Hoja(HOJA_MICRO).Cells(CpuNum(R_MICRO), 2).Value & " " & BusEstado()
    Next k
    Test_BusPasos = s
End Function

' Lo que muestra el mapa: las cuatro etiquetas, "(on)" si estan en azul
' marino, y los carriles continuos:
'   "VA 080h (on) | PA 80h (on) | ... | en uso: VA DIR DATR CTL"
Public Function Test_BusMapa() As String
    Dim s As String, v As Variant, sh As Shape
    For Each v In Array("TAG_BUSX_VA", "TAG_BUSX_DIR", "TAG_BUSX_DAT", "TAG_BUSX_CTL")
        Set sh = Forma(CStr(v))
        s = s & sh.TextFrame2.TextRange.Text & IIf(sh.Fill.ForeColor.RGB = COL_TAG_ON, " (on)", "") & " | "
    Next v
    s = s & "en uso:"
    For Each v In Array("VA", "DIR", "DATR", "DATW", "CTL")
        If Forma("BUSX_" & v).Line.DashStyle = msoLineSolid Then s = s & " " & v
    Next v
    Test_BusMapa = s
End Function
