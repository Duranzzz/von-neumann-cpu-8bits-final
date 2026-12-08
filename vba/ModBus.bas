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
'    BUSX_CTL   bus de control: MEM_R, MEM_W, IO_R, IO_W, CLK y RST
'  Carril discontinuo = libre; continuo y mas grueso = en uso. Al final
'  de cada bus, la etiqueta TAG_BUSX_* muestra el valor que lleva.
'  Sobre el carril de control, un indicador por linea (EF-11): RD (MEM_R),
'  WR (MEM_W), IOR e IOW (la E/S habilitada), CLK y RST, en morado con un 1
'  si estan activas y en gris con un 0 en reposo. CLK es el nivel del reloj:
'  la paridad de los ciclos T, asi que cambia en cada micro-operacion y se
'  queda quieto en reposo. RST se activa mientras dura un RESET o un encendido
'  o apagado (ModInterfaz llama a BusResetLinea). Ninguna de las dos es un bit
'  de la micro-palabra: las genera el reloj y la logica de reinicio, no el
'  Sequencer.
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
'
'  Buffers tri-estado (T13): cada componente enganchado a un bus tiene un
'  indicador TRI_<componente> en el mapa: su valor en naranja si su buffer
'  esta habilitado (Enable = 1, pone el valor en el bus), "Ld" en verde si
'  carga lo que lleva el bus (Load = 1; su salida sigue en alta
'  impedancia) y "Z" en gris si esta desconectado. Un bus activo tiene un
'  solo emisor; uno en reposo, ninguno, y todos sus componentes en Z.
'    INT   bus interno de datos: PC, IR, AX, BX, CX, DX y MDR emiten y
'          cargan; la ALU solo emite; TMP1 y TMP2 (REN1, REN2) solo cargan
'    DIRI  camino interno de direcciones: PC (PCA), IR (IRA) o, con [BX]
'          (EF-22), BX (BXA) -> MAR
'    VA    direccion virtual: MAR (MARX) -> MMU (MMU_VA)
'    PA    direcciones: la MMU (MMU_PA) -> cache (CACHE_A) y RAM (RAM_A);
'          en un ciclo de E/S el puerto sale del MAR (MARX)
'    DAT   datos. Lectura: emite quien atiende el acceso segun CacheFuente
'          (L1I, L1D o L2 -> CACHE_D; RAM o E/S -> RAM_D) o el teclado con
'          IO_R (KBD_D), y carga el MDR (MDRX). Escritura: emite el MDR y
'          cargan la RAM y la cache si tiene la linea, o el LCD con IO_W
'    CTL   control: la Unidad de Control (CU) pone MEM_R, MEM_W, IO_R o IO_W
'  El observador se alimenta solo: Transferir (ModAnimacion) avisa de cada
'  XFER (TriRuta), y BusCiclo y BusDato de cada ciclo del bus externo.
'  BusReposo, al empezar cada micro-operacion, deja todo en Z.
'  Para T14 y T15: TriEmisor, TriCarga, TriEstado(bus), TriComp(quien),
'  TriEmisores(bus) y TriColisiones (emisores de mas en la micro-operacion).
' =====================================================================

Private Const COL_TAG_ON As Long = 6240798     ' 1E3A5F azul marino, como los chips de valor
Private Const COL_TAG_OFF As Long = 15921906   ' F2F2F2
Private Const COL_TXT_OFF As Long = 8355711    ' 7F7F7F
Private Const COL_TRI_EN As Long = 3243501     ' ED7D31 naranja: Enable = 1
Private Const COL_TRI_LD As Long = 3506772     ' 548235 verde: Load = 1
Private Const COL_TRI_MAL As Long = 192        ' C00000: dos emisores en un bus

' componentes con indicador TRI_<nombre> en el mapa
Private Const TRI_COMPONENTES As String = "PC IR ALU AX BX CX DX MDR REN1 REN2 PCA IRA BXA MAR " & _
    "MARX MDRX CU MMU_VA MMU_PA RAM_A RAM_D CACHE_A CACHE_D KBD_D LCD_D"
Private Const TRI_BUSES As String = "INT DIRI VA PA DAT CTL"

' Ciclo en curso. mPintado es False al reiniciarse el proyecto VBA: el
' siguiente BusReposo repinta todo, por si el dibujo quedo a medias.
Private mPintado As Boolean
Private mLinea As String        ' "" en reposo; MEM_R, MEM_W, IO_R o IO_W
Private mVa As Long             ' direccion virtual (-1 si no pasa por la MMU)
Private mPa As Long             ' valor del bus de direcciones
Private mDato As Long           ' valor del bus de datos (-1 = aun sin dato)

' Tri-estado: componente -> "E bus valor" (Enable) o "L bus" (Load); los que
' no estan aqui estan en Z. mTriPintado es False tras reiniciarse el
' proyecto VBA: el siguiente TriReposo repinta todos los indicadores.
Private mTri As Object
Private mTriPintado As Boolean
Private mTriColisiones As Long

' Lineas del bus de control (EF-11): los indicadores CTL_<linea>, en este
' orden. mLineasPintadas es lo que muestran, un 0 o un 1 por linea ("" tras
' reiniciarse el proyecto VBA: entonces se repintan todos); mRstPulsos cuenta
' las veces que se activo RST, para las pruebas.
Private Const CTL_LINEAS As String = "RD WR IOR IOW CLK RST"
Private Const COL_LINEA_ON As Long = 11035003   ' 7B61A8 morado, como las lineas del panel Control word
Private mRst As Boolean
Private mRstPulsos As Long
Private mLineasPintadas As String

' =====================================================================
'  CICLO DE BUS
' =====================================================================
' Todo el bus externo libre: carriles discontinuos y etiquetas en gris
Public Sub BusReposo()
    TriReposo                          ' buffers tri-estado: todos en Z (T13)
    If mPintado And Len(mLinea) = 0 Then Exit Sub
    mLinea = "": mVa = -1: mPa = -1: mDato = -1
    BusPintar
End Sub

' Abre un ciclo: la direccion en el bus de direcciones (y, si va >= 0, la
' direccion virtual entre el MAR y la MMU) y la linea de control activa
Public Sub BusCiclo(ByVal linea As String, ByVal pa As Long, Optional ByVal va As Long = -1)
    mLinea = linea: mPa = pa: mVa = va: mDato = -1
    BusPintar
    TriCiclo
End Sub

' El dato del ciclo abierto: hacia la CPU con *_R, desde ella con *_W
Public Sub BusDato(ByVal v As Long)
    If Len(mLinea) = 0 Then Exit Sub
    mDato = v
    BusPintar
    TriDato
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
    LineasCtlPintar
    mPintado = True
End Sub

' =====================================================================
'  LINEAS DEL BUS DE CONTROL (EF-11)
' =====================================================================
' El reloj dio un pulso (o se reinicio): RelojMostrar lo llama en cada
' micro-operacion y en VistaInicial. Solo repinta lo que cambio.
Public Sub BusRelojPintar()
    LineasCtlPintar
End Sub

' RST activa (True) mientras dura un RESET o un encendido o apagado; se
' suelta (False) al terminar
Public Sub BusResetLinea(ByVal activa As Boolean)
    If activa And Not mRst Then mRstPulsos = mRstPulsos + 1
    mRst = activa
    LineasCtlPintar
End Sub

' Un 0 o un 1 por linea, en el orden de CTL_LINEAS: RD WR IOR IOW CLK RST
Private Function LineasCtlNivel() As String
    LineasCtlNivel = Abs(mLinea = "MEM_R") & Abs(mLinea = "MEM_W") & Abs(mLinea = "IO_R") & _
                     Abs(mLinea = "IO_W") & (CpuNum(R_CICLOS) Mod 2) & Abs(mRst)
End Function

Private Sub LineasCtlPintar()
    Dim ahora As String, lineas As Variant, k As Long
    ahora = LineasCtlNivel()
    If ahora = mLineasPintadas Then Exit Sub
    lineas = Split(CTL_LINEAS, " ")
    For k = 0 To UBound(lineas)
        If Len(mLineasPintadas) <> Len(ahora) Or Mid$(mLineasPintadas, k + 1, 1) <> Mid$(ahora, k + 1, 1) Then
            PintarLinea CStr(lineas(k)), Mid$(ahora, k + 1, 1) = "1"
        End If
    Next k
    mLineasPintadas = ahora
End Sub

Private Sub PintarLinea(ByVal linea As String, ByVal activa As Boolean)
    Dim s As Shape
    Set s = Forma("CTL_" & linea)
    If s Is Nothing Then Exit Sub
    s.TextFrame2.TextRange.Text = linea & IIf(activa, " 1", " 0")
    s.Fill.ForeColor.RGB = IIf(activa, COL_LINEA_ON, COL_TAG_OFF)
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = IIf(activa, vbWhite, COL_TXT_OFF)
End Sub

' Pruebas (EF-11): lo que muestran los indicadores, leido de las formas
' ("RD 1+ | WR 0 | IOR 0 | IOW 0 | CLK 1+ | RST 0": + = relleno encendido),
' y cuantas veces se activo RST desde que se abrio el proyecto VBA
Public Function Test_BusLineas() As String
    Dim lineas As Variant, k As Long, s As Shape, r As String
    lineas = Split(CTL_LINEAS, " ")
    For k = 0 To UBound(lineas)
        If k > 0 Then r = r & " | "
        Set s = Forma("CTL_" & lineas(k))
        If s Is Nothing Then
            r = r & lineas(k) & " ?"
        Else
            r = r & s.TextFrame2.TextRange.Text & IIf(s.Fill.ForeColor.RGB = COL_LINEA_ON, "+", "")
        End If
    Next k
    Test_BusLineas = r & " || RST " & mRstPulsos
End Function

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
'  BUFFERS TRI-ESTADO (T13)
' =====================================================================
' quien pone el dato en el bus (Enable = 1). Otro emisor en el mismo bus y la
' misma micro-operacion cuenta como colision y los dos se pintan en rojo
Public Sub TriEmisor(ByVal bus As String, ByVal quien As String, ByVal dato As String)
    Dim k As Variant, otros As Long
    TriIniciar
    For Each k In mTri.Keys
        If k <> quien And TriPapel(CStr(k), bus) = "E" Then otros = otros + 1
    Next k
    mTri(quien) = "E " & bus & " " & dato
    If otros > 0 Then
        mTriColisiones = mTriColisiones + 1
        For Each k In mTri.Keys
            If TriPapel(CStr(k), bus) = "E" Then TriPintar CStr(k)
        Next k
    Else
        TriPintar quien
    End If
End Sub

' quien carga lo que lleva el bus (Load = 1); su salida sigue en Z
Public Sub TriCarga(ByVal bus As String, ByVal quien As String)
    TriIniciar
    mTri(quien) = "L " & bus
    TriPintar quien
End Sub

' Todos los buffers en alta impedancia y ninguna carga
Public Sub TriReposo()
    Dim k As Variant
    TriIniciar
    If mTriPintado And mTri.Count = 0 Then mTriColisiones = 0: Exit Sub
    If mTriPintado Then
        For Each k In mTri.Keys
            mTri.Remove k
            TriPintar CStr(k)
        Next k
    Else
        mTri.RemoveAll
        For Each k In Split(TRI_COMPONENTES, " ")
            TriPintar CStr(k)
        Next k
    End If
    mTriColisiones = 0
    mTriPintado = True
End Sub

' Una transferencia por el bus interno (Transferir): "AX>REN1", "PC>MAR"...
' Las demas rutas (ALU, Decoder, flags, memoria) no son buses tri-estado o
' las cubren BusCiclo y BusDato
Public Sub TriRuta(ByVal id As String, ByVal texto As String)
    Dim p As Long, src As String, dst As String, v As String
    p = InStr(id, ">")
    If p = 0 Then Exit Sub
    src = Left$(id, p - 1): dst = Mid$(id, p + 1)
    v = Replace(texto, "h", "")
    If dst = "MAR" And (src = "PC" Or src = "IR" Or src = "BX") Then
        TriEmisor "DIRI", src & "A", v
        TriCarga "DIRI", "MAR"
    ElseIf EnBusInterno(src, True) And EnBusInterno(dst, False) Then
        TriEmisor "INT", src, v
        TriCarga "INT", dst
    End If
End Sub

' "MDR 3A > IR", "MMU_PA 80 > CACHE_A+RAM_A", "CU MEM_R" (sin cargas) o
' "Z" si el bus esta en reposo; con colision, "AX 05 + BX 03 > ..."
Public Function TriEstado(ByVal bus As String) As String
    Dim k As Variant, em As String, ld As String
    TriIniciar
    For Each k In mTri.Keys
        Select Case TriPapel(CStr(k), bus)
            Case "E": em = em & IIf(Len(em) > 0, " + ", "") & k & " " & Mid$(mTri(k), Len(bus) + 4)
            Case "L": ld = ld & IIf(Len(ld) > 0, "+", "") & k
        End Select
    Next k
    If Len(em) = 0 And Len(ld) = 0 Then TriEstado = "Z": Exit Function
    If Len(em) = 0 Then em = "(sin emisor)"
    TriEstado = em & IIf(Len(ld) > 0, " > " & ld, "")
End Function

' "En 3A", "Ld" o "Z"
Public Function TriComp(ByVal quien As String) As String
    TriIniciar
    If Not mTri.Exists(quien) Then TriComp = "Z": Exit Function
    If Left$(mTri(quien), 1) = "L" Then TriComp = "Ld" Else TriComp = "En " & Mid$(mTri(quien), InStr(3, mTri(quien), " ") + 1)
End Function

Public Function TriEmisores(ByVal bus As String) As Long
    Dim k As Variant
    TriIniciar
    For Each k In mTri.Keys
        If TriPapel(CStr(k), bus) = "E" Then TriEmisores = TriEmisores + 1
    Next k
End Function

Public Function TriColisiones() As Long
    TriColisiones = mTriColisiones
End Function

' Direccion y control de un ciclo del bus externo (BusCiclo)
Private Sub TriCiclo()
    TriEmisor "CTL", "CU", mLinea
    If mVa >= 0 Then
        TriEmisor "VA", "MARX", Hex3(mVa)
        TriCarga "VA", "MMU_VA"
        TriEmisor "PA", "MMU_PA", Hex2(mPa)
    Else
        TriEmisor "PA", "MARX", Hex2(mPa)          ' E/S: el puerto, sin MMU
    End If
    If Left$(mLinea, 3) = "MEM" Then
        If mPa < &HE0 Then TriCarga "PA", "CACHE_A"
        ' la RAM recibe la direccion si escribe (write-through), si la cache
        ' fallo o si es el marco 7, que no pasa por la cache
        If mLinea = "MEM_W" Or mPa >= &HE0 Or CacheFuente() = "RAM" Then TriCarga "PA", "RAM_A"
    End If
End Sub

' El dato del ciclo (BusDato): quien lo pone en el bus y quien lo carga
Private Sub TriDato()
    Dim v As String, f As String
    v = Hex2(mDato)
    Select Case mLinea
        Case "MEM_R"
            f = CacheFuente()
            If f = "L1I" Or f = "L1D" Or f = "L2" Then TriEmisor "DAT", "CACHE_D", v Else TriEmisor "DAT", "RAM_D", v
            TriCarga "DAT", "MDRX"
        Case "MEM_W"
            TriEmisor "DAT", "MDRX", v
            TriCarga "DAT", "RAM_D"
            If CacheTieneLinea(mPa) Then TriCarga "DAT", "CACHE_D"
        Case "IO_R"
            TriEmisor "DAT", "KBD_D", v                ' En_KBD: la cabeza de la cola
            TriCarga "DAT", "MDRX"
        Case "IO_W"
            TriEmisor "DAT", "MDRX", v
            TriCarga "DAT", "LCD_D"                    ' Ld_LCD: el latch del LCD
    End Select
End Sub

' Alguna cache tiene la linea de pa: una escritura la actualiza (write-through)
Private Function CacheTieneLinea(ByVal pa As Long) As Boolean
    Dim k As Long
    If pa >= &HE0 Then Exit Function
    If CacheValida("L1I", 0) Then CacheTieneLinea = (CacheEtiqueta("L1I", 0) = pa \ 8)
    If CacheValida("L1D", 0) Then CacheTieneLinea = CacheTieneLinea Or (CacheEtiqueta("L1D", 0) = pa \ 8)
    For k = 0 To 3
        If CacheValida("L2", k) Then CacheTieneLinea = CacheTieneLinea Or (CacheEtiqueta("L2", k) = pa \ 8)
    Next k
End Function

Private Function EnBusInterno(ByVal quien As String, ByVal emite As Boolean) As Boolean
    Select Case quien
        Case "PC", "IR", "AX", "BX", "CX", "DX", "MDR": EnBusInterno = True
        Case "ALU": EnBusInterno = emite
        Case "REN1", "REN2": EnBusInterno = Not emite
    End Select
End Function

' "E", "L" o "" segun el papel de quien en el bus
Private Function TriPapel(ByVal quien As String, ByVal bus As String) As String
    Dim e As String
    e = mTri(quien)
    If Mid$(e, 3, Len(bus) + 1) = bus & " " Or Mid$(e, 3) = bus Then TriPapel = Left$(e, 1)
End Function

Private Sub TriIniciar()
    If mTri Is Nothing Then
        Set mTri = CreateObject("Scripting.Dictionary")
        mTriPintado = False
    End If
End Sub

' Pinta el indicador TRI_<quien>: el valor en naranja (rojo si su bus tiene
' dos emisores), "Ld" en verde o "Z" en gris
Private Sub TriPintar(ByVal quien As String)
    Dim s As Shape, e As String, bus As String, fondo As Long, letra As Long, texto As String
    Set s = Forma("TRI_" & quien)
    If s Is Nothing Then Exit Sub
    If mTri.Exists(quien) Then e = mTri(quien)
    Select Case Left$(e, 1)
        Case "E"
            bus = Split(e, " ")(1)
            texto = Mid$(e, Len(bus) + 4)
            fondo = IIf(TriEmisores(bus) > 1, COL_TRI_MAL, COL_TRI_EN): letra = vbWhite
        Case "L"
            texto = "Ld": fondo = COL_TRI_LD: letra = vbWhite
        Case Else
            texto = "Z": fondo = COL_TAG_OFF: letra = COL_TXT_OFF
    End Select
    s.TextFrame2.TextRange.Text = texto
    s.Fill.ForeColor.RGB = fondo
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = letra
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

' Ejecuta hasta n micro-operaciones y devuelve, de cada una, su codigo y los
' buses tri-estado activos al terminarla ("--" si ninguno):
'   "F1 DIRI: PCA 00 > MAR | F2 VA: MARX 000 > MMU_VA; PA: ...; CTL: CU MEM_R | ..."
Public Function Test_TriPasos(ByVal n As Long) As String
    Dim k As Long, s As String, res As String
    For k = 1 To n
        res = Test_Correr(1)
        If Left$(res, 3) = "ERR" Then Test_TriPasos = s & " | " & res: Exit Function
        If InStr(res, "micro=0") > 0 Then Exit For
        If Len(s) > 0 Then s = s & " | "
        s = s & Hoja(HOJA_MICRO).Cells(CpuNum(R_MICRO), 2).Value & " " & TriResumen()
    Next k
    Test_TriPasos = s
End Function

' Ejecuta hasta n micro-operaciones (o hasta HLT) y comprueba en cada una la
' regla del bus: un bus con cargas o con emisor tiene exactamente un emisor.
' "OK 120 pasos, 85 con algun bus activo" o el primer paso que la incumple
Public Function Test_TriRevisar(ByVal n As Long) As String
    Dim k As Long, res As String, b As Variant, activos As Long, pasos As Long, cod As String, conBus As Boolean
    For k = 1 To n
        res = Test_Correr(1)
        If Left$(res, 3) = "ERR" Then Test_TriRevisar = res: Exit Function
        If InStr(res, "micro=0") > 0 Then Exit For
        pasos = pasos + 1
        cod = Hoja(HOJA_MICRO).Cells(CpuNum(R_MICRO), 2).Value
        conBus = False
        For Each b In Split(TRI_BUSES, " ")
            If TriEstado(CStr(b)) <> "Z" Then
                conBus = True
                If TriEmisores(CStr(b)) <> 1 Then
                    Test_TriRevisar = "FALLA en " & cod & " (paso " & k & "): " & b & " = " & TriEstado(CStr(b))
                    Exit Function
                End If
            End If
        Next b
        If conBus Then activos = activos + 1
        If CpuNum(R_HALT) = 1 Then Exit For
    Next k
    Test_TriRevisar = "OK " & pasos & " pasos, " & activos & " con algun bus activo"
End Function

' Lo que muestran los indicadores del mapa: los que no estan en Z, con su
' texto y su estado por el color (En, Ld o X = colision), y cuantos en Z:
'   "MARX=000 En - MMU_VA=Ld - ... | Z 16"
Public Function Test_TriMapa() As String
    Dim k As Variant, sh As Shape, s As String, z As Long, marca As String
    For Each k In Split(TRI_COMPONENTES, " ")
        Set sh = Forma("TRI_" & k)
        If sh.TextFrame2.TextRange.Text = "Z" And sh.Fill.ForeColor.RGB = COL_TAG_OFF Then
            z = z + 1
        Else
            Select Case sh.Fill.ForeColor.RGB
                Case COL_TRI_EN: marca = " En"
                Case COL_TRI_LD: marca = ""
                Case COL_TRI_MAL: marca = " X"
                Case Else: marca = " ?"
            End Select
            s = s & IIf(Len(s) > 0, " " & ChrW(183) & " ", "") & k & "=" & sh.TextFrame2.TextRange.Text & marca
        End If
    Next k
    If Len(s) = 0 Then s = "ninguno"
    Test_TriMapa = s & " | Z " & z
End Function

' Buses activos en la micro-operacion: "DIRI: PCA 00 > MAR; CTL: CU MEM_R" o "--"
Private Function TriResumen() As String
    Dim b As Variant, s As String
    For Each b In Split(TRI_BUSES, " ")
        If TriEstado(CStr(b)) <> "Z" Then s = s & IIf(Len(s) > 0, "; ", "") & b & ": " & TriEstado(CStr(b))
    Next b
    If Len(s) = 0 Then s = "--"
    TriResumen = s
End Function
