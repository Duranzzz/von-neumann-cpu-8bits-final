Attribute VB_Name = "ModVirtual"
Option Explicit

' =====================================================================
'  ModVirtual - memoria virtual de 512 B guardada en el area de swap.
'
'  El espacio virtual (000h-1FFh) son 16 paginas de 32 B: VPN = VA \ 32,
'  offset = VA Mod 32. Viven en el swap del disco, la hoja oculta _Swap:
'     A1:A512  byte de cada direccion virtual (fila = VA + 1)
'     C1:C16   marco de RAM que guarda la pagina (fila = VPN + 1; -1 = no
'              residente)
'     J1:K512  origen de cada byte del programa (fila = VA + 1): J la fila
'              del editor (0 = libre), K el tipo: I inicio de instruccion |
'              O operando | D dato (SwapMarcarOrigen, lo fija el cargador)
'  El panel "Swap area" del mapa los muestra: dos filas de 16 bytes por
'  pagina (SWAP_GRID) y, al lado, la pagina y su marco (SWAP_RES).
'
'  Operaciones:
'    SwapLeer(va) / SwapEscribir(va, v)   un byte del swap
'    SwapPaginaAMarco(vpn, pfn)           page-in: copia la pagina al marco
'    SwapMarcoAPagina(pfn, vpn)           page-out: copia el marco a la pagina
'    SwapMarcarResidente(vpn, pfn)        marca la pagina en el marco pfn
'                                         (-1 = fuera de la RAM)
'    SwapResidente(vpn) As Long           marco de la pagina, o -1
'  Las copias no cambian la marca de residencia: la pone quien decide la
'  paginacion (fallos de pagina, T20; tabla de marcos, T18).
'
'  LOAD y RESET, segun el mapa de memoria (T05):
'    LOAD   el ensamblador llama a SwapVaciar (todo a 00h, sin origen y
'           ninguna pagina residente) y escribe cada byte en su direccion
'           virtual del swap (T21). La RAM queda vacia y el primer fetch
'           trae la pagina 0 con un fallo de pagina.
'    RESET  el swap se conserva. AccesoReiniciar llama a
'           SwapOlvidarResidentes, que antes devuelve al swap las paginas
'           con D = 1 (write-back) y deja todas fuera de la RAM.
'  Las dos dejan la tabla de marcos vacia: P = 0, D = 0, R = 0.
'
'  Tabla de marcos (T18), una entrada por pagina en _Swap (fila VPN + 1):
'     C  PFN = la marca de residencia de arriba (P = 1 si PFN >= 0): la
'        tabla no guarda otra copia
'     D  D, modificada desde que se cargo     E  R, referenciada
'     F  orden de carga FIFO (1, 2, 3...; 0 = no cargada)
'     G  ultimo uso LRU, en ciclos T (-1 = nunca)
'     I1 contador de cargas                   I2 pagina resaltada (-1)
'  El panel TABLA_FILAS la muestra y cada cambio repinta su fila.
'  Rutinas para la MMU (T19) y los fallos de pagina (T20):
'    TablaCargar(vpn, pfn)       la pagina entra en el marco pfn: P = 1,
'                                D = R = 0, FIFO = siguiente, LRU = ahora
'    TablaQuitar(vpn)            la pagina sale de la RAM (P = 0, todo a 0)
'    TablaUsar(vpn, escritura)   cada acceso traducido: R = 1, D = 1 si
'                                escribe, LRU = ahora; resalta la entrada
'    TablaResaltar(vpn)          entrada en uso (-1 = ninguna)
'    TablaPresente, TablaMarco, TablaSucia, TablaReferida,
'    TablaOrdenFifo, TablaUltimoUso    consultas de una entrada
'  Elegir la victima (FIFO o LRU) y el write-back son de T20.
'
'  MMU (T19): traduce cada direccion virtual con la tabla de marcos,
'  PA = PFN * 32 + offset (el offset pasa sin traducir):
'    MmuTraducir(va, escritura)  el acceso real de la CPU (AccesoTraducir):
'                                R = 1, D = 1 si escribe, LRU = ahora; lo
'                                cuenta y lo muestra en el panel MMU
'    MmuConsultar(va)            la misma traduccion sin efectos, para la
'                                pantalla, el inspector y el cargador
'                                (AccesoDireccionFisica)
'    MmuReposo                   panel en gris entre accesos (ApagarRutas)
'    MmuReiniciar                LOAD y RESET (AccesoReiniciar)
'    MmuEstado, MmuContadores    "VA 13Ah VPN 9 off 26 PFN 2 PA 5Ah" y
'                                "T=6 F=2" (traducciones y paginas ausentes)
'  _Swap I3 cuenta las traducciones e I4 las paginas ausentes (P = 0).
'  MmuConsultar de una pagina ausente da -1 (solo esta en el swap).
'  MmuLeerVirtual(va) lee el byte donde este: en su marco o, si la pagina
'  esta fuera, en el swap.
'
'  Fallos de pagina (T20): MmuPaginaAusente, desde MmuTraducir, en la misma
'  micro-operacion del acceso, que despues sigue con la pagina presente:
'    1. aviso en rojo y narracion
'    2. marco: el libre de numero mas bajo (0-6) o, si no hay, el de la
'       victima que elige la politica: FIFO (orden de carga), LRU (ultimo
'       uso) o Reloj (Clock, EF-23). El marco 7, el fijo de E/S, nunca se usa
'    3. una victima con D = 1 vuelve antes al swap (write-back)
'    4. los 32 bytes pasan del swap al marco
'    5. la tabla se actualiza y la cache invalida el marco
'       (AccesoMarcoReemplazado)
'  Con "Animar datos" cada paso se ve y se narra por separado. Cada
'  write-back (aqui y en SwapOlvidarResidentes) avisa a RecorridoWriteBack
'  (T55), que sigue la tecla leida por IN hasta el swap.
'  La politica se elige en el panel (MMU_POLITICA): MmuPolitica y
'  MmuFijarPolitica. _Swap I5 cuenta las expulsiones e I6 los write-back;
'  MmuPaginacion da "F=3 E=1 W=1" (fallos, expulsiones y write-back).
'
'  Reloj (Clock, segunda oportunidad, EF-23): una manecilla (_Swap I7)
'  recorre en circulo los marcos 0-6; el 7, el de E/S, nunca entra en la
'  rotacion. Los fallos con marco libre no la mueven. Sin marco libre, mira
'  el marco al que apunta: si su pagina tiene R = 1, le pone R = 0 (segunda
'  oportunidad) y avanza; la primera con R = 0 es la victima, y la
'  manecilla queda en el marco siguiente. El write-back es el de siempre
'  (D = 1). R lo pone cada acceso (TablaUsar), asi que una pagina que se
'  usa entre dos pasadas se salva. LOAD, RESET y Power (MmuReiniciar) la
'  vuelven al marco 0. MmuManecilla da el marco al que apunta, y el panel
'  (MMU_REEMPLAZOS) la muestra con Clock. MmuTrazaFallos guarda cada fallo
'  desde LOAD o RESET: "P8>M0 -P0* h1" (pagina > marco, victima, * si hubo
'  write-back, y la manecilla despues).
' =====================================================================

Public Const PAG_TAM As Long = 32       ' bytes por pagina
Public Const PAG_NUM As Long = 16       ' paginas del espacio virtual
Public Const VA_TAM As Long = 512       ' 000h-1FFh

' columnas de _Swap con los campos de la tabla de marcos
Private Const TAB_D As Long = 4
Private Const TAB_R As Long = 5
Private Const TAB_FIFO As Long = 6
Private Const TAB_LRU As Long = 7

' columnas de MMU_CAMPOS donde empieza cada campo: VA, VPN, offset, PFN, PA
Private Const MMU_COL_VA As Long = 1
Private Const MMU_COL_VPN As Long = 4
Private Const MMU_COL_OFF As Long = 6
Private Const MMU_COL_PFN As Long = 8
Private Const MMU_COL_PA As Long = 10

' columnas de _Swap con el origen de cada byte del programa
Private Const SWAP_FILA As Long = 10       ' J: fila del editor
Private Const SWAP_TIPO As Long = 11       ' K: I, O o D

' panel MMU: 0 = sin saber (proyecto VBA reiniciado), 1 = en gris, 2 = encendido
Private mMmuPanel As Long
' cada fallo de pagina desde LOAD o RESET (MmuTrazaFallos, EF-23)
Private mTrazaFallos As String
' Reloj (EF-23): la manecilla, el marco 0-6 al que apunta, vive en _Swap I7
Private Const CEL_MANECILLA As String = "I7"
' los recuadros de la fila seleccionada en la tabla de marcos se ven (EF-12)
Private mSelVisible As Boolean

' =====================================================================
'  BYTES
' =====================================================================
Public Function SwapLeer(ByVal va As Long) As Long
    va = va And &H1FF
    SwapLeer = CLng(Val(CStr(Hoja(HOJA_SWAP).Cells(va + 1, 1).Value))) And &HFF
End Function

Public Sub SwapEscribir(ByVal va As Long, ByVal v As Long)
    va = va And &H1FF
    Hoja(HOJA_SWAP).Cells(va + 1, 1).Value = v And &HFF
    SwapPintarByte va
End Sub

' LOAD: el swap vacio, sin origen y ninguna pagina residente
Public Sub SwapVaciar()
    With Hoja(HOJA_SWAP)
        .Range("A1:A512").Value = 0
        .Range("C1:C16").Value = -1
        .Range("J1:K512").ClearContents
    End With
    TablaLimpiarCampos
    SwapPintarTodo
    MemPintarMarcos
    TablaPintarTodo
    RecorridoOlvidar                      ' ya no hay tecla que seguir (T55)
End Sub

' Origen de un byte del programa: la fila del editor que lo escribio y su
' tipo (I inicio de instruccion | O operando | D dato). Lo fija el cargador
' en la direccion virtual; MemTipo lo busca desde la celda fisica
Public Sub SwapMarcarOrigen(ByVal va As Long, ByVal filaEditor As Long, ByVal tipo As String)
    With Hoja(HOJA_SWAP)
        .Cells((va And &H1FF) + 1, SWAP_FILA).Value = filaEditor
        .Cells((va And &H1FF) + 1, SWAP_TIPO).Value = tipo
    End With
End Sub

Public Function SwapFilaEditor(ByVal va As Long) As Long
    SwapFilaEditor = CLng(Val(CStr(Hoja(HOJA_SWAP).Cells((va And &H1FF) + 1, SWAP_FILA).Value)))
End Function

Public Function SwapTipo(ByVal va As Long) As String
    SwapTipo = CStr(Hoja(HOJA_SWAP).Cells((va And &H1FF) + 1, SWAP_TIPO).Value)
End Function

' Pagina que guarda hoy el marco pfn, o -1 si no guarda ninguna
Public Function SwapPaginaEnMarco(ByVal pfn As Long) As Long
    Dim vpn As Long
    For vpn = 0 To PAG_NUM - 1
        If SwapResidente(vpn) = pfn Then SwapPaginaEnMarco = vpn: Exit Function
    Next vpn
    SwapPaginaEnMarco = -1
End Function

' RESET: las paginas con D = 1 vuelven al swap (write-back) y despues
' ninguna queda en RAM; el contenido del swap se conserva
Public Sub SwapOlvidarResidentes()
    Dim vpn As Long
    For vpn = 0 To PAG_NUM - 1
        If TablaPresente(vpn) And TablaSucia(vpn) Then
            SwapMarcoAPagina TablaMarco(vpn), vpn
            RecorridoWriteBack vpn, TablaMarco(vpn), False  ' si lleva la tecla que se sigue (T55)
        End If
    Next vpn
    Hoja(HOJA_SWAP).Range("C1:C16").Value = -1
    TablaLimpiarCampos
    For vpn = 0 To PAG_NUM - 1
        SwapPintarResidencia vpn
    Next vpn
    MemPintarMarcos
    TablaPintarTodo
End Sub

' =====================================================================
'  PAGINAS (los fallos de pagina de T20 las mueven entre swap y RAM)
' =====================================================================
' page-in: los 32 bytes de la pagina vpn pasan al marco pfn de la RAM
Public Sub SwapPaginaAMarco(ByVal vpn As Long, ByVal pfn As Long)
    Dim k As Long, pa As Long, va As Long
    For k = 0 To PAG_TAM - 1
        pa = (pfn And 7) * PAG_TAM + k
        va = (vpn And 15) * PAG_TAM + k
        MemWrite pa, SwapLeer(va)
    Next k
End Sub

' page-out: los 32 bytes del marco pfn vuelven a la pagina vpn del swap
Public Sub SwapMarcoAPagina(ByVal pfn As Long, ByVal vpn As Long)
    Dim k As Long, pa As Long, va As Long
    For k = 0 To PAG_TAM - 1
        pa = (pfn And 7) * PAG_TAM + k
        va = (vpn And 15) * PAG_TAM + k
        SwapEscribir va, MemRead(pa)
    Next k
End Sub

' Marca de residencia: P y PFN de la tabla de marcos. Al salir de la RAM
' (pfn = -1) la entrada queda con D, R, FIFO y LRU a cero
Public Sub SwapMarcarResidente(ByVal vpn As Long, ByVal pfn As Long)
    vpn = vpn And 15
    If pfn < 0 Then pfn = -1 Else pfn = pfn And 7
    With Hoja(HOJA_SWAP)
        .Cells(vpn + 1, 3).Value = pfn
        If pfn < 0 Then
            .Cells(vpn + 1, TAB_D).Value = 0
            .Cells(vpn + 1, TAB_R).Value = 0
            .Cells(vpn + 1, TAB_FIFO).Value = 0
            .Cells(vpn + 1, TAB_LRU).Value = -1
            If CampoSwap("I2") = vpn Then .Range("I2").Value = -1
        End If
    End With
    SwapPintarResidencia vpn
    MemPintarMarcos                       ' la columna de marcos de la RAM
    TablaPintar vpn
    ' el tinte de cada byte sale de la pagina que guarda su marco (EF-13):
    ' al entrar una, se repintan sus 32 bytes con su origen
    If pfn >= 0 Then MemPintarMarco pfn
End Sub

Public Function SwapResidente(ByVal vpn As Long) As Long
    SwapResidente = CLng(Val(CStr(Hoja(HOJA_SWAP).Cells((vpn And 15) + 1, 3).Value)))
End Function

' =====================================================================
'  TABLA DE MARCOS (T18)
' =====================================================================
Public Sub TablaCargar(ByVal vpn As Long, ByVal pfn As Long)
    Dim orden As Long
    vpn = vpn And 15
    orden = CampoSwap("I1") + 1
    With Hoja(HOJA_SWAP)
        .Range("I1").Value = orden
        .Cells(vpn + 1, TAB_D).Value = 0
        .Cells(vpn + 1, TAB_R).Value = 0
        .Cells(vpn + 1, TAB_FIFO).Value = orden
        .Cells(vpn + 1, TAB_LRU).Value = CicloActual()
    End With
    SwapMarcarResidente vpn, pfn          ' P y PFN; repinta swap, marcos y tabla
End Sub

Public Sub TablaQuitar(ByVal vpn As Long)
    SwapMarcarResidente vpn, -1
End Sub

Public Sub TablaUsar(ByVal vpn As Long, ByVal escritura As Boolean)
    vpn = vpn And 15
    With Hoja(HOJA_SWAP)
        .Cells(vpn + 1, TAB_R).Value = 1
        If escritura Then .Cells(vpn + 1, TAB_D).Value = 1
        .Cells(vpn + 1, TAB_LRU).Value = CicloActual()
    End With
    TablaResaltar vpn
End Sub

' Entrada en uso, resaltada en el panel (-1 = ninguna)
Public Sub TablaResaltar(ByVal vpn As Long)
    Dim anterior As Long
    If vpn >= 0 Then vpn = vpn And 15 Else vpn = -1
    anterior = CampoSwap("I2")
    Hoja(HOJA_SWAP).Range("I2").Value = vpn
    If anterior >= 0 And anterior <> vpn Then TablaPintar anterior
    If vpn >= 0 Then TablaPintar vpn
End Sub

Public Function TablaPresente(ByVal vpn As Long) As Boolean
    TablaPresente = (SwapResidente(vpn) >= 0)
End Function

Public Function TablaMarco(ByVal vpn As Long) As Long
    TablaMarco = SwapResidente(vpn)
End Function

Public Function TablaSucia(ByVal vpn As Long) As Boolean
    TablaSucia = (CampoTabla(vpn, TAB_D) = 1)
End Function

Public Function TablaReferida(ByVal vpn As Long) As Boolean
    TablaReferida = (CampoTabla(vpn, TAB_R) = 1)
End Function

Public Function TablaOrdenFifo(ByVal vpn As Long) As Long
    TablaOrdenFifo = CampoTabla(vpn, TAB_FIFO)
End Function

Public Function TablaUltimoUso(ByVal vpn As Long) As Long
    TablaUltimoUso = CampoTabla(vpn, TAB_LRU)
End Function

' Una fila del panel: VPN, P, PFN, D, R, FIFO y LRU con el texto que se ve
Public Sub TablaPintar(ByVal vpn As Long)
    Dim f As Range, pfn As Long, fifo As Long, lru As Long, eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    vpn = vpn And 15
    Set f = Sim().Range("TABLA_FILAS").Rows(vpn + 1)
    pfn = SwapResidente(vpn)
    fifo = CampoTabla(vpn, TAB_FIFO)
    lru = CampoTabla(vpn, TAB_LRU)
    f.Cells(1, 4).Value = IIf(pfn >= 0, 1, 0)
    If pfn >= 0 Then f.Cells(1, 5).Value = pfn Else f.Cells(1, 5).Value = "-"
    f.Cells(1, 6).Value = CampoTabla(vpn, TAB_D)
    f.Cells(1, 7).Value = CampoTabla(vpn, TAB_R)
    If fifo > 0 Then f.Cells(1, 8).Value = fifo Else f.Cells(1, 8).Value = "-"
    If lru >= 0 Then f.Cells(1, 10).Value = "T " & lru Else f.Cells(1, 10).Value = "-"
    If CampoSwap("I2") = vpn Then
        f.Interior.Color = RGB(255, 230, 153)        ' FFE699: la entrada en uso
    ElseIf pfn >= 0 Then
        f.Interior.Color = RGB(226, 240, 217)        ' E2F0D9: pagina presente
    Else
        f.Interior.Color = RGB(255, 255, 255)
    End If
    If pfn >= 0 Then f.Font.Color = RGB(0, 0, 0) Else f.Font.Color = RGB(150, 150, 150)
    Application.EnableEvents = eventos
End Sub

Public Sub TablaPintarTodo()
    Dim vpn As Long
    ' LOAD, RESET, Power y la apertura del libro cambian la tabla: fuera los
    ' recuadros de la consulta, aunque el proyecto VBA se haya reiniciado (EF-12)
    TablaSeleccionOcultar True
    For vpn = 0 To PAG_NUM - 1
        TablaPintar vpn
    Next vpn
End Sub

' =====================================================================
'  SELECCION DE UNA FILA DE LA TABLA DE MARCOS (EF-12)
'  Al seleccionar la fila de la pagina vpn, un recuadro naranja rodea sus
'  dos filas en el panel del swap y, si esta en la RAM (P = 1), otro rodea
'  las dos filas de su marco en la matriz; la barra de estado da VPN, VA, P,
'  PFN, D, R, el orden FIFO y el ultimo uso. Solo consulta: no cambia _Swap,
'  _CPU, la RAM, las caches ni los contadores, y funciona apagado. Los
'  recuadros (SEL_SWAP y SEL_RAM) se crean la primera vez y se ocultan con
'  el siguiente acceso a memoria (MemMarcarAcceso), al repintar la tabla
'  (LOAD, RESET, Power, apertura) o con un clic en su borde. Durante RUN,
'  la seleccion entra entre dos micro-operaciones y la siguiente lectura o
'  escritura de memoria la quita.
' =====================================================================
Public Sub TablaSeleccionar(ByVal vpn As Long)
    Dim pfn As Long, fifo As Long, lru As Long, s As String
    On Error GoTo fallo
    vpn = vpn And 15
    pfn = SwapResidente(vpn)
    Rodear "SEL_SWAP", Sim().Range("SWAP_GRID").Rows(vpn * 2 + 1).Resize(2), _
           Sim().Range("SWAP_RES").Cells(vpn * 2 + 1, 1).MergeArea
    s = T("Tabla de marcos: p~agina ") & vpn & " (VA " & HexV(vpn * PAG_TAM) & "-" & HexV(vpn * PAG_TAM + PAG_TAM - 1) & ")"
    If pfn >= 0 And pfn < MARCO_ES Then
        Rodear "SEL_RAM", Sim().Range("MEM_GRID").Rows(pfn * 2 + 1).Resize(2), _
               Sim().Range("MEM_MARCOS").Cells(pfn * 2 + 1, 1).MergeArea
        fifo = CampoTabla(vpn, TAB_FIFO): lru = CampoTabla(vpn, TAB_LRU)
        s = s & T(" en el marco ") & pfn & " (PA " & HexH(pfn * PAG_TAM) & "-" & HexH(pfn * PAG_TAM + PAG_TAM - 1) & _
            "): P = 1, D = " & CampoTabla(vpn, TAB_D) & ", R = " & CampoTabla(vpn, TAB_R) & _
            ", FIFO " & IIf(fifo > 0, CStr(fifo), "-") & T(", ~ultimo uso ") & IIf(lru >= 0, "T " & lru, "-") & "."
    Else
        OcultarForma "SEL_RAM"
        s = s & T(": no est~a en la RAM (P = 0), solo en el swap.")
    End If
    mSelVisible = True
    Estado s & T(" Solo consulta: no cambia nada.")
    Exit Sub
fallo:
    Estado T("No se pudo resaltar la p~agina: ") & Err.Description, True
End Sub

' Quita los recuadros de la seleccion. Sin forzar, solo si esta sesion los
' mostro: es lo que hace cada acceso a memoria y no debe costar nada. Con
' forzar, los busca siempre (tras reiniciarse el proyecto VBA, mSelVisible
' vuelve a False aunque un libro guardado los tenga a la vista)
Public Sub TablaSeleccionOcultar(Optional ByVal forzar As Boolean = False)
    If Not (mSelVisible Or forzar) Then Exit Sub
    OcultarForma "SEL_SWAP"
    OcultarForma "SEL_RAM"
    mSelVisible = False
End Sub

' Macro de los recuadros: un clic en su borde los quita (y no los selecciona)
Public Sub Btn_TablaSeleccionQuitar()
    TablaSeleccionOcultar True
End Sub

' Un recuadro naranja, sin relleno, alrededor de dos rangos
Private Sub Rodear(ByVal nombreForma As String, ByVal r1 As Range, ByVal r2 As Range)
    Dim sh As Shape, x0 As Double, y0 As Double, x1 As Double, y1 As Double
    x0 = Application.WorksheetFunction.Min(r1.Left, r2.Left)
    y0 = Application.WorksheetFunction.Min(r1.Top, r2.Top)
    x1 = Application.WorksheetFunction.Max(r1.Left + r1.Width, r2.Left + r2.Width)
    y1 = Application.WorksheetFunction.Max(r1.Top + r1.Height, r2.Top + r2.Height)
    Set sh = Forma(nombreForma)
    If sh Is Nothing Then
        Set sh = Sim().Shapes.AddShape(msoShapeRectangle, x0, y0, x1 - x0, y1 - y0)
        sh.Name = nombreForma
        sh.Fill.Visible = msoFalse
        sh.Line.ForeColor.RGB = RGB(237, 125, 49)    ' ED7D31 naranja: ruta en uso
        sh.Line.Weight = 2.5
        sh.Placement = xlMoveAndSize                 ' sigue a sus celdas, como los cables
        sh.OnAction = "Btn_TablaSeleccionQuitar"     ' un clic en el borde no la selecciona
    End If
    sh.Left = x0 - 1.5: sh.Top = y0 - 1.5
    sh.Width = x1 - x0 + 3: sh.Height = y1 - y0 + 3
    sh.Visible = msoTrue
End Sub

Private Sub OcultarForma(ByVal nombreForma As String)
    Dim sh As Shape
    Set sh = Forma(nombreForma)
    If Not sh Is Nothing Then sh.Visible = msoFalse
End Sub

' Texto de una fila del panel, para las pruebas: "9 | 120h | 1 | 2 | 0 | 1 | 1 | T 41"
Public Function Test_TablaFila(ByVal vpn As Long) As String
    Dim f As Range, k As Variant, s As String
    Set f = Sim().Range("TABLA_FILAS").Rows((vpn And 15) + 1)
    For Each k In Array(1, 2, 4, 5, 6, 7, 8, 10)
        s = s & IIf(Len(s) > 0, " | ", "") & f.Cells(1, k).Text
    Next k
    Test_TablaFila = s
End Function

Private Sub TablaLimpiarCampos()
    With Hoja(HOJA_SWAP)
        .Range("D1:F16").Value = 0
        .Range("G1:G16").Value = -1
        .Range("I1").Value = 0
        .Range("I2").Value = -1
    End With
End Sub

Private Function CampoTabla(ByVal vpn As Long, ByVal col As Long) As Long
    CampoTabla = CLng(Val(CStr(Hoja(HOJA_SWAP).Cells((vpn And 15) + 1, col).Value)))
End Function

Private Function CampoSwap(ByVal celda As String) As Long
    CampoSwap = CLng(Val(CStr(Hoja(HOJA_SWAP).Range(celda).Value)))
End Function

' Ciclo T del pulso que se esta ejecutando (R_CICLOS cuenta los terminados)
Private Function CicloActual() As Long
    CicloActual = CpuNum(R_CICLOS) + 1
End Function

' =====================================================================
'  MMU (T19)
' =====================================================================
' Acceso real de la CPU (lo llama AccesoTraducir): traduce va con la tabla
' de marcos, marca R (y D si escribe), cuenta el acceso y lo muestra en el
' panel MMU. Una pagina con P = 0 pasa antes por MmuPaginaAusente
Public Function MmuTraducir(ByVal va As Long, ByVal escritura As Boolean) As Long
    Dim vpn As Long, desp As Long, pfn As Long, pa As Long, aviso As String
    va = va And &H1FF
    vpn = va \ PAG_TAM
    desp = va Mod PAG_TAM
    SumarCampoSwap "I3"
    If Not TablaPresente(vpn) Then
        SumarCampoSwap "I4"
        aviso = MmuPaginaAusente(vpn)
    End If
    pfn = SwapResidente(vpn)
    TablaUsar vpn, escritura
    pa = pfn * PAG_TAM + desp
    MmuPintar va, pfn, pa, escritura, aviso
    MmuTraducir = pa
End Function

' La celda fisica que corresponde hoy a va, sin efectos: no cuenta, no
' toca R, D ni LRU y no pinta el panel. Una pagina ausente no tiene celda
' (-1: solo esta en el swap)
Public Function MmuConsultar(ByVal va As Long) As Long
    Dim pfn As Long
    va = va And &H1FF
    pfn = SwapResidente(va \ PAG_TAM)
    If pfn >= 0 Then MmuConsultar = pfn * PAG_TAM + va Mod PAG_TAM Else MmuConsultar = -1
End Function

' El byte de va donde este: en su marco, o en el swap si la pagina esta fuera
Public Function MmuLeerVirtual(ByVal va As Long) As Long
    Dim pa As Long
    pa = MmuConsultar(va)
    If pa >= 0 Then MmuLeerVirtual = MemRead(pa) Else MmuLeerVirtual = SwapLeer(va)
End Function

' Politica de reemplazo elegida en el panel: "FIFO" (por defecto), "LRU" o
' "Clock" (Reloj, EF-23)
Public Function MmuPolitica() As String
    MmuPolitica = NombrePolitica(CStr(Sim().Range("MMU_POLITICA").Value))
End Function

Public Sub MmuFijarPolitica(ByVal politica As String)
    Dim eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Sim().Range("MMU_POLITICA").Value = NombrePolitica(politica)
    Application.EnableEvents = eventos
    MmuPintarCuenta                     ' con Clock, el panel muestra la manecilla
End Sub

' "LRU", "Clock" (tambien "Reloj") o, para cualquier otra cosa, "FIFO"
Private Function NombrePolitica(ByVal texto As String) As String
    Select Case UCase$(Trim$(texto))
        Case "LRU": NombrePolitica = "LRU"
        Case "CLOCK", "RELOJ": NombrePolitica = "Clock"
        Case Else: NombrePolitica = "FIFO"
    End Select
End Function

' Reloj (EF-23): el marco (0-6) al que apunta la manecilla
Public Function MmuManecilla() As Long
    MmuManecilla = CampoSwap(CEL_MANECILLA)
End Function

' Los fallos de pagina desde LOAD o RESET: "P0>M0 h0 | P8>M0 -P0 h1 | ..."
' (pagina > marco, la victima con * si hubo write-back, y la manecilla)
Public Function MmuTrazaFallos() As String
    MmuTrazaFallos = mTrazaFallos
End Function

' "F=3 E=1 W=1": fallos de pagina, expulsiones y write-back desde LOAD o RESET
Public Function MmuPaginacion() As String
    MmuPaginacion = "F=" & CampoSwap("I4") & " E=" & CampoSwap("I5") & " W=" & CampoSwap("I6")
End Function

' Fallo de pagina (P = 0): la pagina vpn entra en un marco desde el swap.
' Marco libre de numero mas bajo o victima FIFO/LRU (nunca el marco 7),
' write-back de una victima con D = 1, copia swap -> marco, tabla y cache.
' Con "Animar datos" cada paso se narra y se ve; sin animar, la pantalla
' no se repinta hasta el final (los 32 bytes de cada copia repintan su
' celda). Devuelve el aviso del panel MMU; la micro-operacion sigue
' despues con la pagina presente.
Private Function MmuPaginaAusente(ByVal vpn As Long) As String
    Dim pfn As Long, victima As Long, sucia As Boolean, aviso As String, pantalla As Boolean
    pantalla = Application.ScreenUpdating
    If Not Animando() Then Application.ScreenUpdating = False
    victima = -1
    SwapResaltarPagina vpn, True
    PaginacionPaso T("Fallo de p~agina: la p~agina ") & vpn & T(" (") & HexV(vpn * PAG_TAM) & "-" & _
                   HexV(vpn * PAG_TAM + PAG_TAM - 1) & T(") no est~a en la RAM (P = 0). La CPU espera en esta micro-operaci~on.")
    pfn = MarcoLibre()
    If pfn >= 0 Then
        PaginacionPaso T("Hay un marco libre: el ") & pfn & T(", el de n~umero m~as bajo.")
        aviso = "Page fault: page " & vpn & " -> free frame " & pfn
    Else
        victima = ElegirVictima()
        pfn = SwapResidente(victima)
        sucia = TablaSucia(victima)
        SumarCampoSwap "I5"
        MarcoResaltar pfn
        PaginacionPaso T("No queda marco libre: ") & MmuPolitica() & T(" elige la p~agina ") & victima & _
                       T(" del marco ") & pfn & ExplicarVictima()
        If sucia Then
            SumarCampoSwap "I6"
            SwapMarcoAPagina pfn, victima
            PaginacionPaso T("La p~agina ") & victima & T(" tiene D = 1: sus 32 bytes vuelven antes al swap (write-back).")
            RecorridoWriteBack victima, pfn, True          ' si lleva la tecla que se sigue (T55)
        End If
        TablaQuitar victima
        aviso = "Page fault: page " & vpn & " -> frame " & pfn & ", evicts page " & victima & _
                " (" & MmuPolitica() & IIf(sucia, ", written back)", ")")
    End If
    MarcoResaltar pfn
    SwapPaginaAMarco vpn, pfn
    PaginacionPaso T("Los 32 bytes de la p~agina ") & vpn & T(" pasan del swap al marco ") & pfn & "."
    TablaCargar vpn, pfn
    mTrazaFallos = mTrazaFallos & IIf(Len(mTrazaFallos) > 0, " | ", "") & "P" & vpn & ">M" & pfn & _
                   IIf(victima >= 0, " -P" & victima & IIf(sucia, "*", ""), "") & " h" & MmuManecilla()
    AccesoMarcoReemplazado pfn                 ' la cache olvida las lineas del marco
    SwapResaltarPagina vpn, False
    PaginacionPaso T("La tabla marca la p~agina ") & vpn & T(" en el marco ") & pfn & _
                   T(" (P = 1) y la cach~e invalida las l~ineas del marco. El acceso sigue.")
    Estado T("Fallo de p~agina: la p~agina ") & vpn & T(" entra en el marco ") & pfn & _
           IIf(victima >= 0, T(" en lugar de la p~agina ") & victima & IIf(sucia, T(", que vuelve al swap (D = 1)"), "") & _
           " (" & MmuPolitica() & ")", "") & "."
    Application.ScreenUpdating = pantalla
    MmuPaginaAusente = aviso
End Function

' El marco libre (sin pagina) de numero mas bajo entre 0 y 6, o -1
Private Function MarcoLibre() As Long
    Dim pfn As Long, vpn As Long, usado As Boolean
    For pfn = 0 To MARCO_ES - 1
        usado = False
        For vpn = 0 To PAG_NUM - 1
            If SwapResidente(vpn) = pfn Then usado = True: Exit For
        Next vpn
        If Not usado Then MarcoLibre = pfn: Exit Function
    Next pfn
    MarcoLibre = -1
End Function

' Por que sale la victima, para la narracion del fallo
Private Function ExplicarVictima() As String
    Select Case MmuPolitica()
        Case "LRU": ExplicarVictima = T(" (la usada hace m~as tiempo).")
        Case "Clock": ExplicarVictima = T(" (la manecilla la encontr~o con R = 0; ahora apunta al marco ") & MmuManecilla() & ")."
        Case Else: ExplicarVictima = T(" (la que entr~o antes).")
    End Select
End Function

' La pagina presente que sale: FIFO, la de menor orden de carga; LRU, la
' de ultimo uso mas antiguo; Reloj, la que la manecilla encuentra con R = 0
Private Function ElegirVictima() As Long
    Dim vpn As Long, clave As Long, mejor As Long, lru As Boolean, k As Long
    If MmuPolitica() = "Clock" Then ElegirVictima = VictimaReloj(): Exit Function
    lru = (MmuPolitica() = "LRU")
    mejor = -1
    For vpn = 0 To PAG_NUM - 1
        If TablaPresente(vpn) Then
            If lru Then k = TablaUltimoUso(vpn) Else k = TablaOrdenFifo(vpn)
            If mejor < 0 Then
                mejor = vpn: clave = k
            ElseIf k < clave Then
                mejor = vpn: clave = k
            End If
        End If
    Next vpn
    ElegirVictima = mejor
End Function

' Reloj (segunda oportunidad, EF-23). Solo se llama sin marco libre, asi
' que los marcos 0-6 tienen pagina. Desde la manecilla: R = 1 -> R = 0 y la
' manecilla avanza; R = 0 -> esa es la victima y la manecilla queda en el
' marco siguiente. Como mucho da una vuelta entera borrando R y la segunda
' encuentra una victima. El marco 7 (E/S) nunca entra en la rotacion
Private Function VictimaReloj() As Long
    Dim mano As Long, vpn As Long, paso As Long
    mano = MmuManecilla() Mod MARCO_ES
    For paso = 1 To 2 * MARCO_ES + 1
        vpn = SwapPaginaEnMarco(mano)
        If vpn >= 0 Then
            If Not TablaReferida(vpn) Then
                FijarManecilla (mano + 1) Mod MARCO_ES
                VictimaReloj = vpn
                Exit Function
            End If
            Hoja(HOJA_SWAP).Cells(vpn + 1, TAB_R).Value = 0
            TablaPintar vpn
            PaginacionPaso T("Reloj: el marco ") & mano & T(" (p~agina ") & vpn & T(") tiene R = 1: segunda oportunidad, R = 0 y la manecilla avanza.")
        End If
        mano = (mano + 1) Mod MARCO_ES
        FijarManecilla mano
    Next paso
    VictimaReloj = -1
End Function

Private Sub FijarManecilla(ByVal marco As Long)
    Hoja(HOJA_SWAP).Range(CEL_MANECILLA).Value = marco
End Sub

' Un paso del fallo: se narra y, con "Animar datos", se deja ver
Private Sub PaginacionPaso(ByVal texto As String)
    Narrar texto
    If Animando() Then Pausa 0.6
End Sub

' Las dos filas de la pagina en el panel del swap, en salmon mientras dura
' el fallo (despues, su tinte: azul las 0-7 y verde las 8-15)
Private Sub SwapResaltarPagina(ByVal vpn As Long, ByVal activa As Boolean)
    Dim fondo As Long
    If Not Animando() And activa Then Exit Sub
    If activa Then
        fondo = RGB(248, 203, 173)                   ' F8CBAD
    ElseIf (vpn And 15) < 8 Then
        fondo = RGB(244, 248, 253)                   ' F4F8FD
    Else
        fondo = RGB(243, 249, 240)                   ' F3F9F0
    End If
    Sim().Range("SWAP_GRID").Rows((vpn And 15) * 2 + 1).Resize(2).Interior.Color = fondo
End Sub

' Las dos filas del marco en la matriz, en ambar antes de copiarlo; cada
' MemWrite repinta despues su celda con el fondo del marco
Private Sub MarcoResaltar(ByVal pfn As Long)
    If Not Animando() Then Exit Sub
    Sim().Range("MEM_GRID").Rows((pfn And 7) * 2 + 1).Resize(2).Interior.Color = RGB(255, 230, 153)
End Sub

' Panel MMU: VA, VPN, offset, PFN y PA en hexadecimal y, debajo, en binario
' (VA = VPN | offset, PA = PFN | offset). VPN y PFN en ambar, como la
' entrada en uso de la tabla; los offset en azul: pasan sin traducir. Tras
' un fallo de pagina, VPN y PFN van en salmon y el aviso en rojo
Private Sub MmuPintar(ByVal va As Long, ByVal pfn As Long, ByVal pa As Long, ByVal escritura As Boolean, ByVal aviso As String)
    Dim c As Range, vpn As Long, desp As Long, pt As String, eventos As Boolean, alerta As Boolean, fondo As Long
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    alerta = (Len(aviso) > 0)
    vpn = va \ PAG_TAM
    desp = va Mod PAG_TAM
    pt = " " & ChrW(183) & " "
    Set c = Sim().Range("MMU_CAMPOS")
    c.Cells(1, MMU_COL_VA).Value = "'" & HexV(va)
    c.Cells(2, MMU_COL_VA).Value = "'" & MmuBin(vpn, 4) & " " & MmuBin(desp, 5)
    c.Cells(1, MMU_COL_VPN).Value = vpn
    c.Cells(2, MMU_COL_VPN).Value = "'" & MmuBin(vpn, 4)
    c.Cells(1, MMU_COL_OFF).Value = desp
    c.Cells(2, MMU_COL_OFF).Value = "'" & MmuBin(desp, 5)
    c.Cells(1, MMU_COL_PA).Value = "'" & HexH(pa)
    c.Cells(2, MMU_COL_PA).Value = "'" & MmuBin(pa \ PAG_TAM, 3) & " " & MmuBin(pa Mod PAG_TAM, 5)
    c.Cells(1, MMU_COL_PFN).Value = pfn
    c.Cells(2, MMU_COL_PFN).Value = "'" & MmuBin(pfn, 3)
    Sim().Range("MMU_CALC").Value = "PA = PFN " & ChrW(215) & " 32 + offset = " & pfn & " " & ChrW(215) & _
                                    " 32 + " & desp & " = " & HexH(pa) & pt & IIf(escritura, "write", "read")
    If alerta Then
        fondo = RGB(248, 203, 173)                       ' F8CBAD: la pagina acaba de fallar
    Else
        fondo = RGB(255, 230, 153)                       ' FFE699
        aviso = "Page " & vpn & " in frame " & pfn & pt & "R = 1" & IIf(escritura, ", D = 1 (write)", "")
    End If
    c.Interior.Color = RGB(255, 255, 255)
    c.Cells(1, MMU_COL_OFF).Resize(2, 2).Interior.Color = RGB(221, 235, 247)   ' DDEBF7
    Union(c.Cells(1, MMU_COL_VPN).Resize(2, 2), c.Cells(1, MMU_COL_PFN).Resize(2, 2)).Interior.Color = fondo
    Union(c, Sim().Range("MMU_CALC")).Font.Color = RGB(0, 0, 0)
    With Sim().Range("MMU_AVISO")
        .Value = aviso
        .Font.Bold = alerta
        .Font.Color = IIf(alerta, RGB(192, 0, 0), RGB(31, 99, 119))   ' C00000 / 1F6377
    End With
    MmuPintarCuenta
    mMmuPanel = 2
    Application.EnableEvents = eventos
End Sub

' Entre accesos (ApagarRutas, al empezar cada micro-operacion) el panel
' conserva la ultima traduccion, en gris
Public Sub MmuReposo()
    Dim eventos As Boolean
    If mMmuPanel = 1 Then Exit Sub
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Sim().Range("MMU_CAMPOS").Interior.Color = RGB(255, 255, 255)
    Union(Sim().Range("MMU_CAMPOS"), Sim().Range("MMU_CALC"), Sim().Range("MMU_AVISO")).Font.Color = RGB(127, 127, 127)
    Sim().Range("MMU_AVISO").Font.Bold = False
    Application.EnableEvents = eventos
    mMmuPanel = 1
End Sub

' LOAD y RESET (AccesoReiniciar): sin traducciones y contadores a cero
Public Sub MmuReiniciar()
    Dim c As Range, k As Variant, eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Hoja(HOJA_SWAP).Range("I3:I7").Value = 0       ' I7: la manecilla del Reloj vuelve al marco 0 (EF-23)
    mTrazaFallos = ""
    Set c = Sim().Range("MMU_CAMPOS")
    For Each k In Array(MMU_COL_VA, MMU_COL_VPN, MMU_COL_OFF, MMU_COL_PFN, MMU_COL_PA)
        c.Cells(1, k).Value = "-"
        c.Cells(2, k).Value = ""
    Next k
    Sim().Range("MMU_CALC").Value = "PA = PFN " & ChrW(215) & " 32 + offset"
    Sim().Range("MMU_AVISO").Value = "No access yet: every page starts with P = 0"
    MmuPintarCuenta
    Application.EnableEvents = eventos
    mMmuPanel = 0
    MmuReposo
End Sub

' Ultima traduccion: "VA 13Ah VPN 9 off 26 PFN 2 PA 5Ah" ("--" tras LOAD o RESET)
Public Function MmuEstado() As String
    Dim c As Range
    Set c = Sim().Range("MMU_CAMPOS")
    If c.Cells(1, MMU_COL_VA).Text = "-" Then MmuEstado = "--": Exit Function
    MmuEstado = "VA " & c.Cells(1, MMU_COL_VA).Text & " VPN " & c.Cells(1, MMU_COL_VPN).Text & _
                " off " & c.Cells(1, MMU_COL_OFF).Text & " PFN " & c.Cells(1, MMU_COL_PFN).Text & _
                " PA " & c.Cells(1, MMU_COL_PA).Text
End Function

' "T=6 F=2": traducciones y paginas ausentes desde el ultimo LOAD o RESET
Public Function MmuContadores() As String
    MmuContadores = "T=" & CampoSwap("I3") & " F=" & CampoSwap("I4")
End Function

' Panel para las pruebas: estado | binario | calculo | aviso | cuenta | on/off
Public Function Test_MmuPanel() As String
    Dim c As Range, k As Variant, s As String
    Set c = Sim().Range("MMU_CAMPOS")
    For Each k In Array(MMU_COL_VA, MMU_COL_VPN, MMU_COL_OFF, MMU_COL_PFN, MMU_COL_PA)
        s = s & IIf(Len(s) > 0, " / ", "") & c.Cells(2, k).Text
    Next k
    Test_MmuPanel = MmuEstado() & " | " & s & " | " & Sim().Range("MMU_CALC").Text & " | " & _
                    Sim().Range("MMU_AVISO").Text & " | " & Sim().Range("MMU_CUENTA").Text & " | " & _
                    IIf(c.Cells(1, MMU_COL_VA).Font.Color = 0, "on", "off")
End Function

Private Sub MmuPintarCuenta()
    Sim().Range("MMU_CUENTA").Value = "Accesses " & CampoSwap("I3") & " " & ChrW(183) & " faults " & CampoSwap("I4")
    Sim().Range("MMU_REEMPLAZOS").Value = "Evicted " & CampoSwap("I5") & " " & ChrW(183) & " written back " & CampoSwap("I6") & _
        IIf(MmuPolitica() = "Clock", " " & ChrW(183) & " hand " & ChrW(8594) & " frame " & MmuManecilla(), "")
End Sub

' Los n bits de v: MmuBin(9, 4) = "1001"
Private Function MmuBin(ByVal v As Long, ByVal n As Long) As String
    Dim k As Long
    For k = n - 1 To 0 Step -1
        MmuBin = MmuBin & IIf(((v \ (2 ^ k)) And 1) = 1, "1", "0")
    Next k
End Function

Private Sub SumarCampoSwap(ByVal celda As String)
    Hoja(HOJA_SWAP).Range(celda).Value = CampoSwap(celda) + 1
End Sub

' =====================================================================
'  PANEL DEL MAPA
' =====================================================================
' Celda del panel que muestra la direccion virtual va: fila = va \ 16
Public Function SwapCelda(ByVal va As Long) As Range
    va = va And &H1FF
    Set SwapCelda = Sim().Range("SWAP_GRID").Cells((va \ 16) + 1, (va Mod 16) + 1)
End Function

Public Sub SwapPintarByte(ByVal va As Long)
    Dim c As Range, v As Long, eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Set c = SwapCelda(va)
    v = SwapLeer(va)
    EscribirTexto c, Hex2(v)
    If v = 0 Then c.Font.Color = RGB(150, 150, 150) Else c.Font.Color = RGB(0, 0, 0)
    Application.EnableEvents = eventos
End Sub

' Pagina y marco: "P9" y debajo "M2" (en RAM) o "-" (solo en el swap)
Public Sub SwapPintarResidencia(ByVal vpn As Long)
    Dim c As Range, pfn As Long, eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Set c = Sim().Range("SWAP_RES").Cells((vpn And 15) * 2 + 1, 1).MergeArea
    pfn = SwapResidente(vpn)
    If pfn >= 0 Then
        c.Value = "P" & (vpn And 15) & vbLf & "M" & pfn
        c.Interior.Color = RGB(194, 234, 207)        ' C2EACF: la pagina esta en RAM
    Else
        c.Value = "P" & (vpn And 15) & vbLf & "-"
        c.Interior.Color = RGB(242, 242, 242)        ' F2F2F2: solo en el swap
    End If
    Application.EnableEvents = eventos
End Sub

Public Sub SwapPintarTodo()
    Dim va As Long, vpn As Long, pantalla As Boolean
    pantalla = Application.ScreenUpdating
    Application.ScreenUpdating = False
    For va = 0 To VA_TAM - 1
        SwapPintarByte va
    Next va
    For vpn = 0 To PAG_NUM - 1
        SwapPintarResidencia vpn
    Next vpn
    Application.ScreenUpdating = pantalla
End Sub
