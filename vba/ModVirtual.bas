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
'    LOAD   el ensamblador llama a SwapVaciar: todo a 00h y ninguna pagina
'           residente. Despues el cargador de T21 escribira aqui el
'           programa; hasta entonces se sigue cargando en la RAM.
'    RESET  el swap se conserva. AccesoReiniciar llama a
'           SwapOlvidarResidentes (ninguna pagina en RAM). Escribir antes
'           en el swap las paginas con D = 1 es de la paginacion (T20).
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
' =====================================================================

Public Const PAG_TAM As Long = 32       ' bytes por pagina
Public Const PAG_NUM As Long = 16       ' paginas del espacio virtual
Public Const VA_TAM As Long = 512       ' 000h-1FFh

' columnas de _Swap con los campos de la tabla de marcos
Private Const TAB_D As Long = 4
Private Const TAB_R As Long = 5
Private Const TAB_FIFO As Long = 6
Private Const TAB_LRU As Long = 7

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

' LOAD: el swap vacio y ninguna pagina residente
Public Sub SwapVaciar()
    With Hoja(HOJA_SWAP)
        .Range("A1:A512").Value = 0
        .Range("C1:C16").Value = -1
    End With
    TablaLimpiarCampos
    SwapPintarTodo
    MemPintarMarcos
    TablaPintarTodo
End Sub

' RESET: ninguna pagina en RAM; el contenido del swap se conserva
Public Sub SwapOlvidarResidentes()
    Dim vpn As Long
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
    For vpn = 0 To PAG_NUM - 1
        TablaPintar vpn
    Next vpn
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
