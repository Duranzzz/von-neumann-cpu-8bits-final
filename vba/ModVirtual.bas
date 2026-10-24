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
'  Una pagina ausente se resuelve de forma PROVISIONAL hasta T20 (ver
'  MmuPaginaAusente): no hay copia del swap ni victima.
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

' panel MMU: 0 = sin saber (proyecto VBA reiniciado), 1 = en gris, 2 = encendido
Private mMmuPanel As Long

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
    If pfn >= 0 Then
        TablaUsar vpn, escritura
        pa = pfn * PAG_TAM + desp
    Else
        pa = va And &HFF                     ' sin marco (paginas 7 y 15)
    End If
    MmuPintar va, pfn, pa, escritura, aviso
    MmuTraducir = pa
End Function

' La celda fisica que corresponde hoy a va, sin efectos: no cuenta, no
' toca R, D ni LRU y no pinta el panel. Con P = 0 da la celda que tendra
' tras MmuPaginaAusente: la de su marco de carga provisional, va And FFh
Public Function MmuConsultar(ByVal va As Long) As Long
    Dim pfn As Long
    va = va And &H1FF
    pfn = SwapResidente(va \ PAG_TAM)
    If pfn >= 0 Then MmuConsultar = pfn * PAG_TAM + va Mod PAG_TAM Else MmuConsultar = va And &HFF
End Function

' Pagina ausente (P = 0). PROVISIONAL hasta los fallos de pagina de T20.
' Mientras el cargador deja cada byte en la celda va And FFh (hasta T21),
' la pagina vpn ya esta en la RAM, en su marco "de carga" vpn Mod 8: se
' anota alli (TablaCargar) sin copiar nada del swap, y si otra pagina
' ocupaba ese marco (vpn +- 8) sale de la tabla, tambien sin write-back.
' Las paginas 7 y 15 caerian en el marco 7, el fijo de E/S: no reciben
' marco, siguen con P = 0 y su acceso va a la celda va And FFh, como antes
' de la MMU. T20 sustituye este cuerpo: marco libre o victima FIFO/LRU,
' write-back si D = 1 y copia swap -> marco. Devuelve el aviso del panel.
Private Function MmuPaginaAusente(ByVal vpn As Long) As String
    Dim pfn As Long, otra As Long
    pfn = vpn Mod 8
    If pfn = MARCO_ES Then
        Estado T("MMU: la p~agina ") & vpn & T(" no est~a en RAM y su marco ser~ia el 7, el fijo de E/S. ") & _
               T("Hasta los fallos de p~agina (#20) el acceso va a la celda de sus 8 bits bajos."), True
        MmuPaginaAusente = "Page " & vpn & ": P = 0 and frame 7 is for I/O, so no frame (until #20)"
        Exit Function
    End If
    For otra = 0 To PAG_NUM - 1
        If otra <> vpn And SwapResidente(otra) = pfn Then TablaQuitar otra
    Next otra
    TablaCargar vpn, pfn
    Estado T("MMU: la p~agina ") & vpn & T(" no estaba en RAM (P = 0). Provisional hasta los fallos de p~agina (#20): ") & _
           T("queda en su marco de carga ") & pfn & T(", sin copiar del swap.")
    MmuPaginaAusente = "Page fault (P = 0) " & ChrW(183) & " provisional until #20: frame " & pfn & ", no swap copy"
End Function

' Panel MMU: VA, VPN, offset, PFN y PA en hexadecimal y, debajo, en binario
' (VA = VPN | offset, PA = PFN | offset). VPN y PFN en ambar, como la
' entrada en uso de la tabla; los offset en azul: pasan sin traducir.
' pfn = -1: la pagina se quedo sin marco (paginas 7 y 15). Un aviso de
' MmuPaginaAusente sale en rojo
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
    If pfn >= 0 Then
        c.Cells(1, MMU_COL_PFN).Value = pfn
        c.Cells(2, MMU_COL_PFN).Value = "'" & MmuBin(pfn, 3)
        fondo = RGB(255, 230, 153)                       ' FFE699
        Sim().Range("MMU_CALC").Value = "PA = PFN " & ChrW(215) & " 32 + offset = " & pfn & " " & ChrW(215) & _
                                        " 32 + " & desp & " = " & HexH(pa) & pt & IIf(escritura, "write", "read")
        If Len(aviso) = 0 Then aviso = "Page " & vpn & " in frame " & pfn & pt & "R = 1" & IIf(escritura, ", D = 1 (write)", "")
    Else
        c.Cells(1, MMU_COL_PFN).Value = "-"
        c.Cells(2, MMU_COL_PFN).Value = "---"
        fondo = RGB(248, 203, 173)                       ' F8CBAD
        Sim().Range("MMU_CALC").Value = "No PFN: the 8 low bits give the cell " & HexH(pa) & pt & IIf(escritura, "write", "read")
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
    Hoja(HOJA_SWAP).Range("I3:I4").Value = 0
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
