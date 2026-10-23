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
' =====================================================================

Public Const PAG_TAM As Long = 32       ' bytes por pagina
Public Const PAG_NUM As Long = 16       ' paginas del espacio virtual
Public Const VA_TAM As Long = 512       ' 000h-1FFh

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
    SwapPintarTodo
    MemPintarMarcos
End Sub

' RESET: ninguna pagina en RAM; el contenido del swap se conserva
Public Sub SwapOlvidarResidentes()
    Dim vpn As Long
    Hoja(HOJA_SWAP).Range("C1:C16").Value = -1
    For vpn = 0 To PAG_NUM - 1
        SwapPintarResidencia vpn
    Next vpn
    MemPintarMarcos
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

Public Sub SwapMarcarResidente(ByVal vpn As Long, ByVal pfn As Long)
    If pfn < 0 Then pfn = -1 Else pfn = pfn And 7
    Hoja(HOJA_SWAP).Cells((vpn And 15) + 1, 3).Value = pfn
    SwapPintarResidencia vpn And 15
    MemPintarMarcos                       ' la columna de marcos de la RAM
End Sub

Public Function SwapResidente(ByVal vpn As Long) As Long
    SwapResidente = CLng(Val(CStr(Hoja(HOJA_SWAP).Cells((vpn And 15) + 1, 3).Value)))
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
