Attribute VB_Name = "ModRecorrido"
Option Explicit

' =====================================================================
'  ModRecorrido - el recorrido real de una tecla hasta el swap (T55).
'
'  Sigue el byte que IN saca de la cola del teclado por los sitios que de
'  verdad lo guardan. No mueve ni copia nada: observa las micro-operaciones
'  y la paginacion y lo muestra en el panel "Byte trace" del mapa (nombres
'  RASTRO_*, bajo el disco). Las 8 etapas, en orden:
'    1 la cola del teclado (E0h-E7h, en el marco 7 de E/S)
'    2 IN: En_KBD pone la cabeza en el bus de datos y el MDR la carga
'    3 un registro de la CPU (S1 de IN: registro <- MDR)
'    4 STORE con el MDR que lo lleva: la MMU traduce VA -> PA
'    5 la L1D es write-through: el byte llega a la celda de la RAM
'    6 la pagina queda sucia (D = 1) y el swap sigue con el byte viejo
'    7 la pagina sucia vuelve al swap (write-back): la expulsa un fallo de
'      pagina (T20) o la devuelven RESET o Power (T46, T53)
'    8 la pagina vuelve a la RAM (page-in) y se lee otra vez el byte
'  Quien lo tiene: los registros que lo reciben por XFER, hasta que otro
'  valor los sobrescribe, y la direccion virtual donde lo deja el STORE.
'
'  Enganches (ninguno cambia lo que ejecuta la CPU):
'    RecorridoPaso(accion, a1, a2, v, d)   al final de cada micro-operacion
'                                          (MicroEjecutar)
'    RecorridoWriteBack(vpn, pfn, expulsion)   una pagina sucia acaba de
'                                          volver al swap (ModVirtual)
'    RecorridoReinicio                     al final de AccesoReiniciar: CPU
'                                          y RAM a cero, el swap se conserva
'    RecorridoOlvidar                      LOAD vacia el swap (SwapVaciar)
'    RecorridoPintar                       repinta el panel (VistaInicial)
'  Con "Animar datos" cada etapa nueva se resalta en el panel y en su celda
'  del mapa (la cola, el swap) con una pausa, y "Seguir la accion" lleva la
'  vista a esa celda. Sin animar se anota igual, sin pausas: los resultados
'  y los contadores no cambian.
'  Una IN que trae otra tecla empieza un recorrido nuevo, salvo que el byte
'  seguido este en la RAM esperando su write-back (etapas 4-6).
' =====================================================================

Private Const N_ETAPAS As Long = 8
Private Const C_AHORA As Long = 10086143     ' FFE699 ambar: la etapa en curso
Private Const C_HECHA As Long = 14282978     ' E2F0D9 verde claro: etapa cumplida
Private Const C_VIEJO As Long = 11389944     ' F8CBAD salmon: el swap aun tiene el byte viejo
Private Const C_LLEGA As Long = 49407        ' FFC000 ambar: el byte esta en esa celda
Private Const C_TENUE As Long = 8355711      ' 7F7F7F
Private Const C_DISTINTO As Long = 192       ' C00000: RAM y swap no coinciden
Private Const C_IGUAL As Long = 2779967      ' 3F6B2A: RAM y swap coinciden

Private mActivo As Boolean          ' hay un byte que seguir
Private mValor As Long              ' el byte
Private mDuenos As String           ' registros que lo guardan: " MDR AX "
Private mDirV As Long               ' direccion virtual del STORE (-1 ninguna)
Private mEnRam As Boolean           ' su pagina esta en la RAM con el byte
Private mEnSwap As Boolean          ' el swap ya tiene el byte
Private mEtapa As Long              ' ultima etapa alcanzada (0 = ninguna)
Private mDonde(1 To N_ETAPAS) As String
Private mCuando(1 To N_ETAPAS) As Long   ' direccion de la instruccion de cada etapa (-1 = RESET o Power)
Private mAhora As String

' =====================================================================
'  ENGANCHES
' =====================================================================
' Lo que hizo la micro-operacion: v = el dato (XFER, MEMREAD, MEMWRITE,
' IOREAD) y d = la direccion virtual del MAR (MEMREAD, MEMWRITE)
Public Sub RecorridoPaso(ByVal accion As String, ByVal a1 As String, ByVal a2 As String, _
                         ByVal v As Long, ByVal d As Long)
    Dim antes As String, vpn As Long
    If accion = "IOREAD" And v <> 0 Then
        If Not (mActivo And mEnRam And mEtapa >= 4 And mEtapa <= 6) Then
            Empezar v
            Exit Sub
        End If
    End If
    If Not mActivo Then Exit Sub
    antes = mDuenos
    Select Case accion
        Case "XFER"
            If Tiene(a1) Then
                Agregar a2
                If EsRegGeneral(a2) And mEtapa = 2 Then
                    Llegar 3, a2 & T(" <- MDR"), "S1 of IN copies the key from the MDR into " & a2
                End If
            Else
                Quitar a2
            End If

        Case "IOREAD"                          ' cola vacia (00h) u otra tecla, no seguida
            Quitar "MDR"

        Case "MEMREAD"
            Revisar
            If (d And &H1FF) = mDirV And v = mValor And mEnRam Then
                Agregar "MDR"
                If mEtapa = 7 Then
                    vpn = mDirV \ PAG_TAM
                    Llegar 8, "page " & vpn & T(" swap -> frame ") & TablaMarco(vpn) & T(" -> MDR"), _
                           "page " & vpn & " came back from the swap (page-in) and the read brings the key to the MDR"
                End If
            Else
                Quitar "MDR"
            End If

        Case "MEMWRITE"
            If Tiene("MDR") Then
                Guardar d
            Else
                Revisar
                If (d And &H1FF) = mDirV And mEnRam And v <> mValor Then
                    mEnRam = False
                    mAhora = HexH(CpuNum(R_PCINSTR)) & ": STORE puts " & HexH(v) & " at " & HexV(mDirV) & _
                             ": the key is no longer in RAM"
                End If
            End If
    End Select
    If mDuenos <> antes Or accion = "MEMREAD" Or accion = "MEMWRITE" Then PintarQuien
End Sub

' Una pagina sucia acaba de volver al swap: la victima de un fallo de
' pagina (expulsion) o, con RESET y Power, cada pagina con D = 1
Public Sub RecorridoWriteBack(ByVal vpn As Long, ByVal pfn As Long, ByVal expulsion As Boolean)
    Dim llevaba As Boolean
    If Not mActivo Or mDirV < 0 Then Exit Sub
    If mDirV \ PAG_TAM <> (vpn And 15) Then Exit Sub
    llevaba = mEnRam
    mEnSwap = (SwapLeer(mDirV) = mValor)
    If expulsion Then mEnRam = False           ' TablaQuitar va detras
    If llevaba And mEnSwap And mEtapa < 7 Then
        If expulsion Then
            Llegar 7, MmuPolitica() & " evicts page " & vpn & " (frame " & pfn & T(") -> swap ") & HexV(mDirV), _
                   "a page fault evicts the dirty page " & vpn & ": its write-back puts the key in the swap at " & HexV(mDirV)
        Else
            Llegar 7, "RESET/Power: page " & vpn & " (frame " & pfn & T(") -> swap ") & HexV(mDirV), _
                   "the dirty page " & vpn & " goes back to the swap before the RAM is cleared", False
        End If
        Destellar SwapCelda(mDirV), C_LLEGA
    End If
    PintarQuien
End Sub

' Final de AccesoReiniciar (LOAD, RESET, Power): los registros y los marcos
' 0-6 ya estan a cero; el swap se conserva
Public Sub RecorridoReinicio()
    If Not mActivo Then Exit Sub
    mDuenos = " "
    mEnRam = False
    If mEnSwap Then
        mAhora = "RESET/Power: CPU and RAM cleared; the key stays in the swap at " & HexV(mDirV)
    Else
        mAhora = "RESET/Power: CPU and RAM cleared; no copy of the key is left"
    End If
    PintarQuien
End Sub

' LOAD vacia el swap: no queda ningun byte que seguir
Public Sub RecorridoOlvidar()
    Dim k As Long
    mActivo = False
    mValor = 0
    mDuenos = " "
    mDirV = -1
    mEnRam = False
    mEnSwap = False
    mEtapa = 0
    For k = 1 To N_ETAPAS
        mDonde(k) = "": mCuando(k) = -1
    Next k
    mAhora = ""
    RecorridoPintar
End Sub

Public Sub RecorridoPintar()
    PintarByte
    PintarEtapas
    PintarQuien
End Sub

' =====================================================================
'  ETAPAS
' =====================================================================
' IN acaba de sacar la tecla v de la cola: empieza un recorrido
Private Sub Empezar(ByVal v As Long)
    Dim k As Long, cola As Long
    mActivo = True
    mValor = v And &HFF
    mDuenos = " MDR "
    mDirV = -1
    mEnRam = False
    mEnSwap = False
    mEtapa = 0
    For k = 1 To N_ETAPAS
        mDonde(k) = "": mCuando(k) = -1
    Next k
    cola = (TecladoCabeza() + KBD_TAM - 1) Mod KBD_TAM      ' IN ya avanzo la cabeza
    PintarByte
    Llegar 1, "queue " & HexH(KBD_BASE + cola) & " (I/O frame 7)", _
           "the key waited at " & HexH(KBD_BASE + cola) & ", the head of the keyboard queue"
    Destellar Sim().Range("KBD_BYTES").Cells(1, cola + 1).Resize(2), C_LLEGA
    Llegar 2, "IO_R port " & HexH(CpuNum(R_MAR)) & T(" -> MDR"), _
           "IN: En_KBD puts the key on the data bus and the MDR loads it"
End Sub

' STORE con el MDR que lleva el byte: d es la direccion virtual del MAR,
' ya traducida (y su pagina, presente) al terminar la micro-operacion
Private Sub Guardar(ByVal d As Long)
    Dim vpn As Long, pfn As Long, pa As Long, viejo As Long
    mDirV = d And &H1FF
    vpn = mDirV \ PAG_TAM
    pfn = TablaMarco(vpn)
    pa = MmuConsultar(mDirV)
    viejo = SwapLeer(mDirV)
    mEnRam = (pa >= 0)
    mEnSwap = (viejo = mValor)
    Llegar 4, "VA " & HexV(mDirV) & T(" -> PA ") & HexH(pa) & " (page " & vpn & ", frame " & pfn & ")", _
           "STORE: the MMU translates VA " & HexV(mDirV) & " to PA " & HexH(pa)
    Llegar 5, "RAM " & HexH(pa) & " (L1D write-through)", _
           "the L1D does not keep writes: the key reaches the RAM cell " & HexH(pa)
    Llegar 6, "page " & vpn & " D = " & IIf(TablaSucia(vpn), 1, 0) & ", swap " & HexV(mDirV) & " = " & HexH(viejo), _
           "only the RAM changed: the swap keeps " & HexH(viejo) & " at " & HexV(mDirV) & " until page " & vpn & " is written back"
    Destellar SwapCelda(mDirV), C_VIEJO
End Sub

' La etapa k se cumple ahora; enCpu = dentro de una instruccion (si no,
' RESET o Power)
Private Sub Llegar(ByVal k As Long, ByVal donde As String, ByVal ahora As String, _
                   Optional ByVal enCpu As Boolean = True)
    mEtapa = k
    mDonde(k) = donde
    If enCpu Then
        mCuando(k) = CpuNum(R_PCINSTR)
        mAhora = HexH(mCuando(k)) & ": " & ahora
    Else
        mCuando(k) = -1
        mAhora = "RESET/Power: " & ahora
    End If
    PintarEtapas
    PintarQuien
    If Animando() Then Pausa 0.3
End Sub

' Su pagina salio de la RAM limpia (sin write-back), o volvio (page-in)
Private Sub Revisar()
    Dim vpn As Long
    If mDirV < 0 Then Exit Sub
    vpn = mDirV \ PAG_TAM
    If Not TablaPresente(vpn) Then
        mEnRam = False
    ElseIf Not mEnRam And mEnSwap Then
        mEnRam = (MmuLeerVirtual(mDirV) = mValor)
    End If
End Sub

Private Function Tiene(ByVal reg As String) As Boolean
    Tiene = (InStr(mDuenos, " " & reg & " ") > 0)
End Function

Private Sub Agregar(ByVal reg As String)
    If Not Tiene(reg) Then mDuenos = mDuenos & reg & " "
End Sub

Private Sub Quitar(ByVal reg As String)
    mDuenos = Replace(mDuenos, " " & reg & " ", " ")
End Sub

' Con "Animar datos", la celda del mapa por la que pasa el byte, un
' momento resaltada (y, con "Seguir la accion", a la vista)
Private Sub Destellar(ByVal r As Range, ByVal relleno As Long)
    Dim c As Range, previos() As Long, k As Long
    If Not Animando() Then Exit Sub
    VistaSeguirRango r
    ReDim previos(1 To r.Cells.Count)
    For Each c In r.Cells
        k = k + 1
        previos(k) = c.Interior.Color
        c.Interior.Color = relleno
    Next c
    Pausa 0.35
    k = 0
    For Each c In r.Cells
        k = k + 1
        c.Interior.Color = previos(k)
    Next c
End Sub

' =====================================================================
'  PANEL
' =====================================================================
Private Sub PintarByte()
    Dim eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    If mActivo Then
        Sim().Range("RASTRO_BYTE").Value = HexH(mValor) & " '" & Chr$(mValor) & "'"
    Else
        Sim().Range("RASTRO_BYTE").Value = "waiting for IN"
    End If
    Application.EnableEvents = eventos
End Sub

' Las 8 etapas: las cumplidas en verde, la ultima en ambar
Private Sub PintarEtapas()
    Dim g As Range, k As Long, eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Set g = Sim().Range("RASTRO_ETAPAS")
    For k = 1 To N_ETAPAS
        If k <= mEtapa And Len(mDonde(k)) > 0 Then
            g.Cells(k, 9).Value = mDonde(k)
            g.Cells(k, 15).Value = HexH(mValor)
            g.Cells(k, 17).Value = IIf(k = mEtapa, "now", "done")
            g.Rows(k).Interior.Color = IIf(k = mEtapa, C_AHORA, C_HECHA)
            g.Rows(k).Font.Color = vbBlack
        Else
            g.Cells(k, 9).Value = ""
            g.Cells(k, 15).Value = ""
            g.Cells(k, 17).Value = ""
            g.Rows(k).Interior.Color = vbWhite
            g.Rows(k).Font.Color = C_TENUE
        End If
    Next k
    Application.EnableEvents = eventos
End Sub

' Quien tiene el byte, la RAM frente al swap y el ultimo paso
Private Sub PintarQuien()
    Dim s As String, regs As Variant, k As Long, pa As Long, vpn As Long, enRam As Long, enSwap As Long
    Dim compara As String, colorCompara As Long, eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    If mActivo Then
        regs = Split(Trim$(mDuenos), " ")
        For k = LBound(regs) To UBound(regs)
            If Len(regs(k)) > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & NombreDueno(CStr(regs(k)))
        Next k
        colorCompara = vbBlack
        If mDirV >= 0 Then
            vpn = mDirV \ PAG_TAM
            pa = MmuConsultar(mDirV)
            If mEnRam And pa >= 0 Then s = s & IIf(Len(s) > 0, " " & ChrW(183) & " ", "") & "RAM " & HexH(pa) & _
                                            " (page " & vpn & ", frame " & TablaMarco(vpn) & ")"
            If mEnSwap Then s = s & IIf(Len(s) > 0, " " & ChrW(183) & " ", "") & "swap " & HexV(mDirV)
            enSwap = SwapLeer(mDirV)
            If pa >= 0 Then
                enRam = MemRead(pa)
                compara = "RAM " & HexH(pa) & " = " & HexH(enRam) & " " & ChrW(183) & " swap " & HexV(mDirV) & " = " & HexH(enSwap)
                If enRam <> enSwap Then
                    compara = compara & "  differ: page " & vpn & " D = 1, not written back yet"
                    colorCompara = C_DISTINTO
                Else
                    compara = compara & "  same byte"
                    colorCompara = C_IGUAL
                End If
            Else
                compara = "page " & vpn & " not in RAM " & ChrW(183) & " swap " & HexV(mDirV) & " = " & HexH(enSwap)
            End If
        Else
            compara = "not stored in memory yet"
        End If
        If Len(s) = 0 Then s = "nobody: no copy of the key is left"
        Sim().Range("RASTRO_DUENOS").Value = s
        Sim().Range("RASTRO_AHORA").Value = mAhora
    Else
        Sim().Range("RASTRO_DUENOS").Value = ""
        compara = ""
        Sim().Range("RASTRO_AHORA").Value = "Type a key, then run a program with IN: Programa 5 takes it to the swap"
    End If
    With Sim().Range("RASTRO_COMPARA")
        .Value = compara
        .Font.Color = colorCompara
    End With
    Application.EnableEvents = eventos
End Sub

Private Function NombreDueno(ByVal reg As String) As String
    Select Case reg
        Case "REN1": NombreDueno = "TMP1"
        Case "REN2": NombreDueno = "TMP2"
        Case "IROP", "IRARG": NombreDueno = "IR"
        Case Else: NombreDueno = reg
    End Select
End Function

' =====================================================================
'  PRUEBAS
' =====================================================================
' "etapa 8 | 41h | AX REN1 CX | RAM 1 swap 1 | 00h 00h 00h 05h 05h 05h 13h 15h"
' (la instruccion de cada etapa; "--" sin cumplir, "RS" con RESET o Power)
Public Function Test_Recorrido() As String
    Dim k As Long, s As String
    For k = 1 To N_ETAPAS
        If k > mEtapa Or Len(mDonde(k)) = 0 Then
            s = s & " --"
        ElseIf mCuando(k) < 0 Then
            s = s & " RS"
        Else
            s = s & " " & HexH(mCuando(k))
        End If
    Next k
    Test_Recorrido = "etapa " & mEtapa & " | " & IIf(mActivo, HexH(mValor), "--") & " | " & Trim$(mDuenos) & _
                     " | RAM " & IIf(mEnRam, 1, 0) & " swap " & IIf(mEnSwap, 1, 0) & " |" & s
End Function

' El panel como se ve: byte || etapas (donde, byte, estado) || quien ||
' RAM frente a swap || ahora
Public Function Test_RecorridoPanel() As String
    Dim g As Range, k As Long, s As String
    Set g = Sim().Range("RASTRO_ETAPAS")
    For k = 1 To N_ETAPAS
        s = s & IIf(k > 1, " / ", "") & k & " " & g.Cells(k, 9).Text & " " & g.Cells(k, 15).Text & " " & g.Cells(k, 17).Text
    Next k
    Test_RecorridoPanel = Sim().Range("RASTRO_BYTE").Text & " || " & s & " || " & Sim().Range("RASTRO_DUENOS").Text & _
                          " || " & Sim().Range("RASTRO_COMPARA").Text & " || " & Sim().Range("RASTRO_AHORA").Text
End Function

' Ejecuta micro-operaciones, con o sin "Animar datos", hasta que el byte
' alcanza la etapa pedida, hasta HLT o hasta maxMicro. Devuelve lo mismo
' que Test_Correr con las micro-operaciones de esta llamada
Public Function Test_RecorridoHasta(ByVal etapa As Long, ByVal maxMicro As Long, ByVal animar As Boolean) As String
    Dim n As Long, animaba As Variant
    On Error GoTo fallo
    animaba = CpuGet(R_ANIMAR)
    CpuSet R_ANIMAR, animar
    Do While n < maxMicro And mEtapa < etapa
        If Not MicroPaso() Then Exit Do
        n = n + 1
        If CpuNum(R_HALT) = 1 Then Exit Do
    Loop
    CpuSet R_ANIMAR, animaba
    Test_RecorridoHasta = IIf(CpuNum(R_HALT) = 1, "HALT", "CORRIENDO") & " micro=" & n & _
                          " instr=" & CpuNum(R_INSTR) & " PC=" & HexH(CpuNum(R_PC))
    Exit Function
fallo:
    CpuSet R_ANIMAR, animaba
    Test_RecorridoHasta = "ERR " & Err.Number & " (" & Err.Source & "): " & Err.Description
End Function
