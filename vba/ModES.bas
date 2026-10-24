Attribute VB_Name = "ModES"
Option Explicit

' =====================================================================
'  ModES - dispositivos de E/S. Por ahora, el teclado (T25).
'
'  Teclado: cola circular de 8 bytes en el marco fijo de E/S (E0h-E7h),
'  como el bufer de teclado de la BIOS. Cada tecla entra como su codigo
'  ASCII; solo se aceptan los imprimibles (20h-7Eh). Los punteros son
'  registros del dispositivo, no bytes de RAM (mapa de memoria, T05), y
'  viven en la hoja oculta _ES:
'     B1  cabeza: indice (0-7) del byte mas antiguo, el proximo que sale
'     B2  cola: indice donde entra la proxima tecla
'     B3  bytes en la cola (0-8; con 8 esta llena)
'     B4  En_KBD: 1 mientras el buffer tri-estado del teclado pone la
'         cabeza en el bus de datos (IN, T27); 0 = alta impedancia (Z)
'  Los bytes que ya salieron siguen en la RAM, como en la BIOS: el panel
'  los muestra en gris, fuera de la cola.
'
'  Rutinas para IN (T27) y la consola (T44):
'    TecladoEncolar(ch) As Boolean   una tecla; False si la rechaza
'    TecladoEscribir(texto) As Long  varias teclas; devuelve cuantas entraron
'    TecladoDesencolar() As Long     el byte de la cabeza (00h si esta vacia)
'    TecladoCuenta, TecladoCabeza, TecladoCola, TecladoEstado
'    TecladoEnKbd(activo)            enciende o apaga el buffer tri-estado
'    TecladoVaciar                   LOAD y RESET (desde AccesoReiniciar)
'  Una tecla rechazada (cola llena, o fuera del ASCII imprimible) da un
'  destello en la cola, un pitido y el motivo en el panel (KBD_AVISO).
' =====================================================================

Public Const KBD_BASE As Long = &HE0    ' E0h-E7h: cola del teclado
Public Const KBD_TAM As Long = 8

Private Const HOJA_ES As String = "_ES"
Private Const C_OCUPADA As Long = 14282978   ' E2F0D9 verde claro: byte en la cola
Private Const C_DESTELLO As Long = 11389944  ' F8CBAD: tecla rechazada
Private Const C_GRIS As Long = 8355711       ' 7F7F7F: byte fuera de la cola
Private Const C_AVISO As Long = 192          ' C00000
Private Const C_BIEN As Long = 2779967       ' 3F6B2A verde de la zona de E/S

' False al reiniciarse el proyecto VBA: TecladoVaciar repinta el panel
Private mPintado As Boolean

' =====================================================================
'  COLA DEL TECLADO
' =====================================================================
' Encola una tecla (el primer caracter de ch). False si la rechaza.
Public Function TecladoEncolar(ByVal ch As String) As Boolean
    Dim motivo As String
    TecladoEncolar = Encolar(ch, motivo)
    If TecladoEncolar Then
        FijarAviso "", False
        TecladoPintar
    ElseIf Len(ch) > 0 Then
        TecladoRechazar Left$(ch, 1), motivo, 0
    End If
End Function

' Encola cada caracter del texto (el panel y la consola de T44) y devuelve
' cuantos entraron. Tras un rechazo sigue con los demas, y avisa una vez.
Public Function TecladoEscribir(ByVal texto As String) As Long
    Dim k As Long, n As Long, malas As Long, motivo As String, primera As String, motivo1 As String
    For k = 1 To Len(texto)
        If Encolar(Mid$(texto, k, 1), motivo) Then
            n = n + 1
        Else
            malas = malas + 1
            If malas = 1 Then primera = Mid$(texto, k, 1): motivo1 = motivo
        End If
    Next k
    If malas = 0 Then
        FijarAviso "", False
        TecladoPintar
    Else
        TecladoRechazar primera, motivo1, malas - 1
    End If
    TecladoEscribir = n
End Function

' Saca el byte de la cabeza (IN, T27). Con la cola vacia devuelve 00h.
Public Function TecladoDesencolar() As Long
    Dim n As Long, cabeza As Long
    n = TecladoCuenta()
    If n = 0 Then Exit Function
    cabeza = TecladoCabeza()
    TecladoDesencolar = MemRead(KBD_BASE + cabeza)
    RegistroFijar 1, (cabeza + 1) Mod KBD_TAM
    RegistroFijar 3, n - 1
    FijarAviso "", False
    TecladoPintar
End Function

Public Function TecladoCabeza() As Long
    TecladoCabeza = RegistroLeer(1)
End Function

Public Function TecladoCola() As Long
    TecladoCola = RegistroLeer(2)
End Function

Public Function TecladoCuenta() As Long
    TecladoCuenta = RegistroLeer(3)
End Function

' "H=1 T=4 N=3 | 42 43 44": cabeza, cola, cuenta y los bytes en espera,
' de la cabeza a la cola
Public Function TecladoEstado() As String
    Dim k As Long, s As String, cabeza As Long, n As Long
    cabeza = TecladoCabeza(): n = TecladoCuenta()
    s = "H=" & cabeza & " T=" & TecladoCola() & " N=" & n & " |"
    For k = 0 To n - 1
        s = s & " " & Hex2(MemRead(KBD_BASE + (cabeza + k) Mod KBD_TAM))
    Next k
    TecladoEstado = s
End Function

' Buffer tri-estado del teclado: activo mientras pone la cabeza en el bus
' de datos (IN, T27); si no, alta impedancia
Public Sub TecladoEnKbd(ByVal activo As Boolean)
    RegistroFijar 4, IIf(activo, 1, 0)
    TecladoPintar
End Sub

' LOAD y RESET (AccesoReiniciar): cola vacia, punteros a 0, buffer en Z y
' E0h-E7h a 00h. Si ya esta asi, no repinta nada.
Public Sub TecladoVaciar()
    Dim k As Long, limpio As Boolean
    limpio = mPintado And TecladoCuenta() = 0 And TecladoCabeza() = 0 And TecladoCola() = 0 And _
             RegistroLeer(4) = 0 And Len(CStr(Sim().Range("KBD_AVISO").Value)) = 0
    For k = 0 To KBD_TAM - 1
        If MemRead(KBD_BASE + k) <> 0 Then MemWrite KBD_BASE + k, 0: limpio = False
    Next k
    If limpio Then Exit Sub
    RegistroFijar 1, 0: RegistroFijar 2, 0: RegistroFijar 3, 0: RegistroFijar 4, 0
    FijarAviso "", False
    TecladoPintar
End Sub

' Pone la tecla en la cola, o devuelve en motivo por que no entra:
' "ASCII" (fuera de 20h-7Eh) o "LLENA"
Private Function Encolar(ByVal ch As String, ByRef motivo As String) As Boolean
    Dim codigo As Long, n As Long, cola As Long
    If Len(ch) = 0 Then Exit Function
    codigo = AscW(Left$(ch, 1)) And &HFFFF&
    If codigo < &H20 Or codigo > &H7E Then
        motivo = "ASCII"
        Exit Function
    End If
    n = TecladoCuenta()
    If n >= KBD_TAM Then
        motivo = "LLENA"
        Exit Function
    End If
    cola = TecladoCola()
    MemWrite KBD_BASE + cola, codigo
    RegistroFijar 2, (cola + 1) Mod KBD_TAM
    RegistroFijar 3, n + 1
    Encolar = True
End Function

' Respuesta visible a una tecla rechazada: destello en la cola, pitido y
' el motivo en el panel y en la barra de estado. otras = rechazadas despues
' de la primera, en el mismo texto.
Private Sub TecladoRechazar(ByVal ch As String, ByVal motivo As String, ByVal otras As Long)
    Dim aviso As String, txt As String
    If motivo = "LLENA" Then
        aviso = "Queue full (8 of 8): key '" & ch & "' rejected"
        txt = T("Teclado: la cola est~a llena (8 de 8) y la tecla '") & ch & "' no entra"
    Else
        aviso = "Key '" & ch & "' rejected: printable ASCII only (20h-7Eh)"
        txt = "Teclado: '" & ch & "' no es ASCII imprimible (20h-7Eh); tecla rechazada"
    End If
    If otras > 0 Then
        aviso = aviso & " (+" & otras & " more)"
        txt = txt & " (y " & otras & T(" m~as)")
    End If
    Application.EnableEvents = False
    Sim().Range("KBD_BYTES").Rows(1).Resize(2).Interior.Color = C_DESTELLO
    Application.EnableEvents = True
    Beep
    Espera 0.25
    TecladoPintar
    FijarAviso aviso, True
    Estado txt & ".", True
End Sub

' =====================================================================
'  PANEL
' =====================================================================
' Repinta el panel: los 8 bytes (caracter, hexadecimal y punteros), la
' cuenta, los punteros y el buffer tri-estado
Public Sub TecladoPintar()
    Dim r As Range, k As Long, v As Long, cabeza As Long, cola As Long, n As Long
    Dim enCola As Boolean, marca As String
    cabeza = TecladoCabeza(): cola = TecladoCola(): n = TecladoCuenta()
    Application.EnableEvents = False
    Set r = Sim().Range("KBD_BYTES")
    For k = 0 To KBD_TAM - 1
        v = MemRead(KBD_BASE + k)
        enCola = (((k - cabeza + KBD_TAM) Mod KBD_TAM) < n)
        ' el espacio se ve como un simbolo; lo no imprimible, vacio
        If v = &H20 Then
            r.Cells(1, k + 1).Value = ChrW(&H2423)
        ElseIf v > &H20 And v <= &H7E Then
            EscribirTexto r.Cells(1, k + 1), Chr$(v)
        Else
            r.Cells(1, k + 1).Value = ""
        End If
        EscribirTexto r.Cells(2, k + 1), Hex2(v)
        marca = ""
        If k = cabeza Then marca = "H"
        If k = cola Then marca = marca & "T"
        r.Cells(3, k + 1).Value = marca
        With r.Cells(1, k + 1).Resize(2)
            .Interior.Color = IIf(enCola, C_OCUPADA, vbWhite)
            .Font.Color = IIf(enCola, vbBlack, C_GRIS)
        End With
    Next k
    EscribirTexto Sim().Range("KBD_N"), n & " / " & KBD_TAM
    If n = KBD_TAM Then
        Sim().Range("KBD_ESTADO").Value = "FULL"
    ElseIf n = 0 Then
        Sim().Range("KBD_ESTADO").Value = "EMPTY"
    Else
        Sim().Range("KBD_ESTADO").Value = ""
    End If
    Sim().Range("KBD_PUNTEROS").Value = "Head " & HexH(KBD_BASE + cabeza) & " (" & cabeza & ")   Tail " & _
                                        HexH(KBD_BASE + cola) & " (" & cola & ")   " & n & " waiting"
    If RegistroLeer(4) = 1 Then
        Sim().Range("KBD_BUFFER").Value = "Tri-state buffer: En_KBD = 1, drives the data bus"
    Else
        Sim().Range("KBD_BUFFER").Value = "Tri-state buffer: En_KBD = 0, Z (off the data bus)"
    End If
    Application.EnableEvents = True
    mPintado = True
End Sub

Private Sub FijarAviso(ByVal texto As String, ByVal esError As Boolean)
    Application.EnableEvents = False
    With Sim().Range("KBD_AVISO")
        .Value = texto
        .Font.Color = IIf(esError, C_AVISO, C_BIEN)
    End With
    Application.EnableEvents = True
End Sub

' =====================================================================
'  REGISTROS DEL DISPOSITIVO (hoja _ES, columna B)
' =====================================================================
Private Function RegistroLeer(ByVal fila As Long) As Long
    RegistroLeer = CLng(Val(CStr(Hoja(HOJA_ES).Cells(fila, 2).Value)))
End Function

Private Sub RegistroFijar(ByVal fila As Long, ByVal v As Long)
    Hoja(HOJA_ES).Cells(fila, 2).Value = v
End Sub

' =====================================================================
'  API DE PRUEBAS
' =====================================================================
' Lo que muestra el panel: cada byte con "+" si esta en la cola, los
' punteros (H cabeza, T cola, "." ninguno), la cuenta y el estado:
'   "A+ B+ C+ . . . . . | H . . T . . . . | 3 / 8 |"
Public Function Test_TecladoPanel() As String
    Dim r As Range, k As Long, s As String, p As String, ch As String
    Set r = Sim().Range("KBD_BYTES")
    For k = 1 To KBD_TAM
        ch = r.Cells(1, k).Text
        If Len(ch) = 0 Then ch = "."
        s = s & ch & IIf(r.Cells(1, k).Interior.Color = C_OCUPADA, "+", "") & " "
        If Len(r.Cells(3, k).Text) = 0 Then p = p & ". " Else p = p & r.Cells(3, k).Text & " "
    Next k
    Test_TecladoPanel = s & "| " & p & "| " & Sim().Range("KBD_N").Text & " | " & Sim().Range("KBD_ESTADO").Text
End Function
