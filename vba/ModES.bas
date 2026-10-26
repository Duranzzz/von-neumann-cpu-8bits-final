Attribute VB_Name = "ModES"
Option Explicit

' =====================================================================
'  ModES - dispositivos de E/S: el teclado (T25) y el LCD 8x1 (T26).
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
'
'  Teclado en pantalla (T51): 37 formas KEY_A-KEY_Z, KEY_0-KEY_9 y
'  KEY_SPACE bajo el LCD, todas con la macro Btn_Tecla. Cada clic encola el
'  byte ASCII de su tecla con TecladoEncolar, como la celda Type y TECLA:
'    Btn_Tecla                       la macro de las teclas (Application.Caller)
'    TeclaCaracter(nombreForma)      "A"-"Z", "0"-"9", " " o "" si no es tecla
'    TeclaPulsar(nombreForma)        encola la tecla; False si la rechaza
'
'  LCD 8x1 (T26): una linea de 8 caracteres que muestra el bufer de video,
'  E8h-EFh en el marco fijo de E/S. Como un HD44780, cada byte que toma el
'  latch queda en la posicion del cursor, y el cursor avanza y vuelve a
'  E8h tras EFh. La pantalla solo cambia cuando cambia el bufer: con el
'  latch cerrado conserva lo que tiene aunque el bus lleve otros datos.
'  Registros del dispositivo, tambien en _ES:
'     B5  cursor: indice (0-7) donde se escribira el proximo byte
'     B6  Ld_LCD: 1 mientras el latch toma el dato del bus (OUT, T27)
'  Rutinas para OUT (T27) y la consola (T44):
'    LcdEscribir(v)                  el latch toma v: va al cursor, que avanza
'    LcdEscribirTexto(texto) As Long cada caracter con LcdEscribir
'    LcdLd(activo)                   la senal Ld_LCD en el panel
'    LcdTexto, LcdLeer(pos), LcdCursor, LcdEstado    lo que hay en pantalla
'    LcdVaciar                       LOAD y RESET (desde AccesoReiniciar)
'    LcdPintar                       repinta el panel (bufer cambiado a mano)
'  IN y OUT (T27) encienden En_KBD y Ld_LCD durante su ciclo de E/S;
'  EsReposo, al empezar cada micro-operacion, los vuelve a 0.
'  En pantalla, 00h es una posicion vacia y lo que no es ASCII imprimible
'  se ve como un bloque.
' =====================================================================

Public Const KBD_BASE As Long = &HE0    ' E0h-E7h: cola del teclado
Public Const KBD_TAM As Long = 8
Public Const LCD_BASE As Long = &HE8    ' E8h-EFh: bufer de video del LCD
Public Const LCD_TAM As Long = 8

Private Const HOJA_ES As String = "_ES"
Private Const C_OCUPADA As Long = 14282978   ' E2F0D9 verde claro: byte en la cola
Private Const C_DESTELLO As Long = 11389944  ' F8CBAD: tecla rechazada
Private Const C_GRIS As Long = 8355711       ' 7F7F7F: byte fuera de la cola
Private Const C_AVISO As Long = 192          ' C00000
Private Const C_BIEN As Long = 2779967       ' 3F6B2A verde de la zona de E/S
Private Const C_LD_ON As Long = 3243501      ' ED7D31 naranja, como un bus activo
Private Const C_LD_OFF As Long = 15921906    ' F2F2F2

' False al reiniciarse el proyecto VBA: TecladoVaciar repinta el panel
Private mPintado As Boolean
Private mLcdPintado As Boolean                ' lo mismo para el LCD (LcdVaciar)
' la forma que Btn_Tecla tomara por Application.Caller en una prueba (T51)
Private mCallerPrueba As String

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

' =====================================================================
'  TECLADO EN PANTALLA (T51)
' =====================================================================
' La macro de las 37 teclas: Application.Caller es el nombre de la forma
' pulsada. Una prueba puede fijarlo antes con Test_TeclaCaller
Public Sub Btn_Tecla()
    Dim nombreForma As String
    If Len(mCallerPrueba) > 0 Then
        nombreForma = mCallerPrueba
        mCallerPrueba = ""
    Else
        On Error Resume Next
        nombreForma = CStr(Application.Caller)
        On Error GoTo 0
    End If
    TeclaPulsar nombreForma
End Sub

' El caracter de la tecla KEY_<tecla>: "A"-"Z", "0"-"9" o " " (KEY_SPACE);
' "" si la forma no es una tecla
Public Function TeclaCaracter(ByVal nombreForma As String) As String
    Dim k As String
    If Left$(nombreForma, 4) <> "KEY_" Then Exit Function
    k = Mid$(nombreForma, 5)
    If k = "SPACE" Then
        TeclaCaracter = " "
    ElseIf k Like "[A-Z]" Or k Like "[0-9]" Then
        TeclaCaracter = k
    End If
End Function

' Pulsa la tecla de la forma: su byte entra en la cola por TecladoEncolar,
' que con la cola llena la rechaza a la vista. False si no entra
Public Function TeclaPulsar(ByVal nombreForma As String) As Boolean
    Dim ch As String
    ch = TeclaCaracter(nombreForma)
    If Len(ch) > 0 Then TeclaPulsar = TecladoEncolar(ch)
End Function

' =====================================================================
'  LCD 8x1 (T26)
' =====================================================================
' El latch toma el byte v: queda en el bufer, en la posicion del cursor,
' y el cursor avanza (tras EFh vuelve a E8h). Es lo que hara OUT [LCD]
Public Sub LcdEscribir(ByVal v As Long)
    Dim pos As Long, eventos As Boolean, nota As String
    v = v And &HFF
    pos = LcdCursor()
    MemWrite LCD_BASE + pos, v
    RegistroFijar 5, (pos + 1) Mod LCD_TAM
    LcdPintar
    If v >= &H20 And v <= &H7E Then
        nota = " ('" & Chr$(v) & "')"
    ElseIf v = 0 Then
        nota = " (blank)"
    Else
        nota = " (not printable)"
    End If
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Sim().Range("LCD_ULTIMO").Value = "Wrote " & HexH(v) & nota & " at " & HexH(LCD_BASE + pos) & _
                                      "; cursor now at " & HexH(LCD_BASE + LcdCursor())
    Application.EnableEvents = eventos
End Sub

' Escribe cada caracter del texto en el LCD y devuelve cuantos escribio
Public Function LcdEscribirTexto(ByVal texto As String) As Long
    Dim k As Long
    For k = 1 To Len(texto)
        LcdEscribir AscW(Mid$(texto, k, 1)) And &HFF
    Next k
    LcdEscribirTexto = Len(texto)
End Function

' Senal Ld_LCD: 1 mientras el latch toma el dato del bus de datos (OUT,
' T27); con 0, la pantalla conserva su contenido
Public Sub LcdLd(ByVal activo As Boolean)
    RegistroFijar 6, IIf(activo, 1, 0)
    LcdPintarLd
End Sub

' Las 8 posiciones de la pantalla, de E8h a EFh: "IJCDEFGH" (00h = espacio)
Public Function LcdTexto() As String
    Dim k As Long, ch As String
    For k = 0 To LCD_TAM - 1
        ch = LcdCaracter(MemRead(LCD_BASE + k))
        If Len(ch) = 0 Then ch = " "
        LcdTexto = LcdTexto & ch
    Next k
End Function

Public Function LcdLeer(ByVal pos As Long) As Long
    LcdLeer = MemRead(LCD_BASE + (pos And 7))
End Function

Public Function LcdCursor() As Long
    LcdCursor = RegistroLeer(5)
End Function

' "C=2 Ld=0 | 49 4A 43 44 45 46 47 48 | IJCDEFGH": cursor, latch, el bufer
' y la pantalla
Public Function LcdEstado() As String
    Dim k As Long, s As String
    For k = 0 To LCD_TAM - 1
        s = s & " " & Hex2(LcdLeer(k))
    Next k
    LcdEstado = "C=" & LcdCursor() & " Ld=" & RegistroLeer(6) & " |" & s & " | " & LcdTexto()
End Function

' LOAD y RESET (AccesoReiniciar): E8h-EFh a 00h, cursor en E8h y latch
' cerrado. Si ya esta asi, no repinta nada.
Public Sub LcdVaciar()
    Dim k As Long, limpio As Boolean, eventos As Boolean
    limpio = mLcdPintado And LcdCursor() = 0 And RegistroLeer(6) = 0 And _
             Len(CStr(Sim().Range("LCD_ULTIMO").Value)) = 0
    For k = 0 To LCD_TAM - 1
        If MemRead(LCD_BASE + k) <> 0 Then MemWrite LCD_BASE + k, 0: limpio = False
    Next k
    If limpio Then Exit Sub
    RegistroFijar 5, 0: RegistroFijar 6, 0
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Sim().Range("LCD_ULTIMO").Value = ""
    Application.EnableEvents = eventos
    LcdPintar
End Sub

' Repinta el panel del LCD: la pantalla, el bufer en hexadecimal, el
' cursor y el latch
Public Sub LcdPintar()
    Dim r As Range, k As Long, v As Long, pos As Long, eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    pos = LcdCursor()
    Set r = Sim().Range("LCD_BYTES")
    For k = 0 To LCD_TAM - 1
        v = MemRead(LCD_BASE + k)
        EscribirTexto Sim().Range("LCD_PANTALLA").Cells(1, k + 1), LcdCaracter(v)
        EscribirTexto r.Cells(1, k + 1), Hex2(v)
        r.Cells(2, k + 1).Value = IIf(k = pos, ChrW(&H25B2), "")      ' triangulo bajo el cursor
    Next k
    EscribirTexto Sim().Range("LCD_CURSOR"), HexH(LCD_BASE + pos)
    Application.EnableEvents = eventos
    LcdPintarLd
    mLcdPintado = True
End Sub

Private Sub LcdPintarLd()
    Dim activo As Boolean, eventos As Boolean
    activo = (RegistroLeer(6) = 1)
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    With Sim().Range("LCD_LD")
        .Value = "Ld_LCD" & vbLf & IIf(activo, "1", "0")
        .Interior.Color = IIf(activo, C_LD_ON, C_LD_OFF)
        .Font.Color = IIf(activo, vbWhite, C_GRIS)
    End With
    If activo Then
        Sim().Range("LCD_LATCH").Value = "Latch open (Ld_LCD = 1): the byte on the data bus goes to the cursor"
    Else
        Sim().Range("LCD_LATCH").Value = "Latch closed (Ld_LCD = 0): the screen keeps its contents"
    End If
    Application.EnableEvents = eventos
End Sub

' Lo que la pantalla muestra para el byte v: el caracter ASCII imprimible,
' nada si es 00h (posicion vacia) y un bloque para lo demas
Private Function LcdCaracter(ByVal v As Long) As String
    If v >= &H20 And v <= &H7E Then
        LcdCaracter = Chr$(v)
    ElseIf v <> 0 Then
        LcdCaracter = ChrW(&H2592)
    End If
End Function

' Al empezar cada micro-operacion (MicroEjecutar): En_KBD y Ld_LCD vuelven
' a 0, como los demas buffers del bus. Si ya estan asi, no repinta nada
Public Sub EsReposo()
    If RegistroLeer(4) = 1 Then TecladoEnKbd False
    If RegistroLeer(6) = 1 Then LcdLd False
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
' La forma que el proximo Btn_Tecla tomara como Application.Caller: asi una
' prueba ejecuta la macro asignada a una tecla sin el raton (T51)
Public Sub Test_TeclaCaller(ByVal nombreForma As String)
    mCallerPrueba = nombreForma
End Sub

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

' Lo que muestra el panel del LCD: la pantalla ("." = vacia), el cursor
' ("^" bajo su posicion), su direccion y el latch:
'   "H O L A . . . . | . . . . ^ . . . | ECh | Ld_LCD 0"
Public Function Test_LcdPanel() As String
    Dim k As Long, s As String, p As String, ch As String
    For k = 1 To LCD_TAM
        ch = Sim().Range("LCD_PANTALLA").Cells(1, k).Text
        If Len(ch) = 0 Then ch = "."
        s = s & ch & " "
        If Len(Sim().Range("LCD_BYTES").Cells(2, k).Text) = 0 Then p = p & ". " Else p = p & "^ "
    Next k
    Test_LcdPanel = s & "| " & p & "| " & Sim().Range("LCD_CURSOR").Text & " | " & _
                    Replace(Sim().Range("LCD_LD").Text, vbLf, " ")
End Function
