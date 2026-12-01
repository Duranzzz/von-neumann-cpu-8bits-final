Attribute VB_Name = "ModInterfaz"
Option Explicit

' =====================================================================
'  ModInterfaz - controles de la hoja Simulador.
'
'    LOAD        ensambla el programa del editor y lo carga en memoria
'    STEP        avanza UNA micro-operacion (un pulso de reloj)
'    STEP INSTR  avanza hasta terminar la instruccion en curso
'    RUN         ejecucion continua; la velocidad la marca el deslizador
'    PAUSE       detiene RUN al terminar la micro-operacion en curso
'    RESET       registros y PC a cero (la memoria se conserva)
'    POWER       enciende o apaga el simulador (T53)
'
'  Todos los puntos de entrada atrapan sus errores: un error sin manejar
'  abriria el depurador y dejaria la hoja bloqueada.
'
'  Power (T53). El libro se abre encendido. Apagar es un apagado ordenado:
'  con un RUN o un STEP INSTR en marcha, la CPU se detiene al acabar la
'  micro-operacion en curso y entonces se apaga; el apagado sustituye al
'  boton que hubiera pendiente y ningun otro lo sustituye a el. Al apagar,
'  como RESET, las paginas con D = 1 vuelven al swap y despues la CPU, la
'  RAM (marcos 0-6), las caches, la MMU, el teclado y el LCD quedan a cero.
'  Lo que esta en el disco (el swap y el catalogo) se conserva, y tambien
'  el editor, el programa elegido y la vista. Encender es un arranque en
'  frio, igual que RESET: el swap conserva el programa, que STEP o RUN
'  ejecutan desde el PC 0. Apagado, no hacen nada LOAD, STEP, STEP INSTR,
'  RUN, RESET, los Load del catalogo y del programa, Assemble & Run, el
'  teclado ni la edicion de la matriz, ni sus ordenes de la consola; avisan
'  de que hay que encender. Siguen funcionando Power, las vistas, el
'  editor, New, Open, Verify, Save, Delete, Restore examples, Confirm y
'  Cancel, los formatos y las ordenes de consulta.
'
'  Un boton pulsado mientras corre un RUN o un STEP INSTR pide la pausa y
'  queda pendiente: se ejecuta solo en cuanto la CPU se detiene, al acabar la
'  micro-operacion en curso. R_CORRIENDO dice que la CPU corre, pero solo
'  mEnMarcha sabe si el bucle sigue vivo: si VBA se detuvo a mitad (p. ej.
'  con Esc), la marca queda huerfana y el siguiente boton la limpia.
' =====================================================================

Private Const MAX_MICRO_RUN As Long = 20000

' colores del boton Power (BGR)
Private Const C_POWER_ON As Long = 3506772      ' 548235 verde: encendido
Private Const C_POWER_OFF As Long = 8355711     ' 7F7F7F gris: apagado

Private mEnMarcha As Boolean        ' un bucle de RUN o STEP INSTR vivo en esta sesion de VBA
Private mPendiente As String        ' macro pulsada durante ese bucle
Private mPendienteArg As String     ' y su argumento (las ordenes de la consola)

' =====================================================================
'  BOTONES
' =====================================================================
Public Sub Btn_Load()
    On Error GoTo fallo
    If Apagado("LOAD") Then Exit Sub
    If Ocupado("Btn_Load") Then Exit Sub
    ' un programa recien elegido en el catalogo se carga como con su Load
    If CpuNum(R_ELEGIDO) = 1 Then
        CatalogoCargar CStr(Sim().Range("EJEMPLO_SEL").Value)
        Exit Sub
    End If
    Application.ScreenUpdating = False
    CpuReset
    AccesoReiniciar
    LogLimpiar
    Ensamblar
    VistaInicial
    Application.ScreenUpdating = True
    Exit Sub
fallo:
    ErrorInterno "LOAD"
End Sub

Public Sub Btn_Step()
    On Error GoTo fallo
    If Apagado("STEP") Then Exit Sub
    If Ocupado("Btn_Step") Then Exit Sub
    MicroPaso
    Exit Sub
fallo:
    ErrorInterno "STEP"
End Sub

Public Sub Btn_StepInstr()
    On Error GoTo fallo
    If Apagado("STEP INSTR") Then Exit Sub
    If Ocupado("Btn_StepInstr") Then Exit Sub
    CpuSet R_CORRIENDO, 1
    CpuSet R_PAUSA, 0
    mEnMarcha = True
    Do
        If Not MicroPaso() Then Exit Do
        If CpuNum(R_HALT) = 1 Then Exit Do          ' HLT o colision de buses (T15): se conserva su aviso
        If EnFrontera() Then Exit Do
        If CpuNum(R_PAUSA) = 1 Then Exit Do
        EsperaEntreMicros
    Loop
    BucleTerminado True
    Exit Sub
fallo:
    ErrorInterno "STEP INSTR"
    BucleTerminado False
End Sub

Public Sub Btn_Run()
    Dim n As Long
    On Error GoTo fallo
    If Apagado("RUN") Then Exit Sub
    If CpuEnMarcha() Then Exit Sub
    CpuSet R_CORRIENDO, 1
    CpuSet R_PAUSA, 0
    mEnMarcha = True
    Estado T("Ejecutando... (PAUSE para detener)")
    Do
        If Not MicroPaso() Then Exit Do
        n = n + 1
        If CpuNum(R_HALT) = 1 Then Exit Do
        If n >= MAX_MICRO_RUN Then
            Estado T("RUN detenido tras ") & n & T(" ciclos: ~?el programa tiene un bucle infinito?"), True
            Exit Do
        End If
        EsperaEntreMicros
        If CpuNum(R_PAUSA) = 1 Then
            Estado T("En pausa. STEP para avanzar paso a paso, RUN para continuar.")
            Exit Do
        End If
    Loop
    BucleTerminado True
    Exit Sub
fallo:
    ErrorInterno "RUN"
    BucleTerminado False
End Sub

Public Sub Btn_Pause()
    CpuSet R_PAUSA, 1
End Sub

Public Sub Btn_Reset()
    On Error GoTo fallo
    If Apagado("RESET") Then Exit Sub
    If Ocupado("Btn_Reset") Then Exit Sub
    PulsoReset True
    Application.ScreenUpdating = False
    CpuReset
    AccesoReiniciar
    LogLimpiar
    VistaInicial
    BusResetLinea False
    Application.ScreenUpdating = True
    Estado T("RESET: registros y PC a cero. Las p~aginas modificadas vuelven al swap, que conserva el programa, y los marcos 0-6 quedan a 00h (LOAD recarga el programa).")
    Exit Sub
fallo:
    BusResetLinea False
    ErrorInterno "RESET"
End Sub

' La linea RST del bus de control (EF-11): se activa al empezar un RESET o un
' encendido o apagado y la suelta quien llama al terminar. Con "Animar datos"
' se deja ver un instante antes de reiniciar.
Private Sub PulsoReset(ByVal activa As Boolean)
    BusResetLinea activa
    If activa And Animando() Then Pausa 0.3
End Sub

' --- catalogo del disco (T28): los botones del panel; el programa elegido
'     es EJEMPLO_SEL y el nombre para guardar, CATALOGO_NOMBRE ---
Public Sub Btn_CatAbrir()
    On Error GoTo fallo
    If Ocupado("Btn_CatAbrir") Then Exit Sub
    CatalogoAbrir CStr(Sim().Range("EJEMPLO_SEL").Value)
    Exit Sub
fallo:
    ErrorInterno "Open"
End Sub

Public Sub Btn_CatVerificar()
    On Error GoTo fallo
    If Ocupado("Btn_CatVerificar") Then Exit Sub
    CatalogoVerificar
    Exit Sub
fallo:
    ErrorInterno "Verify"
End Sub

Public Sub Btn_CatCargar()
    On Error GoTo fallo
    If Apagado("Load") Then Exit Sub
    If Ocupado("Btn_CatCargar") Then Exit Sub
    CatalogoCargar CStr(Sim().Range("EJEMPLO_SEL").Value)
    Exit Sub
fallo:
    ErrorInterno "Load"
End Sub

Public Sub Btn_CatGuardar()
    On Error GoTo fallo
    If Ocupado("Btn_CatGuardar") Then Exit Sub
    CatalogoGuardar CStr(Sim().Range("CATALOGO_NOMBRE").Value)
    Exit Sub
fallo:
    ErrorInterno "Save"
End Sub

' --- editor CRUD (EF-19): New, Delete, Restore examples, la pregunta en
'     la hoja (Confirm / Cancel) y Assemble & Run ---
Public Sub Btn_CatNuevo()
    On Error GoTo fallo
    If Ocupado("Btn_CatNuevo") Then Exit Sub
    CatalogoNuevo
    Exit Sub
fallo:
    ErrorInterno "New"
End Sub

Public Sub Btn_CatBorrar()
    On Error GoTo fallo
    If Ocupado("Btn_CatBorrar") Then Exit Sub
    CatalogoBorrar CStr(Sim().Range("EJEMPLO_SEL").Value)
    Exit Sub
fallo:
    ErrorInterno "Delete"
End Sub

Public Sub Btn_CatRestaurar()
    On Error GoTo fallo
    If Ocupado("Btn_CatRestaurar") Then Exit Sub
    CatalogoRestaurar
    Exit Sub
fallo:
    ErrorInterno "Restore examples"
End Sub

Public Sub Btn_CatConfirmar()
    On Error GoTo fallo
    If Ocupado("Btn_CatConfirmar") Then Exit Sub
    CatalogoConfirmar
    Exit Sub
fallo:
    ErrorInterno "Confirm"
End Sub

Public Sub Btn_CatCancelar()
    On Error GoTo fallo
    If Ocupado("Btn_CatCancelar") Then Exit Sub
    CatalogoCancelar
    Exit Sub
fallo:
    ErrorInterno "Cancel"
End Sub

' Assemble & Run: ensambla el editor, lo carga y pone el RUN en marcha en
' un clic. Con un error de ensamblado no carga nada y marca la linea
Public Sub Btn_CatEnsamblarCorrer()
    On Error GoTo fallo
    If Apagado("Assemble & Run") Then Exit Sub
    If Ocupado("Btn_CatEnsamblarCorrer") Then Exit Sub
    If Left$(CatalogoEnsamblarEditor(), 2) <> "OK" Then Exit Sub
    Btn_Run
    Exit Sub
fallo:
    ErrorInterno "Assemble & Run"
End Sub

Public Sub Btn_Ejemplo()
    On Error GoTo fallo
    If Apagado("Load") Then Exit Sub
    If Ocupado("Btn_Ejemplo") Then Exit Sub
    EjemploCargar CStr(Sim().Range("EJEMPLO_SEL").Value)
    CatalogoMarcarEditor False         ' el editor tiene el elegido, sin cambios (EF-19)
    Btn_Load
    Exit Sub
fallo:
    ErrorInterno "Cargar ejemplo"
End Sub

' Al mover el deslizador de velocidad
Public Sub Btn_Velocidad()
    FijarTexto "LBL_VELOC", "Velocidad " & CpuNum(R_VELOC) & "/10"
End Sub

' --- Power (T53): el contrato esta en la cabecera del modulo ---
Public Sub Btn_Power()
    On Error GoTo fallo
    If SimEncendido() And CpuEnMarcha() Then
        ' apagado ordenado: al acabar la micro-operacion en curso
        CpuPedirParada "Btn_Power"
        Estado T("Apagando: la CPU se detiene al acabar la micro-operaci~on en curso y despu~es se apaga.")
        Exit Sub
    End If
    If SimEncendido() Then Apagar Else Encender
    Exit Sub
fallo:
    ErrorInterno "Power"
End Sub

' True mientras el simulador esta encendido
Public Function SimEncendido() As Boolean
    SimEncendido = (CpuNum(R_ENCENDIDO) = 1)
End Function

' Apagado, un mando que cambia la CPU no hace nada y lo dice
Private Function Apagado(ByVal mando As String) As Boolean
    If SimEncendido() Then Exit Function
    Estado T("Simulador apagado: ") & mando & T(" no hace nada. Pulsa Power para encenderlo.")
    Apagado = True
End Function

Private Sub Apagar()
    PulsoReset True                    ' RST durante el apagado (EF-11)
    Application.ScreenUpdating = False
    CpuSet R_ENCENDIDO, 0
    CpuSet R_CORRIENDO, 0
    CpuSet R_PAUSA, 0
    mEnMarcha = False
    mPendiente = "": mPendienteArg = ""
    CpuReset
    AccesoReiniciar                    ' write-back de las paginas con D = 1 y todo a cero
    LogLimpiar
    VistaInicial                       ' termina con PowerPintar: OFF
    BusResetLinea False
    Application.ScreenUpdating = True
    Estado T("Apagado: las p~aginas modificadas volvieron al swap; la CPU, la RAM, las cach~es, el teclado y el LCD quedan a cero. El swap y el cat~alogo se conservan.")
End Sub

Private Sub Encender()
    PulsoReset True                    ' RST durante el arranque (EF-11)
    Application.ScreenUpdating = False
    CpuSet R_ENCENDIDO, 1
    CpuSet R_CORRIENDO, 0
    CpuSet R_PAUSA, 0
    CpuReset
    AccesoReiniciar
    LogLimpiar
    VistaInicial
    BusResetLinea False
    Application.ScreenUpdating = True
    Estado T("Encendido: arranque en fr~io, como RESET. El swap conserva el programa: STEP o RUN lo ejecutan desde el PC 0; LOAD lo vuelve a cargar.")
End Sub

' El boton Power y, apagado, el Sequencer, el reloj y la narracion
Public Sub PowerPintar()
    Dim encendido As Boolean, texto As String
    encendido = SimEncendido()
    texto = IIf(encendido, "Power: ON", "Power: OFF")
    With Forma("BTN_POWER")
        ' solo si cambia: VistaInicial lo llama en cada LOAD y RESET
        If .TextFrame2.TextRange.Text <> texto Then
            .Fill.ForeColor.RGB = IIf(encendido, C_POWER_ON, C_POWER_OFF)
            .TextFrame2.TextRange.Text = texto
        End If
    End With
    If encendido Then Exit Sub
    FijarTexto "SEC_TXT", "OFF"
    FijarTexto "VAL_RELOJ", "OFF"
    Narrar T("Apagado. Power lo enciende. Mientras, se pueden editar programas, usar Open, Verify y Save as del cat~alogo y cambiar de vista.")
End Sub

' =====================================================================
'  AUXILIARES
' =====================================================================
Private Sub EsperaEntreMicros()
    If Animando() Then Pausa 0.25 Else Pausa 0.04
End Sub

' Si un RUN o un STEP INSTR esta en marcha, pide la pausa y deja el boton
' pendiente para cuando la CPU se detenga. Una marca de RUN sin bucle vivo
' se limpia y el boton funciona
Private Function Ocupado(ByVal boton As String) As Boolean
    If CpuNum(R_CORRIENDO) <> 1 Then Exit Function
    If Not mEnMarcha Then
        CpuSet R_CORRIENDO, 0
        CpuSet R_PAUSA, 0
        Exit Function
    End If
    CpuPedirParada boton
    Ocupado = True
End Function

' La CPU corre de verdad: un bucle de RUN o STEP INSTR vivo en esta sesion
Public Function CpuEnMarcha() As Boolean
    CpuEnMarcha = mEnMarcha And CpuNum(R_CORRIENDO) = 1
End Function

' Pide parar el bucle en marcha y deja una macro (con su argumento, para la
' consola) que se ejecuta en cuanto se detiene
Public Sub CpuPedirParada(ByVal macro As String, Optional ByVal arg As String = "")
    CpuSet R_PAUSA, 1
    ' un apagado pendiente (T53) no lo sustituye ningun otro boton
    If mPendiente = "Btn_Power" And macro <> "Btn_Power" Then
        Estado T("Apagando: la CPU se detiene al acabar la micro-operaci~on en curso y despu~es se apaga.")
        Exit Sub
    End If
    mPendiente = macro
    mPendienteArg = arg
    Estado T("Deteniendo la CPU al acabar la micro-operaci~on en curso...")
End Sub

' Fin de un bucle de RUN o STEP INSTR: la CPU queda parada y, si se pulso un
' boton mientras corria, se ejecuta ahora (no tras un error)
Private Sub BucleTerminado(ByVal conPendiente As Boolean)
    Dim m As String, a As String
    CpuSet R_CORRIENDO, 0
    mEnMarcha = False
    m = mPendiente: a = mPendienteArg
    mPendiente = "": mPendienteArg = ""
    If Not conPendiente Or Len(m) = 0 Then Exit Sub
    If Len(a) > 0 Then Application.Run m, a Else Application.Run m
End Sub

' Pruebas: un bucle de RUN vivo (True) y su final (False), para probar un
' boton pulsado mientras corre
Public Sub Test_RunVivo(ByVal vivo As Boolean)
    If vivo Then
        CpuSet R_CORRIENDO, 1
        CpuSet R_PAUSA, 0
        mEnMarcha = True
    Else
        BucleTerminado True
    End If
End Sub

Private Sub ErrorInterno(ByVal donde As String)
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Estado "Error interno en " & donde & ": " & Err.Description, True
End Sub

' Deja el diagrama en el estado de "listo para empezar"
Public Sub VistaInicial()
    ApagarRutas
    AluSenalesReposo
    ControlReiniciar                   ' micro-palabra a cero (ModControl)
    FaseMostrar ""
    FijarTexto "SEC_TXT", "READY"
    Hoja(HOJA_MICRO).Range("A2:F41").ClearContents
    CpuSet R_NMICRO, 0
    CpuSet R_MICRO, 0
    MicroListaMostrar
    MicroTitulo T("Microprogram (pulsa STEP)")
    DecodLimpiar
    CpuSet R_ULTMEM, -1
    MemPintarTodo
    MemMarcarPC 0
    MemVentanaResaltar ""
    PrimitivaMostrar "", ""
    EditorResaltar MemFilaEditor(0)
    CpuPintarTodo
    RelojMostrar
    Btn_Velocidad
    MemInspeccionar 0
    RecorridoPintar                    ' panel del recorrido de la tecla (T55)
    Narrar T("Listo. STEP ejecuta una micro-operaci~on; STEP INSTR, una instrucci~on completa; RUN, el programa entero. ") & _
           T("La l~inea amarilla del editor es la instrucci~on que va a ejecutarse.")
    PowerPintar                        ' apagado: OFF en el Sequencer y el reloj (T53)
End Sub

' Llamado por el generador al construir el libro
Public Function Ui_Inicializar() As String
    On Error GoTo fallo
    TeoriaEscribirISA
    EjemploCargar CStr(Sim().Range("EJEMPLO_SEL").Value)
    CpuSet R_ENCENDIDO, 1              ' el libro empieza encendido (T53)
    CpuReset
    AccesoReiniciar
    LogLimpiar
    Ui_Inicializar = Ensamblar()
    VistaInicial
    CatalogoPintar                     ' el panel del catalogo del disco (T28)
    Exit Function
fallo:
    Ui_Inicializar = "ERR " & Err.Number & ": " & Err.Description
End Function

' Al abrir el libro (ThisWorkbook.Workbook_Open): estado inicial con el
' programa que haya en el editor. Si alguien guardo el libro a mitad de
' una ejecucion, al abrirlo no quedan registros, log ni memoria de ella.
Public Sub Ui_EstadoInicial()
    On Error GoTo fallo
    Application.ScreenUpdating = False
    CpuSet R_ENCENDIDO, 1              ' al abrir, siempre encendido (T53)
    CpuSet R_CORRIENDO, 0
    CpuSet R_PAUSA, 0
    CpuReset
    AccesoReiniciar
    LogLimpiar
    Ensamblar
    VistaInicial
    CatalogoOlvidarPregunta            ' ninguna pregunta del catalogo sigue abierta (EF-19)
    CatalogoPintar
    Application.ScreenUpdating = True
    ThisWorkbook.Saved = True          ' abrir no cuenta como un cambio
    Exit Sub
fallo:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub

' Tabla de la ISA en la hoja Teoria, generada desde ModISA (una sola fuente)
Public Sub TeoriaEscribirISA()
    Dim ws As Worksheet, f As Long, ops As Variant, k As Long, i As TInstr, fl As String
    Set ws = ThisWorkbook.Worksheets("Teoria")
    f = ws.Range("ISA_INICIO").Row
    ' hasta 256 opcodes mas la cabecera
    ws.Range(ws.Cells(f, 1), ws.Cells(f + 257, 6)).ClearContents
    ws.Cells(f, 1).Value = "Opcode"
    ws.Cells(f, 2).Value = T("Instrucci~on")
    ws.Cells(f, 3).Value = "Bytes"
    ws.Cells(f, 4).Value = T("Operaci~on (RTL)")
    ws.Cells(f, 5).Value = "Flags"
    ws.Cells(f, 6).Value = "Modo"
    ws.Range(ws.Cells(f, 1), ws.Cells(f, 6)).Font.Bold = True
    ws.Range(ws.Cells(f, 1), ws.Cells(f, 6)).Interior.Color = RGB(31, 56, 100)
    ws.Range(ws.Cells(f, 1), ws.Cells(f, 6)).Font.Color = RGB(255, 255, 255)
    ops = IsaListaOpcodes()
    For k = LBound(ops) To UBound(ops)
        i = IsaInfo(ops(k))
        fl = ""
        If InStr(i.Flags, "Z") > 0 Then fl = fl & "ZF "
        If InStr(i.Flags, "C") > 0 Then fl = fl & "CF "
        If InStr(i.Flags, "S") > 0 Then fl = fl & "SF "
        If InStr(i.Flags, "O") > 0 Then fl = fl & "OF "
        If fl = "" Then fl = "-"
        ws.Cells(f + 1 + k, 1).Value = "'" & HexH(ops(k))
        ws.Cells(f + 1 + k, 2).Value = IsaFormato(ops(k))
        ws.Cells(f + 1 + k, 3).Value = i.Bytes
        ws.Cells(f + 1 + k, 4).Value = T(i.Desc)
        ws.Cells(f + 1 + k, 5).Value = Trim$(fl)
        ws.Cells(f + 1 + k, 6).Value = IsaModo(ops(k))
    Next k
End Sub

' Para las pruebas (T35): la tabla de la hoja Teoria, fila a fila en el
' formato de Doc_IsaMarkdown, frente a esa funcion (las dos salen de
' ModISA). "OK n filas" o la primera diferencia
Public Function Test_TeoriaIsa() As String
    Dim ws As Worksheet, f As Long, filas As Variant, k As Long, n As Long, s As String
    On Error GoTo fallo
    Set ws = ThisWorkbook.Worksheets("Teoria")
    f = ws.Range("ISA_INICIO").Row
    filas = Split(Doc_IsaMarkdown(), vbLf)
    ' filas(0) cabecera y filas(1) separador; desde filas(2), un opcode por fila
    For k = 2 To UBound(filas)
        If Len(filas(k)) = 0 Then Exit For
        s = "| `" & CStr(ws.Cells(f + k - 1, 1).Value) & "` | `" & CStr(ws.Cells(f + k - 1, 2).Value) & "` | " & _
            CStr(ws.Cells(f + k - 1, 3).Value) & " | " & CStr(ws.Cells(f + k - 1, 4).Value) & " | " & _
            CStr(ws.Cells(f + k - 1, 5).Value) & " | " & CStr(ws.Cells(f + k - 1, 6).Value) & " |"
        If s <> filas(k) Then Test_TeoriaIsa = T("fila ") & (f + k - 1) & ": " & s & " <> " & filas(k): Exit Function
        n = n + 1
    Next k
    If Len(CStr(ws.Cells(f + n + 1, 1).Value)) > 0 Then Test_TeoriaIsa = T("sobra la fila ") & (f + n + 1): Exit Function
    Test_TeoriaIsa = "OK " & n & " filas"
    Exit Function
fallo:
    Test_TeoriaIsa = "ERR " & Err.Description
End Function

' =====================================================================
'  API DE PRUEBAS (la usan los scripts de verificacion, sin interfaz)
' =====================================================================
Public Function Test_Cargar(ByVal ejemplo As String) As String
    On Error GoTo fallo
    EjemploCargar ejemplo
    CpuReset
    AccesoReiniciar
    LogLimpiar
    Test_Cargar = Ensamblar()
    VistaInicial
    Exit Function
fallo:
    Test_Cargar = "ERR " & Err.Description
End Function

Public Function Test_Correr(ByVal maxMicro As Long) As String
    Dim n As Long, animaba As Variant
    On Error GoTo fallo
    animaba = CpuGet(R_ANIMAR)
    CpuSet R_ANIMAR, False
    Do While n < maxMicro
        If Not MicroPaso() Then Exit Do
        n = n + 1
        If CpuNum(R_HALT) = 1 Then Exit Do
    Loop
    CpuSet R_ANIMAR, animaba
    Test_Correr = IIf(CpuNum(R_HALT) = 1, "HALT", "CORRIENDO") & " micro=" & n & _
                  " instr=" & CpuNum(R_INSTR) & " PC=" & HexH(CpuNum(R_PC)) & _
                  " AX=" & CpuNum(R_AX) & " BX=" & CpuNum(R_BX) & " " & TextoFlags()
    Exit Function
fallo:
    CpuSet R_ANIMAR, animaba
    Test_Correr = "ERR " & Err.Number & " (" & Err.Source & "): " & Err.Description
End Function

Public Function Test_Mem(ByVal d As Long) As Long
    Test_Mem = MemRead(d)
End Function

' Byte de una direccion virtual (000h-1FFh): en su marco o, si la pagina
' esta fuera de la RAM, en el swap
Public Function Test_MemV(ByVal va As Long) As Long
    Test_MemV = MmuLeerVirtual(va)
End Function

' Ensambla un programa de varias lineas (separadas por "|"), lo carga como
' LOAD y lo ejecuta hasta HLT o maxMicro micro-operaciones. Devuelve el
' resultado del ensamblador y, si fue bien, "| AX=.. BX=.. CX=.. DX=.. ZF=..".
Public Function Test_Programa(ByVal lineas As String, ByVal maxMicro As Long) As String
    Dim cod As Range, v As Variant, k As Long, res As String
    On Error GoTo fallo
    Set cod = Sim().Range("EDITOR_COD")
    Application.EnableEvents = False
    cod.ClearContents
    v = Split(lineas, "|")
    For k = 0 To UBound(v)
        cod.Cells(k + 1, 1).Value = "'" & Trim$(CStr(v(k)))
    Next k
    Application.EnableEvents = True
    CpuReset
    AccesoReiniciar
    LogLimpiar
    res = Ensamblar()
    If Left$(res, 2) <> "OK" Then Test_Programa = res: Exit Function
    res = Test_Correr(maxMicro)
    If Left$(res, 3) = "ERR" Then Test_Programa = res: Exit Function
    Test_Programa = "OK | " & Test_Regs() & " " & TextoFlags() & IIf(CpuNum(R_HALT) = 1, " HLT", "")
    Exit Function
fallo:
    Application.EnableEvents = True
    Test_Programa = "ERR " & Err.Description
End Function

' Columnas Dir y Bytes de una linea del editor: "180 | 07"
Public Function Test_Editor(ByVal fila As Long) As String
    Test_Editor = CStr(Sim().Range("EDITOR_DIR").Cells(fila, 1).Value) & " | " & _
                  CStr(Sim().Range("EDITOR_HEX").Cells(fila, 1).Value)
End Function

' Contadores de la interfaz de acceso a memoria: "I=n D=n W=n"
Public Function Test_Accesos() As String
    Test_Accesos = AccesoContadores()
End Function

' Llama al gancho de reemplazo de marco y devuelve los contadores, que no
' deben cambiar
Public Function Test_Gancho(ByVal pfn As Long) As String
    On Error GoTo fallo
    AccesoMarcoReemplazado pfn
    Test_Gancho = "OK " & AccesoContadores()
    Exit Function
fallo:
    Test_Gancho = "ERR " & Err.Description
End Function

' Escribe un registro como el Sequencer (RegEscribir) y devuelve
' "valor leido | texto de su chip". Con v < 0 solo lee.
Public Function Test_Reg(ByVal reg As String, ByVal v As Long) As String
    On Error GoTo fallo
    If v >= 0 Then RegEscribir reg, v
    Test_Reg = RegLeer(reg) & " | " & Forma(ChipDe(reg)).TextFrame2.TextRange.Text
    Exit Function
fallo:
    Test_Reg = "ERR " & Err.Description
End Function

' Los cuatro registros de proposito general
Public Function Test_Regs() As String
    Test_Regs = "AX=" & CpuNum(R_AX) & " BX=" & CpuNum(R_BX) & " CX=" & CpuNum(R_CX) & " DX=" & CpuNum(R_DX)
End Function

' Transferencia por el bus interno, igual que la micro-operacion XFER: la
' ruta src>dst se enciende, el dato viaja (si animar) y dst se carga. La
' ruta queda encendida para que la prueba compruebe sus aristas.
Public Function Test_Mover(ByVal src As String, ByVal dst As String, ByVal animar As Boolean) As String
    Dim v As Long, animaba As Variant
    On Error GoTo fallo
    animaba = CpuGet(R_ANIMAR)
    CpuSet R_ANIMAR, animar
    ApagarRutas
    If src = "ALU" Then v = CpuNum(R_ALU) Else v = RegLeer(src)
    Transferir src & ">" & dst, HexH(v)
    RegEscribir dst, v
    Destello ChipDe(dst)
    CpuSet R_ANIMAR, animaba
    Test_Mover = Test_Reg(dst, -1)
    Exit Function
fallo:
    CpuSet R_ANIMAR, animaba
    Test_Mover = "ERR " & Err.Description
End Function

' Desensamblado de un byte como opcode ("DB xxh" si no esta definido)
Public Function Test_Texto(ByVal op As Long, ByVal arg As Long) As String
    Test_Texto = IsaTexto(op, arg)
End Function

' Ida y vuelta de los 256 valores de byte: cada uno se desensambla, el
' texto se ensambla en el editor (de 40 en 40 lineas) y debe dar los mismos
' bytes. Devuelve "iguales=n de 256" y, si los hay, el primer fallo.
Public Function Test_IdaVuelta() As String
    Dim cod As Range, hexes As Range, base As Long, k As Long, op As Long, arg As Long
    Dim esperado(1 To 40) As String, iguales As Long, res As String, primero As String
    On Error GoTo fallo
    Set cod = Sim().Range("EDITOR_COD")
    Set hexes = Sim().Range("EDITOR_HEX")
    For base = 0 To 255 Step 40
        Application.EnableEvents = False
        cod.ClearContents
        For k = 1 To 40
            op = base + k - 1
            esperado(k) = ""
            If op <= 255 Then
                arg = (op * 37 + 11) And &HFF
                cod.Cells(k, 1).Value = "'" & IsaTexto(op, arg)
                esperado(k) = Hex2(op)
                If IsaExiste(op) Then
                    If IsaInfo(op).Bytes = 2 Then esperado(k) = esperado(k) & " " & Hex2(arg)
                End If
            End If
        Next k
        Application.EnableEvents = True
        res = Ensamblar()
        For k = 1 To 40
            If Len(esperado(k)) > 0 Then
                If CStr(hexes.Cells(k, 1).Value) = esperado(k) Then
                    iguales = iguales + 1
                ElseIf Len(primero) = 0 Then
                    primero = " | " & CStr(cod.Cells(k, 1).Value) & " -> [" & CStr(hexes.Cells(k, 1).Value) & _
                              "] esperado [" & esperado(k) & "] " & res
                End If
            End If
        Next k
    Next base
    Test_IdaVuelta = "iguales=" & iguales & " de 256" & primero
    Exit Function
fallo:
    Application.EnableEvents = True
    Test_IdaVuelta = "ERR " & Err.Description
End Function

' Ejecuta UNA instruccion con los microprogramas reales. El opcode y su
' operando van en 000h-001h del swap (HLT detras), el dato en 090h y 190h,
' y los registros y flags de partida son regs = "AX,BX,CX,DX" y
' banderas = "ZCSO" ("0101"). El resto del swap no se borra: la instruccion
' solo usa esos bytes. Devuelve "AX BX CX DX|ZCSO|PC|M[dir]|HLT o -", con
' dir = la direccion de LOAD o STORE (090h o 190h) o 090h. Corre sin
' repintar la pantalla: cada llamada repinta el swap, la tabla y los marcos,
' y en la seccion 6 se hacen cientos (Excel no libera esa memoria).
Public Function Test_Instr(ByVal op As Long, ByVal arg As Long, ByVal regs As String, _
                           ByVal banderas As String, ByVal dato As Long) As String
    Dim v As Variant, animaba As Variant, n As Long, dirDato As Long, pantalla As Boolean
    On Error GoTo fallo
    pantalla = Application.ScreenUpdating
    Application.ScreenUpdating = False
    animaba = CpuGet(R_ANIMAR)
    CpuSet R_ANIMAR, False
    CpuReset
    AccesoReiniciar
    LogLimpiar
    ' la instruccion y el dato van al swap: el primer acceso a cada pagina
    ' la trae a un marco con un fallo de pagina (T20). El dato esta en 090h
    ' y en 190h, las dos direcciones que usan LOAD y STORE con arg = 90h
    SwapEscribir 0, op: SwapEscribir 1, arg: SwapEscribir 2, 0
    SwapEscribir &H90, dato: SwapEscribir &H190, dato
    ' los bytes 0-2 son codigo: el origen que dejo un LOAD anterior (un DB en
    ' 000h, por ejemplo) haria que F2 los tomara por un dato (FAULT, EF-24)
    SwapMarcarOrigen 0, 0, "I": SwapMarcarOrigen 1, 0, "O": SwapMarcarOrigen 2, 0, "I"
    v = Split(regs, ",")
    ' con [BX] (EF-22) el dato esta en la direccion que da BX (fuera de los
    ' bytes 0-2 de la instruccion)
    If IsaIndirecto(op) Then
        dirDato = IsaDireccionIndirecta(CLng(v(1)))
        If dirDato > 2 Then SwapEscribir dirDato, dato
    ElseIf IsaInfo(op).Grupo = "MEMR" Or IsaInfo(op).Grupo = "MEMW" Then
        dirDato = IsaDireccion(op, arg)
    Else
        dirDato = &H90
    End If
    CpuSet R_AX, CLng(v(0)): CpuSet R_BX, CLng(v(1)): CpuSet R_CX, CLng(v(2)): CpuSet R_DX, CLng(v(3))
    CpuSet R_ZF, CLng(Mid$(banderas, 1, 1)): CpuSet R_CF, CLng(Mid$(banderas, 2, 1))
    CpuSet R_SF, CLng(Mid$(banderas, 3, 1)): CpuSet R_OF, CLng(Mid$(banderas, 4, 1))
    CpuSet R_PROGOK, 1
    Do
        If Not MicroPaso() Then Exit Do
        n = n + 1
        If EnFrontera() Or n >= 40 Then Exit Do
    Loop
    CpuSet R_ANIMAR, animaba
    Application.ScreenUpdating = pantalla
    Test_Instr = CpuNum(R_AX) & " " & CpuNum(R_BX) & " " & CpuNum(R_CX) & " " & CpuNum(R_DX) & "|" & _
                 CpuNum(R_ZF) & CpuNum(R_CF) & CpuNum(R_SF) & CpuNum(R_OF) & "|" & HexH(CpuNum(R_PC)) & "|" & _
                 HexH(MmuLeerVirtual(dirDato)) & "|" & IIf(CpuNum(R_HALT) = 1, "HLT", "-")
    Exit Function
fallo:
    CpuSet R_ANIMAR, animaba
    Application.ScreenUpdating = pantalla
    Test_Instr = "ERR " & Err.Description
End Function

' Ensambla una sola linea en el editor (para probar errores del ensamblador)
Public Function Test_Linea(ByVal linea As String) As String
    Dim cod As Range
    On Error GoTo fallo
    Set cod = Sim().Range("EDITOR_COD")
    Application.EnableEvents = False
    cod.ClearContents
    cod.Cells(1, 1).Value = "'" & linea
    Application.EnableEvents = True
    Test_Linea = Ensamblar() & " | bytes: " & CStr(Sim().Range("EDITOR_HEX").Cells(1, 1).Value)
    Exit Function
fallo:
    Application.EnableEvents = True
    Test_Linea = "ERR " & Err.Description
End Function

' =====================================================================
'  DOCUMENTACION (la usa build\Exportar-Doc.ps1 para el README)
' =====================================================================
' Tabla de la ISA en Markdown, desde ModISA (una sola fuente): en espanol
' (por defecto: README.md y la hoja Teoria) o en ingles ("en": README_EN.md,
' EF-14). Las dos tienen las mismas filas; cambian la cabecera, la
' operacion cuando no es solo RTL y el modo de direccionamiento
Public Function Doc_IsaMarkdown(Optional ByVal idioma As String = "es") As String
    Dim ops As Variant, k As Long, i As TInstr, s As String, fl As String
    If idioma = "en" Then
        s = "| Opcode | Instruction | Bytes | Operation | Flags | Mode |" & vbLf
    Else
        s = "| Opcode | Instrucci" & ChrW(243) & "n | Bytes | Operaci" & ChrW(243) & "n | Flags | Modo |" & vbLf
    End If
    s = s & "|:---:|---|:---:|---|:---:|---|" & vbLf
    ops = IsaListaOpcodes()
    For k = LBound(ops) To UBound(ops)
        i = IsaInfo(ops(k))
        fl = ""
        If InStr(i.Flags, "Z") > 0 Then fl = fl & "ZF "
        If InStr(i.Flags, "C") > 0 Then fl = fl & "CF "
        If InStr(i.Flags, "S") > 0 Then fl = fl & "SF "
        If InStr(i.Flags, "O") > 0 Then fl = fl & "OF "
        If fl = "" Then fl = "-"
        s = s & "| `" & HexH(ops(k)) & "` | `" & IsaFormato(ops(k)) & "` | " & i.Bytes & " | " & _
            IsaDescripcion(ops(k), idioma) & " | " & Trim$(fl) & " | " & IsaModo(ops(k), idioma) & " |" & vbLf
    Next k
    Doc_IsaMarkdown = s
End Function

' Traza instruccion a instruccion de un ejemplo, en Markdown: en espanol
' (por defecto, README.md) o en ingles ("en": README_EN.md, EF-14)
Public Function Doc_TrazaMarkdown(ByVal ejemplo As String, ByVal maxInstr As Long, Optional ByVal idioma As String = "es") As String
    Dim s As String, n As Long, pcIni As Long, c0 As Long, animaba As Variant, texto As String
    Dim op As Long, arg As Long, mem As String, g As String, ingles As Boolean
    On Error GoTo fallo
    ingles = (idioma = "en")
    Test_Cargar ejemplo
    animaba = CpuGet(R_ANIMAR)
    CpuSet R_ANIMAR, False
    If ingles Then
        s = "| # | Addr | Instruction | Cycles | PC | AX | BX | ZF | CF | SF | OF | Effect |" & vbLf
    Else
        s = "| # | Dir | Instrucci" & ChrW(243) & "n | Ciclos | PC | AX | BX | ZF | CF | SF | OF | Efecto |" & vbLf
    End If
    s = s & "|---:|:---:|---|:---:|:---:|:---:|:---:|:---:|:---:|:---:|:---:|---|" & vbLf
    Do
        pcIni = CpuNum(R_PC)
        c0 = CpuNum(R_CICLOS)
        Do
            If Not MicroPaso() Then Exit Do
            If EnFrontera() Then Exit Do
        Loop
        n = n + 1
        op = CpuNum(R_IROP): arg = CpuNum(R_IRARG)
        texto = IsaTexto(op, arg)
        g = IsaInfo(op).Grupo
        Select Case g
            ' con [BX] (EF-22) la direccion es la que quedo en el MAR
            Case "MEMW": mem = "M[" & HexV(IIf(IsaIndirecto(op), CpuNum(R_MAR), IsaDireccion(op, arg))) & "] = " & HexH(MemRead(AccesoDireccionFisica(IIf(IsaIndirecto(op), CpuNum(R_MAR), IsaDireccion(op, arg)))))
            Case "MEMR": mem = IsaInfo(op).Op1 & " = M[" & HexV(IIf(IsaIndirecto(op), CpuNum(R_MAR), IsaDireccion(op, arg))) & "]"
            Case "SALTO"
                If IsaCondicion(op) = "" Then
                    mem = IIf(ingles, "jumps to ", "salta a ") & HexH(arg)
                ElseIf CpuNum(R_SALTO) = 1 Then
                    mem = IsaCondicion(op) & IIf(ingles, ": jumps to ", ": salta a ") & HexH(arg)
                Else
                    mem = IIf(ingles, "no jump", "no salta")
                End If
            Case "CTRL": mem = IIf(IsaInfo(op).Mnem = "HLT", IIf(ingles, "end", "fin"), "-")
            Case "CMP": mem = IIf(ingles, "flags only", "solo flags")
            Case Else: mem = "-"
        End Select
        s = s & "| " & n & " | `" & HexH(pcIni) & "` | `" & texto & "` | " & (CpuNum(R_CICLOS) - c0) & _
            " | " & HexH(CpuNum(R_PC)) & " | " & CpuNum(R_AX) & " | " & CpuNum(R_BX) & " | " & _
            CpuNum(R_ZF) & " | " & CpuNum(R_CF) & " | " & CpuNum(R_SF) & " | " & CpuNum(R_OF) & " | " & mem & " |" & vbLf
        If CpuNum(R_HALT) = 1 Or n >= maxInstr Then Exit Do
    Loop
    CpuSet R_ANIMAR, animaba
    If ingles Then
        Doc_TrazaMarkdown = s & vbLf & "Total: " & n & " instructions, " & CpuNum(R_CICLOS) & " clock cycles."
    Else
        Doc_TrazaMarkdown = s & vbLf & "Total: " & n & " instrucciones, " & CpuNum(R_CICLOS) & " ciclos de reloj."
    End If
    Exit Function
fallo:
    CpuSet R_ANIMAR, animaba
    Doc_TrazaMarkdown = "ERR " & Err.Description
End Function

' Ejecuta una operacion de la ALU aislada y devuelve resultado + flags
Public Function Test_Alu(ByVal mn As String, ByVal a As Long, ByVal b As Long) As String
    Dim r As Long
    On Error GoTo fallo
    CpuSet R_ZF, 0: CpuSet R_CF, 0: CpuSet R_SF, 0: CpuSet R_OF, 0
    r = AluOperar(mn, a, b)
    Test_Alu = r & " " & TextoFlags()
    Exit Function
fallo:
    Test_Alu = "ERR " & Err.Description
End Function
