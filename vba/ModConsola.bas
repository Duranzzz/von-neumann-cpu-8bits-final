Attribute VB_Name = "ModConsola"
Option Explicit

' =====================================================================
'  ModConsola - la consola del sistema (T44), junto al teclado y el LCD.
'
'  Fondo negro, letra monoespaciada y colores fijos: verde la orden y lo
'  que sale bien, cian la informacion, ambar los avisos y rojo los
'  errores. CONSOLA_SALIDA muestra las ultimas lineas del historial, que
'  se guarda en la hoja oculta _Consola (A texto | B tipo). La orden se
'  escribe en CONSOLA_ENTRADA, tras el ">", y corre con Enter (evento de
'  la hoja) o con el boton Send (Btn_ConsolaEnviar).
'
'  Ordenes en espanol con alias en ingles (AYUDA las lista todas). Nada va
'  por libre: cada orden llama a la misma rutina que su boton o su panel
'  (STEP, STEP INSTR, RUN, PAUSE, RESET, el catalogo de T28 y la cola del
'  teclado de T25) y dice que ha hecho y donde verlo. El LCD 8x1 sigue
'  siendo la unica salida de los programas: la consola solo informa de lo
'  que se escribio en el.
'
'  Para las pruebas: Test_Consola(orden) ejecuta una orden y devuelve las
'  lineas que escribio ("OK: ..." / "INFO: ..." / "ERR: ..."). Para el
'  manual (T38): Doc_ConsolaMarkdown, la tabla de las ordenes.
' =====================================================================

Private Const HOJA_CONSOLA As String = "_Consola"
Private Const CON_MAX As Long = 400         ' lineas que se guardan
Private Const CON_PASOS_MAX As Long = 5000  ' PASO n, como mucho
Private Const CON_MEM_MAX As Long = 32      ' MEM dir n, como mucho

' colores (BGR)
Private Const C_CON_FONDO As Long = 789516     ' 0C0C0C
Private Const C_CON_OK As Long = 5163342       ' 4EC94E verde: orden y exito
Private Const C_CON_INFO As Long = 16237391    ' 4FC3F7 cian: informacion
Private Const C_CON_AVISO As Long = 45311      ' FFB000 ambar: aviso
Private Const C_CON_ERR As Long = 5592575      ' FF5555 rojo: error
Private Const C_CON_TXT As Long = 13684944     ' D0D0D0 gris claro

' ordenes: espanol | ingles | argumentos | que hacen (AYUDA y el manual)
Private Const CON_ORDENES As String = _
    "AYUDA|HELP||lista las ~ordenes;" & _
    "LIMPIAR|CLEAR||borra la consola;" & _
    "ESTADO|STATUS||estado de la CPU y del programa;" & _
    "CATALOGO|CATALOG||programas del disco: [n] y el elegido con *;" & _
    "ABRIR|OPEN|n|abre el programa n (o por nombre) en el editor;" & _
    "VERIFICAR|VERIFY||ensambla el editor sin cargarlo;" & _
    "CARGAR|LOAD||carga el programa elegido en las p~aginas virtuales;" & _
    "PASO|STEP|[n]|n micro-operaciones (STEP);" & _
    "INSTR|INSTR||una instrucci~on completa (STEP INSTR);" & _
    "EJECUTAR|RUN||el programa hasta HLT o PAUSE (RUN);" & _
    "PAUSA|PAUSE||detiene un RUN en marcha;" & _
    "RESET|RESET||registros y PC a cero (RESET);" & _
    "REG|REGS||registros y flags;" & _
    "MEM|MEM|dir [n]|n bytes desde la direcci~on virtual dir;" & _
    "PAGINAS|PAGES||p~aginas en RAM, marcos y contadores de la MMU;" & _
    "CACHE|CACHE||l~ineas y contadores de L1I, L1D y L2;" & _
    "TECLA|KEY|texto|teclea el texto en la cola del teclado (8 B)"

' =====================================================================
'  ENTRADA
' =====================================================================
' Boton Send: ejecuta lo escrito en CONSOLA_ENTRADA
Public Sub Btn_ConsolaEnviar()
    Dim s As String, eventos As Boolean
    On Error GoTo fallo
    s = CStr(Sim().Range("CONSOLA_ENTRADA").Value)
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Sim().Range("CONSOLA_ENTRADA").MergeArea.ClearContents
    Application.EnableEvents = eventos
    ConsolaEjecutar s
    Sim().Range("CONSOLA_ENTRADA").Select
    Exit Sub
fallo:
    Application.EnableEvents = True
    ConsolaEscribir T("Error interno de la consola: ") & Err.Description, "ERR"
End Sub

' Ejecuta una orden: la repite en verde tras ">" y escribe su resultado
Public Sub ConsolaEjecutar(ByVal linea As String)
    Dim orden As String, resto As String, p As Long
    On Error GoTo fallo
    linea = Trim$(linea)
    If Len(linea) = 0 Then Exit Sub
    ConsolaEscribir "> " & linea, "CMD"
    p = InStr(linea, " ")
    If p > 0 Then
        orden = UCase$(Left$(linea, p - 1)): resto = Trim$(Mid$(linea, p + 1))
    Else
        orden = UCase$(linea)
    End If
    ' apagado (T53), las ordenes que cambian la CPU, la memoria o el teclado
    ' no hacen nada, como sus botones; las de consulta siguen funcionando
    If Not SimEncendido() And InStr("|CARGAR|PASO|INSTR|EJECUTAR|RESET|TECLA|", "|" & OrdenCanonica(orden) & "|") > 0 Then
        ConsolaEscribir T("Simulador apagado: ") & orden & T(" no hace nada. Pulsa Power para encenderlo."), "AVISO"
        Exit Sub
    End If
    ' con un RUN en marcha, las ordenes que cambian la CPU o el editor esperan
    ' a que se detenga, como los botones (ModInterfaz)
    If CpuEnMarcha() And InStr("|ABRIR|VERIFICAR|CARGAR|PASO|INSTR|RESET|", "|" & OrdenCanonica(orden) & "|") > 0 Then
        ConsolaEscribir T("CPU en marcha: se detiene al acabar la micro-operaci~on y despu~es se ejecuta esta orden."), "INFO"
        CpuPedirParada "ConsolaEjecutar", linea
        Exit Sub
    End If
    Select Case OrdenCanonica(orden)
        Case "AYUDA": OrdenAyuda
        Case "LIMPIAR": ConsolaLimpiar
        Case "ESTADO": OrdenEstado
        Case "CATALOGO": OrdenCatalogo
        Case "ABRIR": OrdenAbrir resto
        Case "VERIFICAR": Resultado CatalogoVerificar(), T("ver el editor (l~inea marcada si hay error)")
        Case "CARGAR": OrdenCargar
        Case "PASO": OrdenPaso resto
        Case "INSTR": OrdenEjecucion "INSTR"
        Case "EJECUTAR": OrdenEjecucion "EJECUTAR"
        Case "PAUSA": OrdenPausa
        Case "RESET"
            Btn_Reset
            ConsolaEscribir T("RESET: registros y PC a cero; las p~aginas modificadas vuelven al swap y los marcos 0-6 a 00h. Ver la CPU y la tabla de marcos."), "OK"
        Case "REG": OrdenReg
        Case "MEM": OrdenMem resto
        Case "PAGINAS": OrdenPaginas
        Case "CACHE": OrdenCache
        Case "TECLA": OrdenTecla resto
        Case Else
            ConsolaEscribir T("Orden desconocida: ") & orden & T(". Escribe AYUDA para ver las ~ordenes."), "ERR"
    End Select
    Exit Sub
fallo:
    ConsolaEscribir T("Error al ejecutar ") & linea & ": " & Err.Description, "ERR"
End Sub

' La orden en espanol que corresponde a una palabra (o su alias en ingles)
Private Function OrdenCanonica(ByVal palabra As String) As String
    Dim v As Variant, c As Variant
    For Each v In Split(CON_ORDENES, ";")
        c = Split(v, "|")
        If palabra = c(0) Or palabra = c(1) Then OrdenCanonica = c(0): Exit Function
    Next v
    If palabra = "?" Then OrdenCanonica = "AYUDA"
End Function

' =====================================================================
'  ORDENES
' =====================================================================
Private Sub OrdenAyuda()
    Dim v As Variant, c As Variant
    ConsolaEscribir T("Lista de ~ordenes (espa~nol / ingl~es):"), "INFO"
    For Each v In Split(CON_ORDENES, ";")
        c = Split(v, "|")
        ConsolaEscribir "  " & Rellenar(c(0) & IIf(c(1) <> c(0), " / " & c(1), "") & IIf(Len(c(2)) > 0, " " & c(2), ""), 22) & T(c(3)), "INFO"
    Next v
End Sub

Private Sub OrdenEstado()
    If Not SimEncendido() Then ConsolaEscribir T("Simulador apagado: Power lo enciende (arranque en fr~io, como RESET)."), "AVISO"
    ConsolaEscribir "PC=" & HexH(CpuNum(R_PC)) & " IR=" & TextoIR() & " MAR=" & HexV(CpuNum(R_MAR)) & _
                    T(" | fase ") & CStr(CpuGet(R_FASE)) & " | instr " & CpuNum(R_INSTR) & T(" | ciclos ") & CpuNum(R_CICLOS) & _
                    IIf(CpuNum(R_HALT) = 1, " | HLT", ""), "INFO"
    ConsolaEscribir T("Programa elegido: ") & CStr(Sim().Range("EJEMPLO_SEL").Value) & _
                    IIf(CpuNum(R_PROGOK) = 1, T(" | hay un programa cargado"), T(" | sin programa cargado (CARGAR)")) & _
                    T(" | ver la CPU y la barra de estado"), "INFO"
End Sub

Private Sub OrdenCatalogo()
    Dim v As Variant, k As Long, sel As String
    sel = CStr(Sim().Range("EJEMPLO_SEL").Value)
    For Each v In Split(CatalogoListar(), "|")
        k = k + 1
        ConsolaEscribir IIf(StrComp(CStr(v), sel, vbTextCompare) = 0, "* ", "  ") & "[" & k & "] " & v, "INFO"
    Next v
    ConsolaEscribir T("ABRIR n lo abre en el editor; ver el panel del cat~alogo en el disco."), "INFO"
End Sub

' ABRIR n: el programa n de CATALOGO (o el de ese nombre)
Private Sub OrdenAbrir(ByVal arg As String)
    Dim lista As Variant, k As Long, nom As String
    If Len(arg) = 0 Then ConsolaEscribir T("Falta el programa: ABRIR n (n de CATALOGO)."), "ERR": Exit Sub
    lista = Split(CatalogoListar(), "|")
    If IsNumeric(arg) Then
        k = CLng(Val(arg))
        If k < 1 Or k > UBound(lista) + 1 Then ConsolaEscribir T("No hay programa ") & arg & T(": CATALOGO lista ") & (UBound(lista) + 1) & ".", "ERR": Exit Sub
        nom = CStr(lista(k - 1))
    Else
        nom = arg
    End If
    Resultado CatalogoAbrir(nom), T("ver el editor y el cat~alogo")
End Sub

' CARGAR: el programa elegido, como el boton Load del catalogo
Private Sub OrdenCargar()
    Dim r As String, pags As String, vpn As Long, k As Long, n As Long
    r = CatalogoCargar(CStr(Sim().Range("EJEMPLO_SEL").Value))
    If Left$(r, 3) = "ERR" Then Resultado r, "": Exit Sub
    For vpn = 0 To PAG_NUM - 1
        n = 0
        For k = 0 To PAG_TAM - 1
            If Len(SwapTipo(vpn * PAG_TAM + k)) > 0 Then n = n + 1
        Next k
        If n > 0 Then pags = pags & IIf(Len(pags) > 0, ", ", "") & vpn
    Next vpn
    ConsolaEscribir T("CARGAR -> ") & Mid$(r, 4) & T(" | p~aginas del swap: ") & pags & T(" (P = 0); ver la tabla de marcos y el swap."), "OK"
End Sub

' PASO [n]: n pulsos de STEP (o hasta que la CPU se detenga)
Private Sub OrdenPaso(ByVal arg As String)
    Dim n As Long, k As Long, antes As Long, lcd As String
    n = 1
    If Len(arg) > 0 Then
        If Not IsNumeric(arg) Then ConsolaEscribir T("PASO n: n tiene que ser un n~umero."), "ERR": Exit Sub
        n = CLng(Val(arg))
        If n < 1 Or n > CON_PASOS_MAX Then ConsolaEscribir T("PASO n: n entre 1 y ") & CON_PASOS_MAX & ".", "ERR": Exit Sub
    End If
    antes = CpuNum(R_CICLOS)
    lcd = LcdTexto()
    For k = 1 To n
        If CpuNum(R_HALT) = 1 Or CpuNum(R_PROGOK) <> 1 Then Exit For
        Btn_Step
    Next k
    Informe "PASO", CpuNum(R_CICLOS) - antes, lcd
End Sub

Private Sub OrdenEjecucion(ByVal cual As String)
    Dim antes As Long, lcd As String
    antes = CpuNum(R_CICLOS)
    lcd = LcdTexto()
    If cual = "INSTR" Then Btn_StepInstr Else Btn_Run
    Informe cual, CpuNum(R_CICLOS) - antes, lcd
End Sub

' Que hizo una orden de ejecucion: micro-operaciones, la ultima del Log,
' si la CPU se detuvo y lo que se escribio en el LCD
Private Sub Informe(ByVal cual As String, ByVal hechas As Long, ByVal lcdAntes As String)
    Dim ultima As String, f As Long
    f = CpuNum(R_LOGN) + 1
    If hechas > 0 And f > 1 Then
        ultima = CStr(Hoja(HOJA_LOG).Cells(f, 3).Value) & " " & CStr(Hoja(HOJA_LOG).Cells(f, 4).Value) & " " & CStr(Hoja(HOJA_LOG).Cells(f, 5).Value)
    End If
    If hechas = 0 Then
        ConsolaEscribir cual & T(" -> 0 micro-operaciones: ") & CStr(Sim().Range("ESTADO").Value), "AVISO"
    Else
        ConsolaEscribir cual & T(" -> ") & hechas & T(" micro-operaci~on(es); la ~ultima: ") & ultima & T(" | PC=") & HexH(CpuNum(R_PC)) & _
                        T(" | ver el Log y el diagrama"), "OK"
    End If
    If CpuNum(R_HALT) = 1 Then ConsolaEscribir "CPU detenida: " & CStr(Sim().Range("ESTADO").Value), IIf(ControlInfracciones() > 0, "ERR", "INFO")
    If LcdTexto() <> lcdAntes Then ConsolaEscribir T("LCD <- ") & ChrW(171) & LcdTexto() & ChrW(187) & T(" (la salida est~a en la pantalla del LCD)"), "INFO"
End Sub

Private Sub OrdenPausa()
    If CpuNum(R_CORRIENDO) = 1 Then
        Btn_Pause
        ConsolaEscribir T("PAUSA -> el RUN se detiene al acabar la micro-operaci~on en curso."), "OK"
    Else
        Btn_Pause
        ConsolaEscribir T("PAUSA -> no hay un RUN en marcha; solo detiene un RUN (como el bot~on PAUSE)."), "AVISO"
    End If
End Sub

Private Sub OrdenReg()
    ConsolaEscribir "AX=" & HexH(CpuNum(R_AX)) & " BX=" & HexH(CpuNum(R_BX)) & " CX=" & HexH(CpuNum(R_CX)) & " DX=" & HexH(CpuNum(R_DX)) & _
                    " | PC=" & HexH(CpuNum(R_PC)) & " IR=" & TextoIR() & " MAR=" & HexV(CpuNum(R_MAR)) & " MDR=" & HexH(CpuNum(R_MDR)), "INFO"
    ConsolaEscribir TextoFlags() & T(" | ver los registros y los flags de la CPU"), "INFO"
End Sub

' MEM dir [n]: bytes de direcciones virtuales (en su marco o, si la pagina
' esta fuera, en el swap), sin traducir ni contar accesos
Private Sub OrdenMem(ByVal arg As String)
    Dim partes As Variant, d As Long, n As Long, k As Long, s As String, vpn As Long, pfn As Long
    partes = Split(Application.WorksheetFunction.Trim(arg), " ")
    If Len(arg) = 0 Then ConsolaEscribir T("MEM dir [n]: falta la direcci~on (por ejemplo MEM 80h 8)."), "ERR": Exit Sub
    If Not LeerNumero(CStr(partes(0)), d) Or d < 0 Or d > &H1FF Then
        ConsolaEscribir T("MEM: direcci~on inv~alida '") & partes(0) & T("' (000h-1FFh)."), "ERR": Exit Sub
    End If
    n = 8
    If UBound(partes) >= 1 Then
        If Not LeerNumero(CStr(partes(1)), n) Or n < 1 Or n > CON_MEM_MAX Then ConsolaEscribir "MEM: n entre 1 y " & CON_MEM_MAX & ".", "ERR": Exit Sub
    End If
    For k = 0 To n - 1
        If d + k > &H1FF Then Exit For
        s = s & IIf(k > 0, " ", "") & Hex2(MmuLeerVirtual(d + k))
    Next k
    vpn = d \ PAG_TAM
    pfn = SwapResidente(vpn)
    ConsolaEscribir "MEM " & HexV(d) & ": " & s, "INFO"
    ConsolaEscribir T("p~agina ") & vpn & IIf(pfn >= 0, T(" en el marco ") & pfn & T(" (ver la matriz de la RAM)"), T(" solo en el swap (ver el panel del swap)")), "INFO"
End Sub

Private Sub OrdenPaginas()
    Dim vpn As Long, s As String
    For vpn = 0 To PAG_NUM - 1
        If TablaPresente(vpn) Then
            s = s & IIf(Len(s) > 0, "  ", "") & "P" & vpn & T("->M") & TablaMarco(vpn) & IIf(TablaSucia(vpn), " D", "")
        End If
    Next vpn
    If Len(s) = 0 Then s = T("ninguna p~agina en RAM")
    ConsolaEscribir s, "INFO"
    ConsolaEscribir MmuPaginacion() & " " & MmuContadores() & T(" | pol~itica ") & MmuPolitica() & T(" | ver la tabla de marcos"), "INFO"
End Sub

Private Sub OrdenCache()
    ConsolaEscribir CacheEstado(), "INFO"
    ConsolaEscribir Trim$(CacheContadores()) & T(" (aciertos/fallos) | ver los paneles de cach~e"), "INFO"
End Sub

' TECLA texto: cada caracter entra en la cola de 8 B (TecladoEscribir, T25);
' lo que no cabe, o no es ASCII imprimible, se rechaza a la vista
Private Sub OrdenTecla(ByVal texto As String)
    Dim n As Long
    If Len(texto) = 0 Then ConsolaEscribir "TECLA texto: falta el texto.", "ERR": Exit Sub
    n = TecladoEscribir(texto)
    If n > 0 Then ConsolaEscribir T("TECLA -> ") & n & " de " & Len(texto) & T(" en la cola (E0h-E7h): ") & TecladoEstado() & T(" | ver el teclado"), "OK"
    If n < Len(texto) Then
        ConsolaEscribir T("TECLA -> ") & (Len(texto) - n) & T(" rechazada(s): ") & CStr(Sim().Range("KBD_AVISO").Value), "ERR"
    End If
End Sub

' "OK ..." / "ERR ..." de una rutina del catalogo, en verde o en rojo
Private Sub Resultado(ByVal r As String, ByVal donde As String)
    If Left$(r, 3) = "ERR" Then
        ConsolaEscribir Mid$(r, 5), "ERR"
    Else
        ConsolaEscribir Mid$(r, 4) & IIf(Len(donde) > 0, " | " & donde, ""), "OK"
    End If
End Sub

' =====================================================================
'  SALIDA
' =====================================================================
Public Sub ConsolaEscribir(ByVal texto As String, ByVal tipo As String)
    Dim ws As Worksheet, n As Long
    Set ws = Hoja(HOJA_CONSOLA)
    n = ws.Cells(1, 4).Value + 1
    If n > CON_MAX Then
        ws.Range("A2:B" & CON_MAX).Value = ws.Range("A3:B" & (CON_MAX + 1)).Value
        n = CON_MAX
    End If
    ws.Cells(n + 1, 1).Value = "'" & texto
    ws.Cells(n + 1, 2).Value = tipo
    ws.Cells(1, 4).Value = n
    ConsolaPintar
End Sub

Public Sub ConsolaLimpiar()
    With Hoja(HOJA_CONSOLA)
        .Range("A2:B" & (CON_MAX + 1)).ClearContents
        .Cells(1, 4).Value = 0
    End With
    ConsolaPintar
End Sub

' Arranque del libro: la consola vacia con el saludo
Public Sub ConsolaReiniciar()
    ConsolaLimpiar
    ConsolaEscribir T("Consola lista. Escribe una orden y pulsa Enter o Send; AYUDA las lista."), "INFO"
End Sub

' Las ultimas lineas del historial en CONSOLA_SALIDA, cada una con su color
Public Sub ConsolaPintar()
    Dim ws As Worksheet, salida As Range, filas As Long, n As Long, k As Long, f As Long, eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Set ws = Hoja(HOJA_CONSOLA)
    Set salida = Sim().Range("CONSOLA_SALIDA")
    filas = salida.Rows.Count
    n = ws.Cells(1, 4).Value
    For k = 1 To filas
        f = n - filas + k
        With salida.Rows(k).Cells(1, 1)
            If f >= 1 Then
                .Value = "'" & CStr(ws.Cells(f + 1, 1).Value)
                .Font.Color = ColorTipo(CStr(ws.Cells(f + 1, 2).Value))
            Else
                .Value = ""
            End If
        End With
    Next k
    Application.EnableEvents = eventos
End Sub

Private Function ColorTipo(ByVal tipo As String) As Long
    Select Case tipo
        Case "CMD", "OK": ColorTipo = C_CON_OK
        Case "INFO": ColorTipo = C_CON_INFO
        Case "AVISO": ColorTipo = C_CON_AVISO
        Case "ERR": ColorTipo = C_CON_ERR
        Case Else: ColorTipo = C_CON_TXT
    End Select
End Function

' =====================================================================
'  PRUEBAS Y MANUAL
' =====================================================================
' Ejecuta una orden y devuelve lo que escribio: "OK: ... | INFO: ..." (sin
' la linea de la orden). Los errores vuelven como texto
Public Function Test_Consola(ByVal orden As String) As String
    Dim ws As Worksheet, antes As Long, k As Long, s As String
    On Error GoTo fallo
    Set ws = Hoja(HOJA_CONSOLA)
    ConsolaEjecutar orden
    antes = ws.Cells(1, 4).Value
    For k = antes To 1 Step -1
        If CStr(ws.Cells(k + 1, 2).Value) = "CMD" Then Exit For
    Next k
    For k = k + 1 To antes
        s = s & IIf(Len(s) > 0, " | ", "") & CStr(ws.Cells(k + 1, 2).Value) & ": " & CStr(ws.Cells(k + 1, 1).Value)
    Next k
    Test_Consola = s
    Exit Function
fallo:
    Test_Consola = "ERR " & Err.Description
End Function

' Lineas del historial y color de una fila de la pantalla (para las pruebas)
Public Function Test_ConsolaPantalla(ByVal fila As Long) As String
    Dim salida As Range
    On Error GoTo fallo
    Set salida = Sim().Range("CONSOLA_SALIDA")
    If fila < 1 Then fila = salida.Rows.Count
    Test_ConsolaPantalla = Hoja(HOJA_CONSOLA).Cells(1, 4).Value & " | " & salida.Rows.Count & " | " & _
                           salida.Rows(fila).Cells(1, 1).Text & " | " & salida.Rows(fila).Cells(1, 1).Font.Color
    Exit Function
fallo:
    Test_ConsolaPantalla = "ERR " & Err.Description
End Function

' Tabla de las ordenes en Markdown, para el manual (T38)
Public Function Doc_ConsolaMarkdown() As String
    Dim v As Variant, c As Variant, s As String
    s = T("| Orden | Alias | Argumentos | Qu~e hace |") & vbLf & "|---|---|---|---|" & vbLf
    For Each v In Split(CON_ORDENES, ";")
        c = Split(v, "|")
        s = s & "| `" & c(0) & "` | `" & c(1) & "` | " & IIf(Len(c(2)) > 0, "`" & c(2) & "`", "") & " | " & T(c(3)) & " |" & vbLf
    Next v
    Doc_ConsolaMarkdown = s
End Function

' =====================================================================
'  AYUDAS
' =====================================================================
Private Function Rellenar(ByVal s As String, ByVal n As Long) As String
    If Len(s) >= n Then Rellenar = s & " " Else Rellenar = s & Space$(n - Len(s))
End Function
