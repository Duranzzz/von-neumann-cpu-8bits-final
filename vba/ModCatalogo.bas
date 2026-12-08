Attribute VB_Name = "ModCatalogo"
Option Explicit

' =====================================================================
'  ModCatalogo - el directorio de programas del disco (T28) y su editor
'  CRUD (EF-19).
'
'  Los programas viven en la hoja oculta _Ejemplos:
'     A programa | B linea     una fila por linea, en orden
'     D lista    | E origen    un programa por fila: "example" (los que trae
'                              el libro), "edited" (un ejemplo guardado con
'                              otro texto) o "user" (guardados con Save)
'     G2 | H2    la pregunta pendiente: GUARDAR, BORRAR, RESTAURAR o NUEVO,
'                y su programa
'     I2         1 si el editor tiene cambios sin guardar
'     K | L      copia de fabrica de los ejemplos (programa | linea)
'     N          los ejemplos de fabrica, en su orden
'  EJEMPLOS_LISTA (desde D2 hasta el ultimo) alimenta el desplegable
'  EJEMPLO_SEL, que es el programa elegido.
'
'  Rutinas publicas (tambien para la consola, T44):
'    CatalogoListar()          "1. Multiplicacion ...|2. c = a + b ...|..."
'    CatalogoAbrir(programa)     copia el programa al editor, lo elige y
'                              pone su nombre en Save as
'    CatalogoVerificar()       ensambla el editor sin cargarlo: el primer
'                              error con su linea; no toca RAM ni swap
'    CatalogoCargar(programa)    lo abre y lo carga en las paginas virtuales
'                              (LOAD, T21)
'    CatalogoNuevo()           vacia el editor y el nombre; con cambios sin
'                              guardar, el primer clic avisa y el segundo
'                              (o Confirm) los descarta
'    CatalogoGuardar(programa)   guarda el editor con ese nombre y guarda el
'                              libro, asi sobrevive a cerrarlo. Un nombre que
'                              ya existe (ejemplo o no) pregunta antes
'    CatalogoBorrar(programa)    pregunta y, con Confirm, lo quita
'    CatalogoRestaurar()       pregunta y, con Confirm, devuelve los ejemplos
'                              de fabrica (texto y orden); los programas del
'                              usuario se quedan
'    CatalogoConfirmar()       hace lo que pregunto el ultimo boton
'    CatalogoCancelar()        lo descarta: nada cambia
'    CatalogoEnsamblarEditor()   ensambla el editor y lo carga; con un error
'                              no carga nada y marca la linea (Assemble &
'                              Run, ModInterfaz, arranca despues el RUN)
'  Todas devuelven "OK ...", "ERR ..." o "ASK ..." (pregunta en la hoja,
'  sin MsgBox: un dialogo modal bloquea las pruebas por COM, T45).
'
'  La pregunta vive en la hoja: CATALOGO_PREGUNTA y los botones Confirm y
'  Cancel, ocultos mientras no hay nada que confirmar. Cualquier otro
'  boton del catalogo, elegir otro programa o editar el editor la cancela.
'
'  Panel del disco (CATALOGO_*): la lista con lineas y origen y el elegido
'  resaltado, el nombre para guardar y el ultimo resultado (CATALOGO_AVISO).
' =====================================================================

Private Const COL_PROG As Long = 4          ' D: programas de la lista
Private Const COL_ORIGEN As Long = 5        ' E: example, edited o user
Private Const CEL_PEND As String = "G2"     ' pregunta pendiente
Private Const CEL_PEND_PROG As String = "H2" ' su programa
Private Const CEL_CAMBIOS As String = "I2"  ' 1 = el editor tiene cambios sin guardar
Private Const COL_FAB_PROG As Long = 11     ' K: copia de fabrica, programa
Private Const COL_FAB_LINEA As Long = 12    ' L: y linea
Private Const COL_FAB_LISTA As Long = 14    ' N: ejemplos de fabrica, en orden
Private Const C_CAT_SEL As Long = 13431551   ' FFF2CC: el programa elegido
Private Const C_CAT_PAR As Long = 16447220   ' F4F6FA: filas pares
Private Const C_CAT_OK As Long = 3506772     ' 548235 verde
Private Const C_CAT_ERR As Long = 192        ' C00000 rojo
Private Const C_CAT_ASK As Long = 1137349    ' C55A11 ambar: pregunta y ejemplo editado

' =====================================================================
'  RUTINAS PUBLICAS
' =====================================================================
Public Function CatalogoListar() As String
    Dim ws As Worksheet, f As Long, s As String
    Set ws = Hoja(HOJA_EJEMPLOS)
    For f = 2 To UltimaFila(ws)
        s = s & IIf(f > 2, "|", "") & CStr(ws.Cells(f, COL_PROG).Value)
    Next f
    CatalogoListar = s
End Function

Public Function CatalogoAbrir(ByVal programa As String) As String
    Dim f As Long
    On Error GoTo fallo
    QuitarPregunta
    f = FilaPrograma(programa)
    If f = 0 Then CatalogoAbrir = AvisoCatalogo("ERR no existe el programa " & Trim$(programa)): Exit Function
    programa = CStr(Hoja(HOJA_EJEMPLOS).Cells(f, COL_PROG).Value)
    EjemploCargar programa
    MarcarCambios False
    FijarNombre programa                ' Save lo guarda con el mismo nombre
    Elegir programa
    CatalogoAbrir = AvisoCatalogo("OK " & programa & T(" abierto en el editor: ") & LineasPrograma(programa) & T(" l~ineas. Verify lo comprueba y Load lo carga."))
    Exit Function
fallo:
    CatalogoAbrir = AvisoCatalogo("ERR " & Err.Description)
End Function

' Ensambla el editor sin cargarlo (ModEnsamblador): RAM, swap y programa
' cargado no cambian
Public Function CatalogoVerificar() As String
    Dim r As String
    On Error GoTo fallo
    QuitarPregunta
    r = EnsamblarVerificar()
    If Left$(r, 2) = "OK" Then
        CatalogoVerificar = AvisoCatalogo(T("OK verificaci~on correcta: ") & Mid$(r, 4) & T(", sin errores (no se ha cargado nada)"))
    Else
        CatalogoVerificar = AvisoCatalogo(r)
    End If
    Exit Function
fallo:
    CatalogoVerificar = AvisoCatalogo("ERR " & Err.Description)
End Function

' Abre el programa y lo carga como LOAD: CPU y accesos a cero, y el
' programa en las paginas virtuales del swap (T21)
Public Function CatalogoCargar(ByVal programa As String) As String
    Dim r As String
    On Error GoTo fallo
    r = CatalogoAbrir(programa)
    If Left$(r, 3) = "ERR" Then CatalogoCargar = r: Exit Function
    Application.ScreenUpdating = False
    CpuReset
    AccesoReiniciar
    LogLimpiar
    r = Ensamblar()
    VistaInicial
    Application.ScreenUpdating = True
    If Left$(r, 2) = "OK" Then
        CatalogoCargar = AvisoCatalogo("OK " & Mid$(r, 4) & T(" cargados en las p~aginas virtuales: STEP o RUN"))
    Else
        CatalogoCargar = AvisoCatalogo(r)
    End If
    Exit Function
fallo:
    Application.ScreenUpdating = True
    CatalogoCargar = AvisoCatalogo("ERR " & Err.Description)
End Function

' Assemble & Run (EF-19), primera mitad: ensambla lo que hay en el editor
' y lo carga como LOAD. Con un error no carga nada (RAM, swap y programa
' cargado siguen igual) y marca la linea; Btn_CatEnsamblarCorrer pone
' despues el RUN en marcha
Public Function CatalogoEnsamblarEditor() As String
    Dim r As String
    On Error GoTo fallo
    QuitarPregunta
    r = EnsamblarVerificar()
    If Left$(r, 2) <> "OK" Then CatalogoEnsamblarEditor = AvisoCatalogo(r): Exit Function
    Application.ScreenUpdating = False
    CpuReset
    AccesoReiniciar
    LogLimpiar
    r = Ensamblar()
    VistaInicial
    Application.ScreenUpdating = True
    CpuSet R_ELEGIDO, 0                 ' lo cargado es el editor
    If Left$(r, 2) = "OK" Then
        CatalogoEnsamblarEditor = AvisoCatalogo("OK " & Mid$(r, 4) & T(" ensamblados desde el editor y cargados: RUN"))
    Else
        CatalogoEnsamblarEditor = AvisoCatalogo(r)
    End If
    Exit Function
fallo:
    Application.ScreenUpdating = True
    CatalogoEnsamblarEditor = AvisoCatalogo("ERR " & Err.Description)
End Function

' New: vacia el editor y el nombre. Con cambios sin guardar, el primer
' clic solo avisa; el segundo seguido (o Confirm) los descarta
Public Function CatalogoNuevo() As String
    On Error GoTo fallo
    If HayCambios() And Pendiente() <> "NUEVO" Then
        CatalogoNuevo = Preguntar("NUEVO", "", T("~?Descartar los cambios del editor?"), _
            T("ASK el editor tiene cambios sin guardar: New otra vez (o Confirm) los descarta; Cancel los conserva"))
        Exit Function
    End If
    QuitarPregunta
    CatalogoNuevo = NuevoYa()
    Exit Function
fallo:
    CatalogoNuevo = AvisoCatalogo("ERR " & Err.Description)
End Function

' Save: guarda el editor con ese nombre. Si el nombre ya existe (un
' ejemplo del libro o un programa propio), pregunta antes de reemplazarlo
Public Function CatalogoGuardar(ByVal programa As String) As String
    Dim f As Long
    On Error GoTo fallo
    programa = Trim$(programa)
    If Len(programa) = 0 Then QuitarPregunta: CatalogoGuardar = AvisoCatalogo(T("ERR escribe un nombre para el programa")): Exit Function
    If InStr(programa, "|") > 0 Then QuitarPregunta: CatalogoGuardar = AvisoCatalogo(T("ERR el nombre no puede llevar |")): Exit Function
    If LineasEditor() = 0 Then QuitarPregunta: CatalogoGuardar = AvisoCatalogo(T("ERR el editor est~a vac~io")): Exit Function
    f = FilaPrograma(programa)
    If f > 0 Then
        programa = CStr(Hoja(HOJA_EJEMPLOS).Cells(f, COL_PROG).Value)
        CatalogoGuardar = Preguntar("GUARDAR", programa, T("~?Reemplazar """) & programa & T(""" con el editor?"), _
            "ASK " & programa & T(" ya existe: Confirm lo reemplaza con el editor; Cancel lo deja como estaba"))
        Exit Function
    End If
    QuitarPregunta
    CatalogoGuardar = GuardarYa(programa)
    Exit Function
fallo:
    Application.EnableEvents = True
    CatalogoGuardar = AvisoCatalogo("ERR " & Err.Description)
End Function

' Delete: pregunta; Confirm lo quita del catalogo (tambien un ejemplo del
' libro: Restore examples lo devuelve)
Public Function CatalogoBorrar(ByVal programa As String) As String
    Dim ws As Worksheet, f As Long, extra As String
    On Error GoTo fallo
    Set ws = Hoja(HOJA_EJEMPLOS)
    f = FilaPrograma(programa)
    If f = 0 Then QuitarPregunta: CatalogoBorrar = AvisoCatalogo("ERR no existe el programa " & Trim$(programa)): Exit Function
    If UltimaFila(ws) <= 2 Then QuitarPregunta: CatalogoBorrar = AvisoCatalogo(T("ERR es el ~unico programa: el cat~alogo no puede quedar vac~io")): Exit Function
    programa = CStr(ws.Cells(f, COL_PROG).Value)
    If CStr(ws.Cells(f, COL_ORIGEN).Value) <> "user" Then extra = T(" (es un ejemplo: Restore examples lo devuelve)")
    CatalogoBorrar = Preguntar("BORRAR", programa, T("~?Borrar """) & programa & """?", _
        "ASK " & T("~?borrar ") & programa & T("? Confirm lo quita del cat~alogo; Cancel lo deja") & extra)
    Exit Function
fallo:
    CatalogoBorrar = AvisoCatalogo("ERR " & Err.Description)
End Function

' Restore examples: con algun ejemplo cambiado, borrado o fuera de su
' sitio, pregunta; Confirm devuelve los de fabrica y conserva los demas
Public Function CatalogoRestaurar() As String
    Dim n As Long
    On Error GoTo fallo
    If ContarFabrica() = 0 Then QuitarPregunta: CatalogoRestaurar = AvisoCatalogo(T("ERR el libro no tiene la copia de f~abrica de los ejemplos")): Exit Function
    n = EjemplosCambiados()
    If n = 0 Then
        QuitarPregunta
        CatalogoRestaurar = AvisoCatalogo("OK " & ContarFabrica() & T(" ejemplos ya est~an como en el libro original: nada que restaurar"))
        Exit Function
    End If
    CatalogoRestaurar = Preguntar("RESTAURAR", "", T("~?Restaurar los ") & ContarFabrica() & T(" ejemplos originales?"), _
        "ASK " & n & T(" ejemplos cambiados o borrados vuelven a su versi~on original; tus programas se quedan. Confirm o Cancel"))
    Exit Function
fallo:
    CatalogoRestaurar = AvisoCatalogo("ERR " & Err.Description)
End Function

Public Function CatalogoConfirmar() As String
    Dim accion As String, programa As String
    On Error GoTo fallo
    accion = Pendiente()
    programa = CStr(Hoja(HOJA_EJEMPLOS).Range(CEL_PEND_PROG).Value)
    QuitarPregunta
    Select Case accion
        Case "GUARDAR": CatalogoConfirmar = GuardarYa(programa)
        Case "BORRAR": CatalogoConfirmar = BorrarYa(programa)
        Case "RESTAURAR": CatalogoConfirmar = RestaurarYa()
        Case "NUEVO": CatalogoConfirmar = NuevoYa()
        Case Else: CatalogoConfirmar = AvisoCatalogo(T("ERR no hay nada que confirmar"))
    End Select
    Exit Function
fallo:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    CatalogoConfirmar = AvisoCatalogo("ERR " & Err.Description)
End Function

Public Function CatalogoCancelar() As String
    Dim accion As String, programa As String
    On Error GoTo fallo
    accion = Pendiente()
    programa = CStr(Hoja(HOJA_EJEMPLOS).Range(CEL_PEND_PROG).Value)
    QuitarPregunta
    Select Case accion
        Case "GUARDAR": CatalogoCancelar = AvisoCatalogo(T("OK cancelado: ") & programa & T(" no ha cambiado"))
        Case "BORRAR": CatalogoCancelar = AvisoCatalogo(T("OK cancelado: ") & programa & T(" sigue en el cat~alogo"))
        Case "RESTAURAR": CatalogoCancelar = AvisoCatalogo(T("OK cancelado: el cat~alogo no ha cambiado"))
        Case "NUEVO": CatalogoCancelar = AvisoCatalogo(T("OK cancelado: el editor conserva sus cambios"))
        Case Else: CatalogoCancelar = AvisoCatalogo(T("OK no hab~ia nada que cancelar"))
    End Select
    Exit Function
fallo:
    CatalogoCancelar = AvisoCatalogo("ERR " & Err.Description)
End Function

' La hoja avisa al editar el editor (HojaSimulador) y Btn_Ejemplo al
' copiar el elegido: cambiado = True marca cambios sin guardar. Las dos
' cancelan la pregunta pendiente
Public Sub CatalogoMarcarEditor(ByVal cambiado As Boolean)
    On Error Resume Next
    MarcarCambios cambiado
    QuitarPregunta
End Sub

' Al abrir el libro y al elegir otro programa: ninguna pregunta queda
' pendiente
Public Sub CatalogoOlvidarPregunta()
    On Error Resume Next
    QuitarPregunta
End Sub

' El texto guardado de un programa, con sus lineas separadas por vbLf
' ("" si no existe)
Public Function CatalogoFuente(ByVal programa As String) As String
    Dim ws As Worksheet, r As Long, s As String, n As Long
    Set ws = Hoja(HOJA_EJEMPLOS)
    For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If StrComp(CStr(ws.Cells(r, 1).Value), Trim$(programa), vbTextCompare) = 0 Then
            s = s & IIf(n > 0, vbLf, "") & CStr(ws.Cells(r, 2).Value)
            n = n + 1
        End If
    Next r
    CatalogoFuente = s
End Function

' =====================================================================
'  PANEL DEL DISCO
' =====================================================================
' La lista (CATALOGO_LISTA: # | programa | lineas | origen), el elegido
' resaltado y la cuenta en el titulo. Un ejemplo guardado con otro texto
' dice "edited" en ambar. Si hay mas programas que filas, la lista se
' desplaza para que el elegido se vea, y la ultima fila dice cuantos
' quedan fuera (T29)
Public Sub CatalogoPintar()
    Dim ws As Worksheet, lista As Range, f As Long, k As Long, n As Long, nom As String, sel As String, eventos As Boolean
    Dim filas As Long, desde As Long, q As Long, origen As String, editados As Long
    On Error GoTo fin
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Set ws = Hoja(HOJA_EJEMPLOS)
    Set lista = Sim().Range("CATALOGO_LISTA")
    sel = CStr(Sim().Range("EJEMPLO_SEL").Value)
    n = UltimaFila(ws) - 1
    filas = lista.Rows.Count
    If n > filas Then
        q = FilaPrograma(sel) - 1                  ' posicion del elegido (1..n)
        If q > filas - 1 Then desde = q - (filas - 1)
    End If
    For k = 1 To filas
        f = desde + k + 1
        With lista.Rows(k)
            .Cells(1, 16).Font.ColorIndex = xlColorIndexAutomatic
            If k = filas And n > filas Then
                .Cells(1, 1).Value = ""
                .Cells(1, 2).Value = "+" & (n - filas + 1) & T(" m~as en el desplegable Program")
                .Cells(1, 14).Value = ""
                .Cells(1, 16).Value = ""
                .Interior.Color = C_CAT_PAR
            ElseIf desde + k <= n Then
                nom = CStr(ws.Cells(f, COL_PROG).Value)
                origen = CStr(ws.Cells(f, COL_ORIGEN).Value)
                .Cells(1, 1).Value = desde + k
                .Cells(1, 2).Value = "'" & nom
                .Cells(1, 14).Value = LineasPrograma(nom)
                .Cells(1, 16).Value = origen
                If origen = "edited" Then .Cells(1, 16).Font.Color = C_CAT_ASK
                If StrComp(nom, sel, vbTextCompare) = 0 Then
                    .Interior.Color = C_CAT_SEL
                    .Font.Bold = True
                Else
                    .Interior.Color = IIf((desde + k) Mod 2 = 0, C_CAT_PAR, RGB(255, 255, 255))
                    .Font.Bold = False
                End If
            Else
                .Cells(1, 1).Value = ""
                .Cells(1, 2).Value = ""
                .Cells(1, 14).Value = ""
                .Cells(1, 16).Value = ""
                .Interior.Color = RGB(255, 255, 255)
                .Font.Bold = False
            End If
        End With
    Next k
    editados = Cuantos(ws, "edited")
    Sim().Range("CATALOGO_TITULO").Value = "Program catalog " & ChrW(183) & " " & n & " programs (" & _
        (Cuantos(ws, "example") + editados) & " examples" & IIf(editados > 0, ", " & editados & " edited", "") & ", " & Cuantos(ws, "user") & " yours)"
fin:
    Application.EnableEvents = eventos
End Sub

' Hoja Simulador: un clic en una fila de la lista elige ese programa (su
' numero esta en la columna #; la fila de los que quedan fuera no elige)
Public Sub CatalogoElegirFila(ByVal k As Long)
    Dim ws As Worksheet, q As Long
    Set ws = Hoja(HOJA_EJEMPLOS)
    If k < 1 Or k > Sim().Range("CATALOGO_LISTA").Rows.Count Then Exit Sub
    q = CLng(Val(CStr(Sim().Range("CATALOGO_LISTA").Cells(k, 1).Value)))
    If q < 1 Or q + 1 > UltimaFila(ws) Then Exit Sub
    QuitarPregunta
    Elegir CStr(ws.Cells(q + 1, COL_PROG).Value)
    CpuSet R_ELEGIDO, 1                 ' LOAD (ModInterfaz) cargara este
    Estado T("Programa elegido: ") & CStr(ws.Cells(q + 1, COL_PROG).Value) & T(". Open lo abre en el editor; Load lo carga.")
End Sub

' Para las pruebas: la lista del panel ("1 nombre 26 example | ...") y la
' fila resaltada
Public Function Test_CatalogoPanel() As String
    Dim lista As Range, k As Long, s As String, marcada As Long
    On Error GoTo fallo
    Set lista = Sim().Range("CATALOGO_LISTA")
    For k = 1 To lista.Rows.Count
        If Len(CStr(lista.Cells(k, 2).Value)) > 0 Then
            s = s & IIf(Len(s) > 0, " | ", "") & Trim$(lista.Cells(k, 1).Text & " " & lista.Cells(k, 2).Text & " " & lista.Cells(k, 14).Text & " " & lista.Cells(k, 16).Text)
            If lista.Rows(k).Interior.Color = C_CAT_SEL Then marcada = k
        End If
    Next k
    Test_CatalogoPanel = s & " || elegida " & marcada
    Exit Function
fallo:
    Test_CatalogoPanel = "ERR " & Err.Description
End Function

' Para las pruebas (EF-19): la pregunta pendiente, lo que se ve de ella y
' si el editor tiene cambios sin guardar.
' "pendiente BORRAR X | pregunta <texto> | botones visibles | cambios 0"
Public Function Test_CatalogoPregunta() As String
    Dim ws As Worksheet, vis As String, bc As Shape, bn As Shape
    On Error GoTo fallo
    Set ws = Hoja(HOJA_EJEMPLOS)
    Set bc = Forma("BTN_CAT_CONFIRMAR"): Set bn = Forma("BTN_CAT_CANCELAR")
    If bc Is Nothing Or bn Is Nothing Then
        vis = "sin botones"
    ElseIf bc.Visible And bn.Visible Then
        vis = "botones visibles"
    ElseIf Not bc.Visible And Not bn.Visible Then
        vis = "botones ocultos"
    Else
        vis = "botones a medias"
    End If
    Test_CatalogoPregunta = Trim$("pendiente " & Pendiente() & " " & CStr(ws.Range(CEL_PEND_PROG).Value)) & _
        " | pregunta " & CStr(Sim().Range("CATALOGO_PREGUNTA").Value) & " | " & vis & " | cambios " & IIf(HayCambios(), 1, 0)
    Exit Function
fallo:
    Test_CatalogoPregunta = "ERR " & Err.Description
End Function

' =====================================================================
'  ACCIONES (ya confirmadas)
' =====================================================================
Private Function NuevoYa() As String
    Dim eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    With Sim().Range("EDITOR_COD")
        .ClearContents
        .Interior.Color = RGB(255, 255, 255)
    End With
    Sim().Range("EDITOR_DIR").ClearContents
    Sim().Range("EDITOR_HEX").ClearContents
    Application.EnableEvents = eventos
    EditorColorearTodo
    FijarNombre ""
    MarcarCambios False
    CpuSet R_ELEGIDO, 0                 ' LOAD ensamblara el editor
    NuevoYa = AvisoCatalogo(T("OK editor vac~io: escribe el programa, ponle nombre en Save as y pulsa Save"))
End Function

' Guarda el editor con ese nombre (lo reemplaza si existia) y guarda el
' libro: sobrevive a cerrarlo y reabrirlo
Private Function GuardarYa(ByVal programa As String) As String
    Dim ws As Worksheet, cod As Range, n As Long, k As Long, f As Long, ultima As Long, origen As String
    Set ws = Hoja(HOJA_EJEMPLOS)
    Set cod = Sim().Range("EDITOR_COD")
    n = LineasEditor()
    If n = 0 Then GuardarYa = AvisoCatalogo(T("ERR el editor est~a vac~io")): Exit Function
    f = FilaPrograma(programa)
    If f > 0 Then programa = CStr(ws.Cells(f, COL_PROG).Value)
    origen = OrigenDe(programa)
    Application.EnableEvents = False
    QuitarLineas ws, programa
    ultima = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For k = 1 To n
        ws.Cells(ultima + k, 1).Value = "'" & programa
        ws.Cells(ultima + k, 2).Value = "'" & CStr(cod.Cells(k, 1).Value)
    Next k
    If f = 0 Then
        f = UltimaFila(ws) + 1
        ws.Cells(f, COL_PROG).Value = "'" & programa
    End If
    ws.Cells(f, COL_ORIGEN).Value = origen
    Application.EnableEvents = True
    MarcarCambios False
    FijarNombre programa
    Elegir programa
    GuardarYa = AvisoCatalogo("OK " & programa & T(" guardado en el cat~alogo: ") & n & T(" l~ineas") & _
        IIf(origen = "edited", T(" (ejemplo modificado: Restore examples devuelve el original)"), ""))
    ThisWorkbook.Save   ' persiste tambien el aviso final
End Function

Private Function BorrarYa(ByVal programa As String) As String
    Dim ws As Worksheet, f As Long
    Set ws = Hoja(HOJA_EJEMPLOS)
    f = FilaPrograma(programa)
    If f = 0 Then BorrarYa = AvisoCatalogo("ERR no existe el programa " & Trim$(programa)): Exit Function
    If UltimaFila(ws) <= 2 Then BorrarYa = AvisoCatalogo(T("ERR es el ~unico programa: el cat~alogo no puede quedar vac~io")): Exit Function
    programa = CStr(ws.Cells(f, COL_PROG).Value)
    Application.EnableEvents = False
    QuitarLineas ws, programa
    ws.Range(ws.Cells(f, COL_PROG), ws.Cells(f, COL_ORIGEN)).Delete xlShiftUp
    Application.EnableEvents = True
    If StrComp(CStr(Sim().Range("EJEMPLO_SEL").Value), programa, vbTextCompare) = 0 Then Elegir CStr(ws.Cells(2, COL_PROG).Value) Else CatalogoPintar
    BorrarYa = AvisoCatalogo("OK " & programa & T(" borrado del cat~alogo"))
    ThisWorkbook.Save   ' persiste tambien el aviso final
End Function

' Los ejemplos vuelven a su texto y a su orden de fabrica, primero en la
' lista; los programas del usuario siguen detras, en su orden
Private Function RestaurarYa() As String
    Dim ws As Worksheet, fab As Variant, nFab As Long, i As Long, r As Long, ultima As Long, n As Long
    Dim noms() As String, lins() As String, origs() As String, k As Long, propios As Long, cambiados As Long
    Set ws = Hoja(HOJA_EJEMPLOS)
    cambiados = EjemplosCambiados()
    fab = ListaFabrica()
    nFab = UBound(fab) + 1
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ' lineas: las de los programas que no son de fabrica, y despues las de
    ' fabrica, en su orden
    ultima = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ReDim noms(1 To Application.WorksheetFunction.Max(1, ultima)): ReDim lins(1 To UBound(noms))
    For r = 2 To ultima
        If Not EsDeFabrica(CStr(ws.Cells(r, 1).Value)) Then
            n = n + 1
            noms(n) = CStr(ws.Cells(r, 1).Value): lins(n) = CStr(ws.Cells(r, 2).Value)
        End If
    Next r
    If ultima >= 2 Then ws.Range(ws.Cells(2, 1), ws.Cells(ultima, 2)).ClearContents
    For k = 1 To n
        ws.Cells(k + 1, 1).Value = "'" & noms(k)
        ws.Cells(k + 1, 2).Value = "'" & lins(k)
    Next k
    r = n + 2
    For i = 2 To ws.Cells(ws.Rows.Count, COL_FAB_PROG).End(xlUp).Row
        ws.Cells(r, 1).Value = "'" & CStr(ws.Cells(i, COL_FAB_PROG).Value)
        ws.Cells(r, 2).Value = "'" & CStr(ws.Cells(i, COL_FAB_LINEA).Value)
        r = r + 1
    Next i
    ' lista: los de fabrica y despues los demas, con su origen
    ultima = UltimaFila(ws)
    ReDim noms(1 To Application.WorksheetFunction.Max(1, ultima)): ReDim origs(1 To UBound(noms))
    For r = 2 To ultima
        If Not EsDeFabrica(CStr(ws.Cells(r, COL_PROG).Value)) Then
            propios = propios + 1
            noms(propios) = CStr(ws.Cells(r, COL_PROG).Value): origs(propios) = CStr(ws.Cells(r, COL_ORIGEN).Value)
        End If
    Next r
    If ultima >= 2 Then ws.Range(ws.Cells(2, COL_PROG), ws.Cells(ultima, COL_ORIGEN)).ClearContents
    For i = 0 To nFab - 1
        ws.Cells(i + 2, COL_PROG).Value = "'" & CStr(fab(i))
        ws.Cells(i + 2, COL_ORIGEN).Value = "example"
    Next i
    For k = 1 To propios
        ws.Cells(nFab + k + 1, COL_PROG).Value = "'" & noms(k)
        ws.Cells(nFab + k + 1, COL_ORIGEN).Value = origs(k)
    Next k
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If FilaPrograma(CStr(Sim().Range("EJEMPLO_SEL").Value)) = 0 Then Elegir CStr(fab(0)) Else CatalogoPintar
    RestaurarYa = AvisoCatalogo("OK " & nFab & T(" ejemplos restaurados (") & cambiados & T(" hab~ian cambiado); tus ") & propios & T(" programas se quedan"))
    ThisWorkbook.Save   ' persiste tambien el aviso final
End Function

' =====================================================================
'  LA PREGUNTA EN LA HOJA
' =====================================================================
Private Function Preguntar(ByVal accion As String, ByVal programa As String, ByVal pregunta As String, ByVal aviso As String) As String
    Dim eventos As Boolean, s As Shape
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    With Hoja(HOJA_EJEMPLOS)
        .Range(CEL_PEND).Value = accion
        .Range(CEL_PEND_PROG).Value = "'" & programa
    End With
    Sim().Range("CATALOGO_PREGUNTA").Value = "'" & pregunta
    With Sim().Range("CATALOGO_PREGUNTA").MergeArea     ' celda combinada: el formato, en toda ella
        .Interior.Color = C_CAT_SEL
        .Font.Color = C_CAT_ASK
        .Font.Bold = True
    End With
    Application.EnableEvents = eventos
    For Each s In BotonesPregunta()
        s.Visible = msoTrue
    Next s
    Preguntar = AvisoCatalogo(aviso)
End Function

Private Sub QuitarPregunta()
    Dim eventos As Boolean, s As Shape, ws As Worksheet, hay As Boolean
    Set ws = Hoja(HOJA_EJEMPLOS)
    hay = Len(CStr(ws.Range(CEL_PEND).Value)) > 0 Or Len(CStr(Sim().Range("CATALOGO_PREGUNTA").Value)) > 0
    For Each s In BotonesPregunta()
        If s.Visible Then hay = True
    Next s
    If Not hay Then Exit Sub
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    ws.Range(CEL_PEND).ClearContents
    ws.Range(CEL_PEND_PROG).ClearContents
    With Sim().Range("CATALOGO_PREGUNTA").MergeArea     ' celda combinada: ClearContents, en toda ella
        .ClearContents
        .Interior.Color = Sim().Range("CATALOGO_AVISO").Interior.Color
        .Font.Bold = False
    End With
    Application.EnableEvents = eventos
    For Each s In BotonesPregunta()
        s.Visible = msoFalse
    Next s
End Sub

Private Function BotonesPregunta() As Collection
    Dim c As New Collection, s As Shape
    Set s = Forma("BTN_CAT_CONFIRMAR"): If Not s Is Nothing Then c.Add s
    Set s = Forma("BTN_CAT_CANCELAR"): If Not s Is Nothing Then c.Add s
    Set BotonesPregunta = c
End Function

Private Function Pendiente() As String
    Pendiente = CStr(Hoja(HOJA_EJEMPLOS).Range(CEL_PEND).Value)
End Function

' =====================================================================
'  AYUDAS
' =====================================================================
Private Sub Elegir(ByVal programa As String)
    Dim eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Sim().Range("EJEMPLO_SEL").Value = programa
    Application.EnableEvents = eventos
    CatalogoPintar
End Sub

Private Sub FijarNombre(ByVal programa As String)
    Dim eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    If Len(programa) = 0 Then
        Sim().Range("CATALOGO_NOMBRE").MergeArea.ClearContents
    Else
        Sim().Range("CATALOGO_NOMBRE").Value = "'" & programa
    End If
    Application.EnableEvents = eventos
End Sub

Private Sub MarcarCambios(ByVal cambiado As Boolean)
    Dim eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    Hoja(HOJA_EJEMPLOS).Range(CEL_CAMBIOS).Value = IIf(cambiado, 1, 0)
    Application.EnableEvents = eventos
End Sub

' Cambios sin guardar: marcados y con algo escrito en el editor
Private Function HayCambios() As Boolean
    HayCambios = (Val(CStr(Hoja(HOJA_EJEMPLOS).Range(CEL_CAMBIOS).Value)) = 1) And LineasEditor() > 0
End Function

' Ultima linea no vacia del editor (0 si esta vacio)
Private Function LineasEditor() As Long
    Dim cod As Range, k As Long
    Set cod = Sim().Range("EDITOR_COD")
    For k = cod.Rows.Count To 1 Step -1
        If Len(Trim$(CStr(cod.Cells(k, 1).Value))) > 0 Then LineasEditor = k: Exit Function
    Next k
End Function

' Origen al guardar: un nombre de fabrica es un ejemplo ("example" si el
' editor tiene su texto original, "edited" si no); otro nombre, "user"
Private Function OrigenDe(ByVal programa As String) As String
    Dim ws As Worksheet, cod As Range, r As Long, k As Long, n As Long, igual As Boolean
    If Not EsDeFabrica(programa) Then OrigenDe = "user": Exit Function
    Set ws = Hoja(HOJA_EJEMPLOS)
    Set cod = Sim().Range("EDITOR_COD")
    n = LineasEditor()
    igual = True
    For r = 2 To ws.Cells(ws.Rows.Count, COL_FAB_PROG).End(xlUp).Row
        If StrComp(CStr(ws.Cells(r, COL_FAB_PROG).Value), programa, vbTextCompare) = 0 Then
            k = k + 1
            If k > n Then
                If Len(Trim$(CStr(ws.Cells(r, COL_FAB_LINEA).Value))) > 0 Then igual = False
            ElseIf CStr(cod.Cells(k, 1).Value) <> CStr(ws.Cells(r, COL_FAB_LINEA).Value) Then
                igual = False
            End If
        End If
    Next r
    If k < n Then igual = False
    OrigenDe = IIf(igual, "example", "edited")
End Function

' Los ejemplos de fabrica, en su orden (columna N)
Private Function ListaFabrica() As Variant
    Dim ws As Worksheet, ultima As Long, v() As String, i As Long
    Set ws = Hoja(HOJA_EJEMPLOS)
    ultima = ws.Cells(ws.Rows.Count, COL_FAB_LISTA).End(xlUp).Row
    If ultima < 2 Then ListaFabrica = Array(): Exit Function
    ReDim v(0 To ultima - 2)
    For i = 2 To ultima
        v(i - 2) = CStr(ws.Cells(i, COL_FAB_LISTA).Value)
    Next i
    ListaFabrica = v
End Function

Private Function ContarFabrica() As Long
    ContarFabrica = UBound(ListaFabrica()) + 1
End Function

Private Function EsDeFabrica(ByVal programa As String) As Boolean
    Dim v As Variant
    For Each v In ListaFabrica()
        If StrComp(CStr(v), Trim$(programa), vbTextCompare) = 0 Then EsDeFabrica = True: Exit Function
    Next v
End Function

' Ejemplos que Restore cambiaria: borrados o con otro texto. Si todos
' estan como de fabrica pero alguno no esta en su sitio (los de fabrica
' van primero, en su orden), cuenta los que estan fuera de sitio
Private Function EjemplosCambiados() As Long
    Dim ws As Worksheet, fab As Variant, i As Long, f As Long, fuera As Long
    Set ws = Hoja(HOJA_EJEMPLOS)
    fab = ListaFabrica()
    For i = 0 To UBound(fab)
        f = FilaPrograma(CStr(fab(i)))
        If f = 0 Then
            EjemplosCambiados = EjemplosCambiados + 1
        ElseIf CStr(ws.Cells(f, COL_ORIGEN).Value) <> "example" Then
            EjemplosCambiados = EjemplosCambiados + 1
        ElseIf CatalogoFuente(CStr(fab(i))) <> FuenteFabrica(CStr(fab(i))) Then
            EjemplosCambiados = EjemplosCambiados + 1
        ElseIf f <> i + 2 Then
            fuera = fuera + 1
        End If
    Next i
    If EjemplosCambiados = 0 Then EjemplosCambiados = fuera
End Function

Private Function FuenteFabrica(ByVal programa As String) As String
    Dim ws As Worksheet, r As Long, s As String, n As Long
    Set ws = Hoja(HOJA_EJEMPLOS)
    For r = 2 To ws.Cells(ws.Rows.Count, COL_FAB_PROG).End(xlUp).Row
        If StrComp(CStr(ws.Cells(r, COL_FAB_PROG).Value), programa, vbTextCompare) = 0 Then
            s = s & IIf(n > 0, vbLf, "") & CStr(ws.Cells(r, COL_FAB_LINEA).Value)
            n = n + 1
        End If
    Next r
    FuenteFabrica = s
End Function

' Escribe el resultado en el panel (verde si OK, rojo si ERR, ambar si
' pregunta) y en la barra de estado, y lo devuelve
Private Function AvisoCatalogo(ByVal texto As String) As String
    Dim eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    With Sim().Range("CATALOGO_AVISO")
        .Value = "'" & texto
        Select Case Left$(texto, 3)
            Case "ERR": .Font.Color = C_CAT_ERR
            Case "ASK": .Font.Color = C_CAT_ASK
            Case Else: .Font.Color = C_CAT_OK
        End Select
    End With
    Application.EnableEvents = eventos
    Estado texto, Left$(texto, 3) = "ERR"
    AvisoCatalogo = texto
End Function

Private Function UltimaFila(ByVal ws As Worksheet) As Long
    UltimaFila = ws.Cells(ws.Rows.Count, COL_PROG).End(xlUp).Row
End Function

' Fila de un programa en la lista (sin distinguir mayusculas); 0 si no esta
Private Function FilaPrograma(ByVal programa As String) As Long
    Dim ws As Worksheet, f As Long
    Set ws = Hoja(HOJA_EJEMPLOS)
    programa = Trim$(programa)
    For f = 2 To UltimaFila(ws)
        If StrComp(CStr(ws.Cells(f, COL_PROG).Value), programa, vbTextCompare) = 0 Then FilaPrograma = f: Exit Function
    Next f
End Function

' Lineas guardadas de un programa (sin CountIf: un * o ? del nombre seria
' un comodin)
Private Function LineasPrograma(ByVal programa As String) As Long
    Dim ws As Worksheet, r As Long
    Set ws = Hoja(HOJA_EJEMPLOS)
    For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If StrComp(CStr(ws.Cells(r, 1).Value), programa, vbTextCompare) = 0 Then LineasPrograma = LineasPrograma + 1
    Next r
End Function

Private Function Cuantos(ByVal ws As Worksheet, ByVal origen As String) As Long
    Cuantos = Application.WorksheetFunction.CountIf(ws.Range(ws.Cells(2, COL_ORIGEN), ws.Cells(UltimaFila(ws) + 1, COL_ORIGEN)), origen)
End Function

' Borra las lineas de un programa (columnas A:B; la lista D:E no se mueve)
Private Sub QuitarLineas(ByVal ws As Worksheet, ByVal programa As String)
    Dim r As Long
    For r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row To 2 Step -1
        If StrComp(CStr(ws.Cells(r, 1).Value), programa, vbTextCompare) = 0 Then ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Delete xlShiftUp
    Next r
End Sub
