Attribute VB_Name = "ModCatalogo"
Option Explicit

' =====================================================================
'  ModCatalogo - el directorio de programas del disco (T28).
'
'  Los programas viven en la hoja oculta _Ejemplos:
'     A programa | B linea     una fila por linea, en orden
'     D lista    | E origen    un programa por fila: "example" (los que trae
'                              el libro) o "user" (guardados con Save as)
'  EJEMPLOS_LISTA (desde D2 hasta el ultimo) alimenta el desplegable
'  EJEMPLO_SEL, que es el programa elegido.
'
'  Rutinas publicas (tambien para la consola, T44):
'    CatalogoListar()          "1. Multiplicacion ...|2. c = a + b ...|..."
'    CatalogoAbrir(programa)     copia el programa al editor y lo elige
'    CatalogoVerificar()       ensambla el editor sin cargarlo: el primer
'                              error con su linea; no toca RAM ni swap
'    CatalogoCargar(programa)    lo abre y lo carga en las paginas virtuales
'                              (LOAD, T21)
'    CatalogoGuardar(programa)   guarda el editor como programa del usuario y
'                              guarda el libro, asi sobrevive a cerrarlo
'    CatalogoBorrar(programa)    quita un programa del usuario
'  Todas devuelven "OK ..." o "ERR ..." (nunca lanzan un error).
'
'  Panel del disco (CATALOGO_*): la lista con lineas y origen y el elegido
'  resaltado, el nombre para guardar y el ultimo resultado (CATALOGO_AVISO).
' =====================================================================

Private Const COL_PROG As Long = 4          ' D: programas de la lista
Private Const COL_ORIGEN As Long = 5        ' E: example o user
Private Const C_CAT_SEL As Long = 13431551   ' FFF2CC: el programa elegido
Private Const C_CAT_PAR As Long = 16447220   ' F4F6FA: filas pares
Private Const C_CAT_OK As Long = 3506772     ' 548235 verde
Private Const C_CAT_ERR As Long = 192        ' C00000 rojo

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
    f = FilaPrograma(programa)
    If f = 0 Then CatalogoAbrir = AvisoCatalogo("ERR no existe el programa " & Trim$(programa)): Exit Function
    programa = CStr(Hoja(HOJA_EJEMPLOS).Cells(f, COL_PROG).Value)
    EjemploCargar programa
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

' Guarda el programa del editor con ese nombre como programa del usuario
' (si ya existia uno del usuario con ese nombre, lo reemplaza; los
' ejemplos del libro no se pisan) y guarda el libro
Public Function CatalogoGuardar(ByVal programa As String) As String
    Dim ws As Worksheet, cod As Range, n As Long, k As Long, f As Long, ultima As Long
    On Error GoTo fallo
    programa = Trim$(programa)
    If Len(programa) = 0 Then CatalogoGuardar = AvisoCatalogo(T("ERR escribe un nombre para el programa")): Exit Function
    If InStr(programa, "|") > 0 Then CatalogoGuardar = AvisoCatalogo(T("ERR el nombre no puede llevar |")): Exit Function
    Set ws = Hoja(HOJA_EJEMPLOS)
    f = FilaPrograma(programa)
    If f > 0 Then
        If CStr(ws.Cells(f, COL_ORIGEN).Value) <> "user" Then
            CatalogoGuardar = AvisoCatalogo("ERR " & programa & T(" es un ejemplo del libro: guarda con otro nombre"))
            Exit Function
        End If
        programa = CStr(ws.Cells(f, COL_PROG).Value)
    End If
    Set cod = Sim().Range("EDITOR_COD")
    For k = cod.Rows.Count To 1 Step -1
        If Len(Trim$(CStr(cod.Cells(k, 1).Value))) > 0 Then n = k: Exit For
    Next k
    If n = 0 Then CatalogoGuardar = AvisoCatalogo(T("ERR el editor est~a vac~io")): Exit Function

    Application.EnableEvents = False
    QuitarLineas ws, programa
    ultima = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For k = 1 To n
        ws.Cells(ultima + k, 1).Value = programa
        ws.Cells(ultima + k, 2).Value = "'" & CStr(cod.Cells(k, 1).Value)
    Next k
    If f = 0 Then
        f = UltimaFila(ws) + 1
        ws.Cells(f, COL_PROG).Value = programa
        ws.Cells(f, COL_ORIGEN).Value = "user"
    End If
    Application.EnableEvents = True
    Elegir programa
    ThisWorkbook.Save                       ' sobrevive a cerrar y reabrir el libro
    CatalogoGuardar = AvisoCatalogo("OK " & programa & T(" guardado en el cat~alogo: ") & n & T(" l~ineas"))
    Exit Function
fallo:
    Application.EnableEvents = True
    CatalogoGuardar = AvisoCatalogo("ERR " & Err.Description)
End Function

' Quita un programa del usuario (los ejemplos del libro se quedan)
Public Function CatalogoBorrar(ByVal programa As String) As String
    Dim ws As Worksheet, f As Long
    On Error GoTo fallo
    Set ws = Hoja(HOJA_EJEMPLOS)
    f = FilaPrograma(programa)
    If f = 0 Then CatalogoBorrar = AvisoCatalogo("ERR no existe el programa " & Trim$(programa)): Exit Function
    If CStr(ws.Cells(f, COL_ORIGEN).Value) <> "user" Then CatalogoBorrar = AvisoCatalogo("ERR " & Trim$(programa) & T(" es un ejemplo del libro")): Exit Function
    programa = CStr(ws.Cells(f, COL_PROG).Value)
    Application.EnableEvents = False
    QuitarLineas ws, programa
    ws.Range(ws.Cells(f, COL_PROG), ws.Cells(f, COL_ORIGEN)).Delete xlShiftUp
    Application.EnableEvents = True
    If StrComp(CStr(Sim().Range("EJEMPLO_SEL").Value), programa, vbTextCompare) = 0 Then Elegir CStr(ws.Cells(2, COL_PROG).Value) Else CatalogoPintar
    ThisWorkbook.Save
    CatalogoBorrar = AvisoCatalogo("OK " & programa & T(" borrado del cat~alogo"))
    Exit Function
fallo:
    Application.EnableEvents = True
    CatalogoBorrar = AvisoCatalogo("ERR " & Err.Description)
End Function

' =====================================================================
'  PANEL DEL DISCO
' =====================================================================
' La lista (CATALOGO_LISTA: # | programa | lineas | origen), el elegido
' resaltado y la cuenta en el titulo. Si hay mas programas que filas, la
' lista se desplaza para que el elegido se vea, y la ultima fila dice
' cuantos quedan fuera (T29)
Public Sub CatalogoPintar()
    Dim ws As Worksheet, lista As Range, f As Long, k As Long, n As Long, nom As String, sel As String, eventos As Boolean
    Dim filas As Long, desde As Long, q As Long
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
            If k = filas And n > filas Then
                .Cells(1, 1).Value = ""
                .Cells(1, 2).Value = "+" & (n - filas + 1) & T(" m~as en el desplegable Program")
                .Cells(1, 14).Value = ""
                .Cells(1, 16).Value = ""
                .Interior.Color = C_CAT_PAR
            ElseIf desde + k <= n Then
                nom = CStr(ws.Cells(f, COL_PROG).Value)
                .Cells(1, 1).Value = desde + k
                .Cells(1, 2).Value = "'" & nom
                .Cells(1, 14).Value = LineasPrograma(nom)
                .Cells(1, 16).Value = CStr(ws.Cells(f, COL_ORIGEN).Value)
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
    Sim().Range("CATALOGO_TITULO").Value = "Program catalog " & ChrW(183) & " " & n & " programs (" & _
        Cuantos(ws, "example") & " examples, " & Cuantos(ws, "user") & " yours)"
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

' Escribe el resultado en el panel (verde si OK, rojo si ERR) y en la barra
' de estado, y lo devuelve
Private Function AvisoCatalogo(ByVal texto As String) As String
    Dim eventos As Boolean
    eventos = Application.EnableEvents
    Application.EnableEvents = False
    With Sim().Range("CATALOGO_AVISO")
        .Value = "'" & texto
        .Font.Color = IIf(Left$(texto, 3) = "ERR", C_CAT_ERR, C_CAT_OK)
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
