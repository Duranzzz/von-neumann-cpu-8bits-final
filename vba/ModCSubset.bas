Attribute VB_Name = "ModCSubset"
Option Explicit

' =====================================================================
'  ModCSubset - subconjunto didactico de C/C++ traducido a la ISA del
'  simulador (T42).
'
'  No es un compilador de C++: dentro del libro, sin programas externos,
'  traduce unas pocas construcciones a ASM real de la CPU. Ese ASM entra
'  despues por el camino de siempre: se copia al editor del simulador y
'  LOAD lo ensambla y lo carga en las paginas virtuales. Nada se calcula
'  fuera de la CPU.
'
'  Hoja "C++ (subconjunto)" (HOJA_CPP):
'    CPP_FUENTE     el codigo C, 40 lineas
'    CPP_ASM        el ASM generado; CPP_ASMLINEA, la linea de C de cada
'                  instruccion
'    CPP_MENSAJE    el resultado o el error, con su linea
'    CPP_VARS       variable | direccion | valor
'    CPP_EJEMPLO    el ejemplo elegido (hoja oculta _EjemplosC)
'  Botones: Abrir (el ejemplo), Compilar (solo traduce), Compilar y cargar
'  (traduce, copia el ASM al editor y pulsa LOAD) y Variables (lee sus
'  valores en memoria con MmuLeerVirtual: no cuenta accesos).
'
'  Subconjunto (una sentencia por linea):
'    int main() {  ...  }          opcional; return 0; termina (HLT)
'    int x;   int x = expr;        tambien char, unsigned char, uint8_t:
'                                  todos de 8 bits sin signo (0-255)
'    x = expr;  x += expr;  x -= expr;  x++;  x--;  ++x;  --x;
'    if (a OP b) {  ...  } else {  ...  }
'    while (a OP b) {  ...  }
'    expr = valor { + valor | - valor }; valor = variable o numero
'    (0-255, decimal o 0x..); OP = == != < > <= >= (comparan sin signo)
'    comentarios con //
'  Aritmetica modulo 256 (255 + 1 = 0, 0 - 1 = 255). Las variables son
'  globales, se declaran fuera de if y while y viven en 100h, 101h...
'  (pagina 8); cada declaracion se inicializa al ejecutarse (sin valor,
'  a 0). AX acumula y BX lleva el segundo operando; CX y DX no se usan.
'  El ASM tiene que caber en las 40 lineas del editor del simulador.
'
'  Traduccion de una condicion: se salta al final del bloque (o al else)
'  cuando es FALSA, con CMP y un salto sin signo:
'    a == b  CMP a,b  JNZ      a != b  CMP a,b  JZ
'    a <  b  CMP a,b  JNC      a >= b  CMP a,b  JC
'    a >  b  CMP b,a  JNC      a <= b  CMP b,a  JC
' =====================================================================

Public Const HOJA_CPP As String = "C++ (subconjunto)"
Private Const HOJA_CPPEJ As String = "_EjemplosC"
Private Const CPP_LINEAS As Long = 40          ' lineas de C y de ASM (las del editor)
Private Const CPP_DATOS As Long = &H100         ' primera variable
Private Const CPP_MAXVAR As Long = 32           ' 100h-11Fh
Private Const CPP_FIN As String = "fin"         ' etiqueta del HLT final (return)

' ASM generado
Private mNAsm As Long
Private mAsmEtq(1 To 200) As String            ' etiqueta de la instruccion
Private mAsmIns(1 To 200) As String            ' instruccion
Private mAsmCom(1 To 200) As String            ' comentario (la linea de C)
Private mAsmLin(1 To 200) As Long              ' linea de C
Private mAsmTam(1 To 200) As Long              ' bytes
Private mEtqPend As String                     ' etiqueta para la proxima instruccion
Private mAlias As Object                       ' etiqueta -> la que ocupa su sitio
Private mNEtq As Long
Private mComentada As Long                     ' ultima linea de C ya comentada
' variables (en C, mayusculas y minusculas son distintas)
Private mVars As Object                        ' nombre -> indice (0..)
Private mVarNom(0 To 63) As String
Private mVarLin(0 To 63) As Long
' bloques abiertos: tipo (MAIN, IF, ELSE, WHILE), etiquetas y linea
Private mNBlq As Long
Private mBlqTipo(1 To 40) As String
Private mBlqA(1 To 40) As String
Private mBlqB(1 To 40) As String
Private mBlqLin(1 To 40) As Long
Private mHayMain As Boolean
Private mMainCerrado As Boolean
Private mElseSiguiente As Long                 ' linea "else {" ya abierta por el "}" anterior
Private mUsaFin As Boolean
' error
Private mErrLin As Long
Private mErrTxt As String
' el codigo C que se traduce
Private mFuente(1 To CPP_LINEAS) As String

' =====================================================================
'  BOTONES
' =====================================================================
Public Sub Btn_CppAbrir()
    On Error GoTo fallo
    CppAbrir CStr(Hoja(HOJA_CPP).Range("CPP_EJEMPLO").Value)
    Exit Sub
fallo:
    CppMensaje "Error interno: " & Err.Description, True
End Sub

Public Sub Btn_CppCompilar()
    On Error GoTo fallo
    CppCompilar
    Exit Sub
fallo:
    CppMensaje "Error interno: " & Err.Description, True
End Sub

Public Sub Btn_CppCargar()
    On Error GoTo fallo
    If Left$(CppCargar(), 2) = "OK" Then Sim().Activate
    Exit Sub
fallo:
    CppMensaje "Error interno: " & Err.Description, True
End Sub

Public Sub Btn_CppVariables()
    On Error GoTo fallo
    CppVariables
    Exit Sub
fallo:
    CppMensaje "Error interno: " & Err.Description, True
End Sub

' =====================================================================
'  RUTINAS PUBLICAS (botones y pruebas)
' =====================================================================
' Copia un ejemplo de _EjemplosC (A nombre | B linea) a CPP_FUENTE
Public Function CppAbrir(ByVal ejemplo As String) As String
    Dim ws As Worksheet, r As Long, ultima As Long, k As Long, src As Range
    Set ws = Hoja(HOJA_CPPEJ)
    Set src = Hoja(HOJA_CPP).Range("CPP_FUENTE")
    src.ClearContents
    src.Interior.Color = RGB(255, 255, 255)
    ultima = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To ultima
        If CStr(ws.Cells(r, 1).Value) = ejemplo Then
            k = k + 1
            If k > CPP_LINEAS Then Exit For
            src.Cells(k, 1).Value = "'" & CStr(ws.Cells(r, 2).Value)
        End If
    Next r
    If k = 0 Then
        CppAbrir = CppMensaje(T("ERR no existe el ejemplo ") & ejemplo, True)
    Else
        CppAbrir = CppMensaje("OK " & ejemplo & T(": ") & k & T(" l~ineas. Compilar lo traduce a ASM; Compilar y cargar lo carga en el simulador."), False)
    End If
End Function

' Traduce CPP_FUENTE y muestra el ASM, sus lineas de C y las variables.
' No toca el simulador. "OK n instrucciones, m bytes" o "ERR linea n: ..."
Public Function CppCompilar() As String
    Dim ws As Worksheet, k As Long, total As Long
    Set ws = Hoja(HOJA_CPP)
    For k = 1 To CPP_LINEAS
        mFuente(k) = CStr(ws.Range("CPP_FUENTE").Cells(k, 1).Value)
    Next k
    ws.Range("CPP_FUENTE").Interior.Color = RGB(255, 255, 255)
    ws.Range("CPP_ASM").ClearContents
    ws.Range("CPP_ASMLINEA").ClearContents
    ws.Range("CPP_VARS").ClearContents
    If Not Traducir() Then
        If mErrLin >= 1 And mErrLin <= CPP_LINEAS Then ws.Range("CPP_FUENTE").Cells(mErrLin, 1).Interior.Color = RGB(255, 199, 206)
        CppCompilar = CppMensaje(T("ERR l~inea ") & mErrLin & ": " & mErrTxt, True)
        Exit Function
    End If
    For k = 1 To mNAsm
        ws.Range("CPP_ASM").Cells(k, 1).Value = "'" & AsmTexto(k)
        ws.Range("CPP_ASMLINEA").Cells(k, 1).Value = mAsmLin(k)
        total = total + mAsmTam(k)
    Next k
    For k = 0 To mVars.Count - 1
        ws.Range("CPP_VARS").Cells(k + 1, 1).Value = "'" & mVarNom(k)
        ws.Range("CPP_VARS").Cells(k + 1, 2).Value = "'" & HexV(CPP_DATOS + k)
    Next k
    CppCompilar = CppMensaje("OK " & mNAsm & T(" instrucciones de ASM, ") & total & T(" bytes de c~odigo y ") & mVars.Count & _
                           T(" variables (desde 100h). Compilar y cargar las lleva al simulador."), False)
End Function

' Traduce y, si va bien, copia el ASM al editor del simulador y pulsa LOAD:
' el ensamblador y el cargador de siempre lo llevan a las paginas
' virtuales. Un error de traduccion no toca el programa cargado.
Public Function CppCargar() As String
    Dim res As String, cod As Range, k As Long
    res = CppCompilar()
    If Left$(res, 2) <> "OK" Then CppCargar = res: Exit Function
    Set cod = Sim().Range("EDITOR_COD")
    Application.EnableEvents = False
    cod.ClearContents
    For k = 1 To mNAsm
        cod.Cells(k, 1).Value = "'" & AsmTexto(k)
    Next k
    Application.EnableEvents = True
    EditorColorearTodo
    CpuSet R_ELEGIDO, 0                 ' LOAD ensambla el editor, no el programa del catalogo
    Btn_Load
    res = CStr(Sim().Range("ESTADO").Value)
    If CpuNum(R_PROGOK) = 1 And Left$(res, 16) = "Programa cargado" Then
        CppCargar = CppMensaje("OK " & res & T(" En la hoja Simulador: RUN o STEP; despu~es, Variables muestra sus valores."), False)
    Else
        CppCargar = CppMensaje(T("ERR el programa no se carg~o: ") & res, True)
    End If
End Function

' Lee cada variable en su direccion virtual (sin contar accesos ni tocar
' los bits R y D) y la escribe en CPP_VARS. "x=5 y=7"
Public Function CppVariables() As String
    Dim ws As Worksheet, k As Long, s As String, v As Long, nom As String
    Set ws = Hoja(HOJA_CPP)
    For k = 1 To CPP_MAXVAR
        nom = CStr(ws.Range("CPP_VARS").Cells(k, 1).Value)
        If Len(nom) = 0 Then Exit For
        v = MmuLeerVirtual(CPP_DATOS + k - 1)
        ws.Range("CPP_VARS").Cells(k, 3).Value = v
        s = s & IIf(Len(s) > 0, " ", "") & nom & "=" & v
    Next k
    CppVariables = s
End Function

' Pruebas: escribe el codigo (lineas separadas por "|"), compila, carga y
' ejecuta hasta HLT con la CPU real; "HALT | x=.. y=.." o el error
Public Function Test_Cpp(ByVal lineas As String, ByVal maxMicro As Long) As String
    Dim res As String
    On Error GoTo fallo
    EscribirFuente lineas
    res = CppCargar()
    If Left$(res, 2) <> "OK" Then Test_Cpp = res: Exit Function
    res = Test_Correr(maxMicro)
    Test_Cpp = Left$(res, InStr(res & " ", " ") - 1) & " | " & CppVariables()
    Exit Function
fallo:
    Test_Cpp = "ERR " & Err.Description
End Function

' Pruebas: escribe el codigo y solo lo traduce (lo mismo que Compilar)
Public Function Test_CppTraducir(ByVal lineas As String) As String
    On Error GoTo fallo
    EscribirFuente lineas
    Test_CppTraducir = CppCompilar()
    Exit Function
fallo:
    Test_CppTraducir = "ERR " & Err.Description
End Function

' El codigo C de las pruebas (lineas separadas por "|") en CPP_FUENTE
Private Sub EscribirFuente(ByVal lineas As String)
    Dim v As Variant, k As Long, src As Range
    Set src = Hoja(HOJA_CPP).Range("CPP_FUENTE")
    src.ClearContents
    v = Split(lineas, "|")
    For k = 0 To UBound(v)
        If k + 1 > CPP_LINEAS Then Exit For
        src.Cells(k + 1, 1).Value = "'" & CStr(v(k))
    Next k
End Sub

' =====================================================================
'  TRADUCCION
' =====================================================================
Private Function Traducir() As Boolean
    Dim i As Long, tk() As String, n As Long
    mNAsm = 0: mEtqPend = "": mNEtq = 0: mComentada = 0
    Set mAlias = CreateObject("Scripting.Dictionary")
    Set mVars = CreateObject("Scripting.Dictionary")
    mVars.CompareMode = vbBinaryCompare
    mNBlq = 0: mHayMain = False: mMainCerrado = False: mElseSiguiente = 0: mUsaFin = False
    mErrLin = 0: mErrTxt = ""

    For i = 1 To CPP_LINEAS
        If Not Tokens(i, mFuente(i), tk, n) Then Exit Function
        If n > 0 Then
            If i = mElseSiguiente Then
                ' "else {" que ya abrio el "}" de la linea anterior
                If Not (n = 2 And tk(1) = "{") Then Falla i, T("despu~es de else va { en la misma l~inea"): Exit Function
            Else
                If mMainCerrado Then Falla i, T("hay c~odigo despu~es de cerrar main"): Exit Function
                If Not Sentencia(i, tk, n) Then Exit Function
            End If
        End If
    Next i
    If mNBlq > 0 Then
        Falla mBlqLin(mNBlq), T("falta la } que cierra el ") & LCase$(NombreBloque(mBlqTipo(mNBlq))) & T(" de esta l~inea")
        Exit Function
    End If
    ' el HLT final: lo que quede pendiente (etiquetas de fin de bloque y
    ' de return) se pone en el
    If mUsaFin Then PonerEtiqueta CPP_FIN
    Emitir "HLT", 1, 0
    If mNAsm > CPP_LINEAS Then
        Falla UltimaLineaC(), T("el ASM generado ocupa ") & mNAsm & T(" l~ineas y el editor del simulador tiene ") & CPP_LINEAS & _
              T(": hay que acortar el programa")
        Exit Function
    End If
    If BytesCodigo() > &H100 Then
        Falla UltimaLineaC(), T("el c~odigo ocupa ") & BytesCodigo() & T(" bytes y solo caben 256 (000h-0FFh)")
        Exit Function
    End If
    Traducir = True
End Function

' Una sentencia (una linea con tokens)
Private Function Sentencia(ByVal i As Long, tk() As String, ByVal n As Long) As Boolean
    Dim p As Long
    Select Case tk(0)
        Case "}"
            If n = 1 Then
                Sentencia = CerrarBloque(i, False)
            ElseIf n = 3 And tk(1) = "else" And tk(2) = "{" Then
                Sentencia = CerrarBloque(i, True)
            ElseIf n >= 3 And tk(1) = "else" And tk(2) = "if" Then
                Falla i, T("else if no est~a admitido: pon el if dentro del else")
            Else
                Falla i, T("despu~es de } solo puede ir else {")
            End If
        Case "else"
            Falla i, T("else sin el if de antes: va justo despu~es de su }")
        Case "if", "while"
            Sentencia = Control(i, tk, n)
        Case "return"
            Sentencia = Retorno(i, tk, n)
        Case "int", "char", "unsigned", "uint8_t"
            If n >= 4 Then
                If tk(1) = "main" And tk(2) = "(" Then Sentencia = AbrirMain(i, tk, n): Exit Function
            End If
            Sentencia = Declaracion(i, tk, n)
        Case "++", "--"
            If n <> 3 Then Falla i, T("se esperaba ") & tk(0) & T("variable;"): Exit Function
            If tk(2) <> ";" Then Falla i, T("falta ; al final"): Exit Function
            Sentencia = Incremento(i, tk(1), tk(0))
        Case Else
            If NoAdmitida(i, tk(0)) Then Exit Function
            If Not EsNombre(tk(0)) Then Falla i, T("no se entiende la l~inea: empieza por ") & tk(0): Exit Function
            Sentencia = Asignacion(i, tk, n)
    End Select
End Function

' int main() {   o   int main(void) {
Private Function AbrirMain(ByVal i As Long, tk() As String, ByVal n As Long) As Boolean
    Dim bien As Boolean
    If tk(0) <> "int" Then Falla i, T("main se declara como int main() {"): Exit Function
    If n = 5 Then bien = (tk(3) = ")" And tk(4) = "{")
    If n = 6 Then bien = (tk(3) = "void" And tk(4) = ")" And tk(5) = "{")
    If Not bien Then Falla i, T("main se escribe int main() { con la llave en la misma l~inea"): Exit Function
    If mHayMain Then Falla i, T("main ya est~a abierto"): Exit Function
    If mNAsm > 0 Or mNBlq > 0 Then Falla i, T("main tiene que ser lo primero del programa"): Exit Function
    mHayMain = True
    Empujar "MAIN", "", "", i
    AbrirMain = True
End Function

Private Function Retorno(ByVal i As Long, tk() As String, ByVal n As Long) As Boolean
    Dim v As Long
    If tk(n - 1) <> ";" Then Falla i, T("falta ; al final"): Exit Function
    If n = 3 Then
        If Not LeerNum(i, tk(1), v) Then Exit Function
    ElseIf n <> 2 Then
        Falla i, T("return admite solo un n~umero: return 0;"): Exit Function
    End If
    ' si lo siguiente es la } que cierra main, el HLT final ya va detras
    If Not SigueCierreMain(i) Then
        Emitir "JMP " & CPP_FIN, 2, i
        mUsaFin = True
    End If
    Retorno = True
End Function

' int x;  int x = expr;  (char, unsigned [char|int], uint8_t)
Private Function Declaracion(ByVal i As Long, tk() As String, ByVal n As Long) As Boolean
    Dim p As Long, nom As String, idx As Long
    p = 1
    If tk(0) = "unsigned" Then
        If n > 1 Then
            If tk(1) = "char" Or tk(1) = "int" Then p = 2
        End If
    End If
    If n <= p Then Falla i, T("falta el nombre de la variable"): Exit Function
    nom = tk(p)
    If Not EsNombre(nom) Or EsReservada(nom) Then Falla i, T("nombre de variable no v~alido: ") & nom: Exit Function
    If mNBlq > 0 Then
        If mBlqTipo(mNBlq) <> "MAIN" Then Falla i, T("declara las variables fuera de if y while (al principio)"): Exit Function
    End If
    If mVars.Exists(nom) Then Falla i, T("la variable ") & nom & T(" ya est~a declarada en la l~inea ") & mVarLin(mVars(nom)): Exit Function
    If mVars.Count >= CPP_MAXVAR Then Falla i, T("demasiadas variables: caben ") & CPP_MAXVAR & " (100h-11Fh)": Exit Function
    If tk(n - 1) <> ";" Then Falla i, T("falta ; al final"): Exit Function
    If n > p + 2 Then
        If tk(p + 1) = "," Then Falla i, T("declara una sola variable por l~inea"): Exit Function
        If tk(p + 1) <> "=" Then Falla i, T("se esperaba = o ; despu~es de ") & nom: Exit Function
    ElseIf n <> p + 2 Then
        Falla i, T("se esperaba = o ; despu~es de ") & nom: Exit Function
    End If
    ' el valor inicial se calcula antes de que la variable exista: int x = x;
    ' no vale
    If n > p + 2 Then
        If Not Expresion(i, tk, p + 2, n - 2, "", False) Then Exit Function
    Else
        Emitir "MOV AX, 0", 2, i
    End If
    idx = mVars.Count
    mVars.Add nom, idx
    mVarNom(idx) = nom
    mVarLin(idx) = i
    Emitir "STORE [" & DirVar(nom) & "], AX", 2, i
    Declaracion = True
End Function

' x = expr;  x += expr;  x -= expr;  x++;  x--;
Private Function Asignacion(ByVal i As Long, tk() As String, ByVal n As Long) As Boolean
    Dim nom As String
    nom = tk(0)
    If n < 2 Then Falla i, T("se esperaba =, +=, -=, ++ o -- despu~es de ") & nom: Exit Function
    If tk(n - 1) <> ";" Then Falla i, T("falta ; al final"): Exit Function
    If Not Declarada(i, nom) Then Exit Function
    Select Case tk(1)
        Case "++", "--"
            If n <> 3 Then Falla i, T("se esperaba ") & nom & tk(1) & ";": Exit Function
            Asignacion = Incremento(i, nom, tk(1))
            Exit Function
        Case "="
            If n < 4 Then Falla i, T("falta el valor despu~es de ="): Exit Function
            If Not Expresion(i, tk, 2, n - 2, "", False) Then Exit Function
        Case "+=", "-="
            If n < 4 Then Falla i, T("falta el valor despu~es de ") & tk(1): Exit Function
            If Not Expresion(i, tk, 2, n - 2, nom, tk(1) = "-=") Then Exit Function
        Case Else
            If tk(1) = "*=" Or tk(1) = "/=" Or tk(1) = "*" Or tk(1) = "/" Then
                Falla i, T("solo se admiten + y -")
            Else
                Falla i, T("se esperaba =, +=, -=, ++ o -- despu~es de ") & nom
            End If
            Exit Function
    End Select
    Emitir "STORE [" & DirVar(nom) & "], AX", 2, i
    Asignacion = True
End Function

Private Function Incremento(ByVal i As Long, ByVal nom As String, ByVal oper As String) As Boolean
    If Not EsNombre(nom) Then Falla i, T("se esperaba una variable: ") & nom: Exit Function
    If Not Declarada(i, nom) Then Exit Function
    Emitir "LOAD AX, [" & DirVar(nom) & "]", 2, i
    Emitir IIf(oper = "++", "INC AX", "DEC AX"), 1, i
    Emitir "STORE [" & DirVar(nom) & "], AX", 2, i
    Incremento = True
End Function

' Evalua en AX los valores de tk(desde..hasta), unidos con + y -. Con
' base, empieza por esa variable (x += ...); con restar, cambia el signo
' de todos los valores (x -= a - b es x - a + b)
Private Function Expresion(ByVal i As Long, tk() As String, ByVal desde As Long, ByVal hasta As Long, _
                           ByVal base As String, ByVal restar As Boolean) As Boolean
    Dim k As Long, signo As String, efectivo As String, primero As Boolean
    If desde > hasta Then Falla i, T("falta un valor"): Exit Function
    primero = True
    If Len(base) > 0 Then
        Emitir "LOAD AX, [" & DirVar(base) & "]", 2, i
        primero = False
    End If
    If tk(desde) = "-" And primero Then Falla i, T("un valor negativo no cabe en 8 bits sin signo: escribe 255 en vez de -1"): Exit Function
    k = desde
    signo = "+"
    Do
        If Not ValorValido(i, tk(k)) Then Exit Function
        efectivo = signo
        If restar Then efectivo = IIf(signo = "+", "-", "+")
        If primero Then
            CargarAX i, tk(k)              ' sin base, el primer valor va con +
            primero = False
        Else
            Operar i, IIf(efectivo = "+", "ADD", "SUB"), tk(k)
        End If
        k = k + 1
        If k > hasta Then Exit Do
        Select Case tk(k)
            Case "+", "-": signo = tk(k)
            Case "*", "/", "%": Falla i, T("solo se admiten + y -"): Exit Function
            Case "(", ")": Falla i, T("las expresiones no llevan par~entesis"): Exit Function
            Case Else: Falla i, T("se esperaba + o - antes de ") & tk(k): Exit Function
        End Select
        k = k + 1
        If k > hasta Then Falla i, T("falta un valor despu~es de ") & signo: Exit Function
    Loop
    Expresion = True
End Function

' if (a OP b) {   while (a OP b) {
Private Function Control(ByVal i As Long, tk() As String, ByVal n As Long) As Boolean
    Dim etqA As String, etqB As String
    If n < 3 Then Falla i, tk(0) & T(" necesita una condici~on entre par~entesis y {"): Exit Function
    If tk(1) <> "(" Then Falla i, T("falta ( despu~es de ") & tk(0): Exit Function
    If tk(n - 1) <> "{" Then Falla i, T("abre el bloque con { en la misma l~inea"): Exit Function
    If tk(n - 2) <> ")" Then Falla i, T("falta ) antes de {"): Exit Function
    If n <> 7 Then
        Falla i, T("la condici~on compara dos valores: (a OP b), con OP = == != < > <= >=")
        Exit Function
    End If
    If tk(0) = "while" Then
        etqA = EtiquetaNueva(): etqB = EtiquetaNueva()
        PonerEtiqueta etqA                 ' la condicion se vuelve a evaluar en cada vuelta
        If Not Condicion(i, tk(2), tk(3), tk(4), etqB) Then Exit Function
        Empujar "WHILE", etqA, etqB, i
    Else
        etqA = EtiquetaNueva()
        If Not Condicion(i, tk(2), tk(3), tk(4), etqA) Then Exit Function
        Empujar "IF", etqA, "", i
    End If
    Control = True
End Function

' Salta a destino si la condicion a OP b es falsa (comparacion sin signo)
Private Function Condicion(ByVal i As Long, ByVal a As String, ByVal oper As String, ByVal b As String, _
                           ByVal destino As String) As Boolean
    If Not ValorValido(i, a) Then Exit Function
    If Not ValorValido(i, b) Then Exit Function
    Select Case oper
        Case "==": Comparar i, a, b: Emitir "JNZ " & destino, 2, i
        Case "!=": Comparar i, a, b: Emitir "JZ " & destino, 2, i
        Case "<": Comparar i, a, b: Emitir "JNC " & destino, 2, i
        Case ">=": Comparar i, a, b: Emitir "JC " & destino, 2, i
        Case ">": Comparar i, b, a: Emitir "JNC " & destino, 2, i
        Case "<=": Comparar i, b, a: Emitir "JC " & destino, 2, i
        Case Else
            Falla i, T("comparaci~on no admitida: ") & oper & T(" (usa == != < > <= >=)")
            Exit Function
    End Select
    Condicion = True
End Function

' } y } else {
Private Function CerrarBloque(ByVal i As Long, ByVal conElse As Boolean) As Boolean
    Dim tipo As String, etqA As String, etqB As String, sig As Long, tk() As String, n As Long
    If mNBlq = 0 Then Falla i, T("} sin un bloque abierto"): Exit Function
    tipo = mBlqTipo(mNBlq): etqA = mBlqA(mNBlq): etqB = mBlqB(mNBlq)
    ' un else en la linea siguiente cuenta como "} else {"
    If tipo = "IF" And Not conElse Then
        sig = SiguienteLinea(i)
        If sig > 0 Then
            If Tokens(sig, mFuente(sig), tk, n) Then
                If n > 0 Then
                    If tk(0) = "else" Then conElse = True: mElseSiguiente = sig
                End If
            End If
        End If
    End If
    If conElse And tipo <> "IF" Then Falla i, T("else sin if: este } cierra un ") & LCase$(NombreBloque(tipo)): Exit Function
    mNBlq = mNBlq - 1
    Select Case tipo
        Case "MAIN"
            mMainCerrado = True
        Case "WHILE"
            Emitir "JMP " & etqA, 2, i
            PonerEtiqueta etqB
        Case "IF"
            If conElse Then
                etqB = EtiquetaNueva()
                Emitir "JMP " & etqB, 2, i
                PonerEtiqueta etqA
                Empujar "ELSE", etqB, "", i
            Else
                PonerEtiqueta etqA
            End If
        Case "ELSE"
            PonerEtiqueta etqA
    End Select
    CerrarBloque = True
End Function

' =====================================================================
'  EMISION
' =====================================================================
' Una instruccion; la etiqueta pendiente va con ella y el comentario con
' la linea de C, solo en la primera instruccion de cada linea
Private Sub Emitir(ByVal ins As String, ByVal tam As Long, ByVal i As Long)
    If mNAsm >= UBound(mAsmIns) Then mNAsm = mNAsm + 1: Exit Sub     ' cuenta lo que sobra
    mNAsm = mNAsm + 1
    mAsmIns(mNAsm) = ins
    mAsmTam(mNAsm) = tam
    mAsmLin(mNAsm) = i
    mAsmEtq(mNAsm) = mEtqPend: mEtqPend = ""
    mAsmCom(mNAsm) = ""
    If i > 0 And i <> mComentada Then
        mAsmCom(mNAsm) = i & ": " & Trim$(QuitarComentarioC(mFuente(i)))
        mComentada = i
    ElseIf i = 0 Then
        mAsmCom(mNAsm) = "fin del programa"
    End If
End Sub

' La etiqueta va en la proxima instruccion; si ya hay una esperando, las
' dos nombran el mismo sitio
Private Sub PonerEtiqueta(ByVal etq As String)
    If Len(mEtqPend) > 0 Then
        mAlias(etq) = mEtqPend
    Else
        mEtqPend = etq
    End If
End Sub

Private Function EtiquetaNueva() As String
    mNEtq = mNEtq + 1
    EtiquetaNueva = "L" & mNEtq
End Function

' Texto de una linea de ASM: [etiqueta:] instruccion [; comentario], con
' los saltos ya dirigidos a la etiqueta que de verdad existe
Private Function AsmTexto(ByVal k As Long) As String
    Dim s As String, p As Long, destino As String
    s = mAsmIns(k)
    If Left$(s, 1) = "J" Then
        p = InStr(s, " ")
        destino = Mid$(s, p + 1)
        Do While mAlias.Exists(destino)
            destino = mAlias(destino)
        Loop
        s = Left$(s, p) & destino
    End If
    If Len(mAsmEtq(k)) > 0 Then s = mAsmEtq(k) & ": " & s
    If Len(mAsmCom(k)) > 0 Then s = s & "    ; " & mAsmCom(k)
    AsmTexto = s
End Function

Private Function BytesCodigo() As Long
    Dim k As Long
    For k = 1 To mNAsm
        If k <= UBound(mAsmTam) Then BytesCodigo = BytesCodigo + mAsmTam(k)
    Next k
End Function

' AX <- valor (MOV o LOAD)
Private Sub CargarAX(ByVal i As Long, ByVal operando As String)
    Dim v As Long
    If EsNombre(operando) Then
        Emitir "LOAD AX, [" & DirVar(operando) & "]", 2, i
    Else
        LeerNum i, operando, v
        Emitir "MOV AX, " & v, 2, i
    End If
End Sub

' AX <- AX op valor (ADD o SUB); una variable pasa antes por BX
Private Sub Operar(ByVal i As Long, ByVal mn As String, ByVal operando As String)
    Dim v As Long
    If EsNombre(operando) Then
        Emitir "LOAD BX, [" & DirVar(operando) & "]", 2, i
        Emitir mn & " AX, BX", 1, i
    Else
        LeerNum i, operando, v
        Emitir mn & " AX, " & v, 2, i
    End If
End Sub

' CMP a, b (a en AX; b inmediato o en BX)
Private Sub Comparar(ByVal i As Long, ByVal a As String, ByVal b As String)
    Dim v As Long
    CargarAX i, a
    If EsNombre(b) Then
        Emitir "LOAD BX, [" & DirVar(b) & "]", 2, i
        Emitir "CMP AX, BX", 1, i
    Else
        LeerNum i, b, v
        Emitir "CMP AX, " & v, 2, i
    End If
End Sub

' Direccion de una variable: 100h + su indice
Private Function DirVar(ByVal nom As String) As String
    DirVar = HexV(CPP_DATOS + mVars(nom))
End Function

' =====================================================================
'  BLOQUES
' =====================================================================
Private Sub Empujar(ByVal tipo As String, ByVal etqA As String, ByVal etqB As String, ByVal i As Long)
    mNBlq = mNBlq + 1
    mBlqTipo(mNBlq) = tipo: mBlqA(mNBlq) = etqA: mBlqB(mNBlq) = etqB: mBlqLin(mNBlq) = i
End Sub

Private Function NombreBloque(ByVal tipo As String) As String
    Select Case tipo
        Case "MAIN": NombreBloque = "main"
        Case "IF": NombreBloque = "if"
        Case "ELSE": NombreBloque = "else"
        Case Else: NombreBloque = "while"
    End Select
End Function

' La primera linea con algo despues de la i (0 si no hay)
Private Function SiguienteLinea(ByVal i As Long) As Long
    Dim k As Long
    For k = i + 1 To CPP_LINEAS
        If Len(Trim$(QuitarComentarioC(mFuente(k)))) > 0 Then SiguienteLinea = k: Exit Function
    Next k
End Function

' True si lo siguiente a la linea i es la } que cierra main
Private Function SigueCierreMain(ByVal i As Long) As Boolean
    Dim sig As Long
    If mNBlq <> 1 Then Exit Function
    If mBlqTipo(1) <> "MAIN" Then Exit Function
    sig = SiguienteLinea(i)
    If sig = 0 Then Exit Function
    SigueCierreMain = (Trim$(QuitarComentarioC(mFuente(sig))) = "}")
End Function

Private Function UltimaLineaC() As Long
    Dim k As Long
    For k = CPP_LINEAS To 1 Step -1
        If Len(Trim$(QuitarComentarioC(mFuente(k)))) > 0 Then UltimaLineaC = k: Exit Function
    Next k
    UltimaLineaC = 1
End Function

' =====================================================================
'  LEXICO
' =====================================================================
Private Function QuitarComentarioC(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "//")
    If p > 0 Then s = Left$(s, p - 1)
    QuitarComentarioC = Replace(s, vbTab, " ")
End Function

' Parte la linea en tokens: nombres, numeros y operadores (los de dos
' caracteres primero). False con un caracter que el subconjunto no admite
Private Function Tokens(ByVal i As Long, ByVal linea As String, tk() As String, ByRef n As Long) As Boolean
    Dim s As String, p As Long, c As String, ini As Long, dos As String
    ReDim tk(0 To 60)
    n = 0
    s = QuitarComentarioC(linea)
    If InStr(s, "/*") > 0 Then Falla i, T("los comentarios /* */ no est~an admitidos: usa //"): Exit Function
    p = 1
    Do While p <= Len(s)
        c = Mid$(s, p, 1)
        If c = " " Then
            p = p + 1
        ElseIf EsLetra(c) Then
            ini = p
            Do While p <= Len(s)
                If Not (EsLetra(Mid$(s, p, 1)) Or EsCifra(Mid$(s, p, 1))) Then Exit Do
                p = p + 1
            Loop
            If Not Agregar(i, tk, n, Mid$(s, ini, p - ini)) Then Exit Function
        ElseIf EsCifra(c) Then
            ini = p
            Do While p <= Len(s)
                If Not (EsLetra(Mid$(s, p, 1)) Or EsCifra(Mid$(s, p, 1))) Then Exit Do
                p = p + 1
            Loop
            If Not Agregar(i, tk, n, Mid$(s, ini, p - ini)) Then Exit Function
        Else
            dos = Mid$(s, p, 2)
            Select Case dos
                Case "==", "!=", "<=", ">=", "+=", "-=", "++", "--", "*=", "/=", "&&", "||", "<<", ">>"
                    If dos = "&&" Or dos = "||" Then Falla i, T("&& y || no est~an admitidos: una sola comparaci~on por condici~on"): Exit Function
                    If dos = "<<" Or dos = ">>" Then Falla i, T("<< y >> no est~an admitidos (tampoco cin ni cout)"): Exit Function
                    If Not Agregar(i, tk, n, dos) Then Exit Function
                    p = p + 2
                Case Else
                    Select Case c
                        Case "=", "<", ">", "+", "-", "(", ")", "{", "}", ";", ",", "*", "/", "%"
                            If Not Agregar(i, tk, n, c) Then Exit Function
                            p = p + 1
                        Case "#"
                            Falla i, T("#include y las directivas no est~an admitidas (no hacen falta)"): Exit Function
                        Case "[", "]"
                            Falla i, T("los arrays no est~an admitidos"): Exit Function
                        Case "&", "|", "^", "~", "!"
                            Falla i, T("el operador ") & c & T(" no est~a admitido (solo + y -)"): Exit Function
                        Case """", "'"
                            Falla i, T("los textos y caracteres entre comillas no est~an admitidos"): Exit Function
                        Case Else
                            Falla i, T("car~acter no admitido: ") & c: Exit Function
                    End Select
            End Select
        End If
    Loop
    Tokens = True
End Function

Private Function Agregar(ByVal i As Long, tk() As String, ByRef n As Long, ByVal s As String) As Boolean
    If n > UBound(tk) Then Falla i, T("l~inea demasiado larga"): Exit Function
    tk(n) = s
    n = n + 1
    Agregar = True
End Function

Private Function EsLetra(ByVal c As String) As Boolean
    EsLetra = (c >= "a" And c <= "z") Or (c >= "A" And c <= "Z") Or c = "_"
End Function

Private Function EsCifra(ByVal c As String) As Boolean
    EsCifra = (c >= "0" And c <= "9")
End Function

Private Function EsNombre(ByVal s As String) As Boolean
    If Len(s) = 0 Then Exit Function
    EsNombre = EsLetra(Left$(s, 1))
End Function

Private Function EsReservada(ByVal s As String) As Boolean
    Select Case s
        Case "int", "char", "unsigned", "uint8_t", "if", "else", "while", "return", "main", "void", _
             "for", "do", "switch", "case", "break", "continue", "goto", "long", "short", "float", "double", _
             "signed", "const", "struct", "class", "auto", "static", "bool", "true", "false"
            EsReservada = True
    End Select
End Function

' Palabras de C que el subconjunto reconoce pero no admite
Private Function NoAdmitida(ByVal i As Long, ByVal s As String) As Boolean
    Select Case s
        Case "for": Falla i, T("for no est~a admitido: usa while")
        Case "do": Falla i, T("do ... while no est~a admitido: usa while")
        Case "switch", "case": Falla i, T("switch no est~a admitido: usa if")
        Case "break", "continue", "goto": Falla i, s & T(" no est~a admitido")
        Case "long", "short", "float", "double", "signed", "bool", "const", "struct", "class", "auto", "static", "void"
            Falla i, s & T(" no est~a admitido: los tipos son int, char, unsigned char y uint8_t, todos de 8 bits sin signo")
        Case "cin", "cout", "printf", "scanf", "std", "using", "namespace"
            Falla i, s & T(" no est~a admitido: el subconjunto no tiene entrada ni salida")
        Case Else
            Exit Function
    End Select
    NoAdmitida = True
End Function

' Un valor: variable declarada o numero de 8 bits
Private Function ValorValido(ByVal i As Long, ByVal s As String) As Boolean
    Dim v As Long
    If EsNombre(s) Then
        If NoAdmitida(i, s) Then Exit Function
        ValorValido = Declarada(i, s)
    ElseIf EsCifra(Left$(s, 1)) Then
        ValorValido = LeerNum(i, s, v)
    Else
        Falla i, T("se esperaba un valor (variable o n~umero) y hay ") & s
    End If
End Function

Private Function Declarada(ByVal i As Long, ByVal nom As String) As Boolean
    If mVars.Exists(nom) Then Declarada = True: Exit Function
    If EsReservada(nom) Then
        Falla i, nom & T(" es una palabra reservada, no una variable")
    Else
        Falla i, T("la variable ") & nom & T(" no est~a declarada")
    End If
End Function

' Numero decimal o 0x.. de 0 a 255
Private Function LeerNum(ByVal i As Long, ByVal s As String, ByRef v As Long) As Boolean
    Dim k As Long, d As Long, h As String
    If LCase$(Left$(s, 2)) = "0x" Then
        h = Mid$(s, 3)
        If Len(h) = 0 Or Len(h) > 4 Then Falla i, T("n~umero hexadecimal no v~alido: ") & s: Exit Function
        For k = 1 To Len(h)
            If InStr("0123456789abcdefABCDEF", Mid$(h, k, 1)) = 0 Then Falla i, T("n~umero hexadecimal no v~alido: ") & s: Exit Function
        Next k
        v = CLng("&H" & h)
    Else
        If Len(s) > 5 Then Falla i, T("el n~umero ") & s & T(" no cabe en 8 bits (0-255)"): Exit Function
        For k = 1 To Len(s)
            If Not EsCifra(Mid$(s, k, 1)) Then Falla i, T("n~umero no v~alido: ") & s: Exit Function
        Next k
        v = CLng(s)
    End If
    If v > 255 Then Falla i, T("el n~umero ") & s & T(" no cabe en 8 bits (0-255)"): Exit Function
    LeerNum = True
End Function

Private Sub Falla(ByVal i As Long, ByVal msg As String)
    If mErrLin > 0 Then Exit Sub         ' se conserva el primer error
    mErrLin = i
    mErrTxt = msg
End Sub

' Mensaje en CPP_MENSAJE (rojo si es un error); lo devuelve
Private Function CppMensaje(ByVal msg As String, ByVal esError As Boolean) As String
    With Hoja(HOJA_CPP).Range("CPP_MENSAJE")
        .Value = msg
        .Font.Color = IIf(esError, RGB(192, 0, 0), RGB(31, 56, 100))
    End With
    CppMensaje = msg
End Function
