Attribute VB_Name = "ModEnsamblador"
Option Explicit

' =====================================================================
'  ModEnsamblador - traduce el programa del editor a bytes en memoria.
'
'  Ensamblador de DOS PASADAS:
'    1a pasada: calcula la direccion y el tamano de cada linea y anota
'               las etiquetas (las de mas adelante aun no tienen valor).
'    2a pasada: resuelve etiquetas y numeros y escribe los bytes.
'
'  Sintaxis de una linea:   [etiqueta:] [instruccion | directiva] [; comentario]
'    ORG n          fija la direccion donde se sigue ensamblando
'    DB a, b, ...   reserva bytes con esos valores (datos)
'  E/S: IN reg, [KBD] y OUT [LCD], reg (KBD y LCD son los puertos, nombres
'  reservados)
'  Numeros:  decimal 12 | hex 0Ch o 0x0C | binario 1010b | negativo -1
'  Registros: AX, BX, CX y DX (nombres reservados: no valen como etiqueta)
'  Indirecto por BX (EF-22): LOAD reg, [BX] y STORE [BX], reg, de 1 byte;
'  la direccion es BX (000h-0FFh). [AX], [CX] y [DX] son un error: solo BX
'  sirve de registro base
'  Alias x86 aceptados:  MOV reg,[dir] = LOAD   MOV [dir],reg = STORE
'                        (tambien con [BX])     JE = JZ   JNE = JNZ
'
'  Direcciones virtuales de 9 bits (000h-1FFh):
'    datos (ORG, DB, [dir])   en todo el espacio; un [dir] >= 100h pone el
'                             bit A8 en el opcode de LOAD/STORE
'    codigo y saltos          en 000h-0FFh (paginas 0-7: el PC es de 8 bits)
'  Cargador virtual (T21): cada byte va a su direccion virtual del swap,
'  con su origen (fila del editor y tipo). La RAM queda vacia y todas las
'  paginas con P = 0: al ejecutar, los fallos de pagina las traen.
' =====================================================================

Private Const N_LINEAS As Long = 40

Private mLoc(1 To N_LINEAS) As Long       ' direccion de la linea
Private mTam(1 To N_LINEAS) As Long       ' bytes que ocupa
Private mTipo(1 To N_LINEAS) As String    ' "" vacia | I instruccion | D datos | ORG
Private mOp(1 To N_LINEAS) As Long        ' opcode (si es instruccion)
Private mArg(1 To N_LINEAS) As String     ' texto del operando que va al 2o byte
Private mDB(1 To N_LINEAS) As String      ' lista de valores de un DB
Private mError As String
Private mErrorFila As Long
Private mSoloVerificar As Boolean          ' T28: ensamblar sin cargar (EnsamblarVerificar)

' =====================================================================
'  PUNTO DE ENTRADA
'  Devuelve "OK ..." o "ERR ..." (el texto tambien va a la barra de estado)
' =====================================================================
Public Function Ensamblar() As String
    Dim ws As Worksheet, cod As Range, etiquetas As Object
    Dim i As Long, total As Long, maxDir As Long, minDato As Long

    Set ws = Sim()
    Set cod = ws.Range("EDITOR_COD")
    Set etiquetas = CreateObject("Scripting.Dictionary")
    etiquetas.CompareMode = vbTextCompare
    mError = "": mErrorFila = 0

    Application.EnableEvents = False
    cod.Interior.Color = RGB(255, 255, 255)
    ws.Range("EDITOR_DIR").ClearContents
    ws.Range("EDITOR_HEX").ClearContents
    Application.EnableEvents = True

    If Not PrimeraPasada(cod, etiquetas) Then GoTo fallo
    If Not mSoloVerificar Then
        MemReset
        SwapVaciar      ' LOAD vacia el swap (T05) y el programa se carga en el (T21)
    End If
    If Not SegundaPasada(cod, etiquetas, total, maxDir, minDato) Then GoTo fallo
    If mSoloVerificar Then
        EditorColorearTodo
        Ensamblar = "OK " & total & " bytes"
        Estado T("Verificaci~on correcta: ") & total & T(" bytes, sin errores. No se ha cargado nada: LOAD lo carga.")
        Exit Function
    End If

    CpuSet R_PROGOK, 1
    EditorColorearTodo
    Ensamblar = "OK " & total & " bytes"
    Estado T("Programa cargado: ") & total & T(" bytes. C~odigo en 000h-") & HexV(maxDir) & _
           IIf(minDato <= &H1FF, ", datos desde " & HexV(minDato), "") & T(". Pulsa STEP o RUN.")
    Exit Function

fallo:
    If Not mSoloVerificar Then CpuSet R_PROGOK, 0       ' verificar no cambia el programa cargado
    EditorColorearTodo
    If mErrorFila > 0 Then cod.Cells(mErrorFila, 1).Interior.Color = RGB(255, 199, 206)
    Ensamblar = "ERR linea " & mErrorFila & ": " & mError
    Estado T("Error en la l~inea ") & mErrorFila & ": " & mError, True
End Function

' Verifica el programa del editor sin cargarlo (T28): las dos pasadas y
' sus errores, con la linea marcada, sin tocar la RAM, el swap ni el
' programa cargado. Las columnas Dir y Bytes del editor muestran lo que se
' cargaria. Devuelve "OK n bytes" o "ERR linea n: ..."
Public Function EnsamblarVerificar() As String
    On Error GoTo fallo
    mSoloVerificar = True
    EnsamblarVerificar = Ensamblar()
    mSoloVerificar = False
    Exit Function
fallo:
    mSoloVerificar = False
    EnsamblarVerificar = "ERR " & Err.Description
End Function

' Un byte del programa en su direccion virtual del swap, con su origen;
' al verificar no se escribe nada
Private Sub Poner(ByVal va As Long, ByVal v As Long, ByVal fila As Long, ByVal tipo As String)
    If mSoloVerificar Then Exit Sub
    SwapEscribir va, v
    SwapMarcarOrigen va, fila, tipo
End Sub

' =====================================================================
'  PRIMERA PASADA
' =====================================================================
Private Function PrimeraPasada(ByVal cod As Range, ByVal etiquetas As Object) As Boolean
    Dim i As Long, loc As Long, linea As String, etq As String, resto As String
    Dim mn As String, ops() As String, t1 As String, t2 As String, op As Long, v As Long

    loc = 0
    For i = 1 To N_LINEAS
        mLoc(i) = loc: mTam(i) = 0: mTipo(i) = "": mOp(i) = -1: mArg(i) = "": mDB(i) = ""
        linea = QuitarComentario(CStr(cod.Cells(i, 1).Value))
        If Len(linea) = 0 Then GoTo siguiente

        SepararEtiqueta linea, etq, resto
        If Len(etq) > 0 Then
            If Not EsIdentificador(etq) Then Falla i, T("Etiqueta inv~alida: ") & etq: Exit Function
            If etiquetas.Exists(etq) Then Falla i, "Etiqueta repetida: " & etq: Exit Function
            If EsRegGeneral(etq) Or IsaEsMnemonica(UCase$(etq)) Or EsPuerto(etq) Then Falla i, T("Nombre reservado como etiqueta: ") & etq: Exit Function
        End If

        SepararMnemonica resto, mn, ops
        If Len(mn) = 0 Then                                ' solo etiqueta
            If Len(etq) > 0 Then etiquetas(etq) = loc
            GoTo siguiente
        End If

        Select Case mn
            Case "ORG"
                If UBound(ops) <> 0 Then Falla i, "ORG necesita una direccion": Exit Function
                If Not LeerNumero(ops(0), v) Or v > &H1FF Then Falla i, T("Direcci~on de ORG inv~alida (000h-1FFh): ") & ops(0): Exit Function
                loc = v: mLoc(i) = loc: mTipo(i) = "ORG"
                If Len(etq) > 0 Then etiquetas(etq) = loc

            Case "DB"
                If UBound(ops) < 0 Then Falla i, "DB necesita al menos un valor": Exit Function
                If Len(etq) > 0 Then etiquetas(etq) = loc
                mTipo(i) = "D": mTam(i) = UBound(ops) + 1: mDB(i) = Join(ops, ",")
                loc = loc + mTam(i)

            Case Else
                If Len(etq) > 0 Then etiquetas(etq) = loc
                If Not ResolverOpcode(i, mn, ops, op) Then Exit Function
                mTipo(i) = "I": mOp(i) = op: mTam(i) = IsaInfo(op).Bytes
                If loc + mTam(i) - 1 > &HFF Then
                    Falla i, T("El c~odigo debe ir en 000h-0FFh (p~aginas 0-7); esta instrucci~on queda en ") & HexV(loc)
                    Exit Function
                End If
                loc = loc + mTam(i)
        End Select

        If loc > &H200 Then Falla i, T("Se sale del espacio virtual (m~as all~a de 1FFh)"): Exit Function
siguiente:
    Next i
    PrimeraPasada = True
End Function

' Determina el opcode segun mnemonica y tipos de operando (y guarda el
' texto del operando que ira en el segundo byte)
Private Function ResolverOpcode(ByVal i As Long, ByVal mn As String, ops() As String, ByRef op As Long) As Boolean
    Dim t1 As String, t2 As String, n As Long

    n = UBound(ops) + 1
    If n > 2 Then Falla i, "Demasiados operandos": Exit Function
    If n >= 1 Then t1 = TipoOperando(ops(0))
    If n >= 2 Then t2 = TipoOperando(ops(1))

    ' indirecto: solo BX sirve de registro base (EF-22)
    If t1 = "REGI" Or t2 = "REGI" Then
        Falla i, T("Solo BX sirve para el direccionamiento indirecto: usa [BX] en lugar de ") & IIf(t1 = "REGI", ops(0), ops(1))
        Exit Function
    End If

    ' alias x86
    If mn = "JE" Then mn = "JZ"
    If mn = "JNE" Then mn = "JNZ"
    If mn = "MOV" And (t2 = "MEM" Or t2 = "BXI") Then mn = "LOAD"
    If mn = "MOV" And (t1 = "MEM" Or t1 = "BXI") Then mn = "STORE"
    ' en los saltos el operando es una direccion de destino, no un dato
    If Left$(mn, 1) = "J" And t1 = "IMM" Then t1 = "DIR"

    If Not IsaEsMnemonica(mn) Then Falla i, T("Instrucci~on desconocida: ") & mn: Exit Function
    op = IsaBuscar(mn, t1, t2)
    ' INC, DEC y NOT solo operan sobre un registro (VBA no corta el And:
    ' ops(0) solo se mira si hay un operando)
    If op < 0 And n = 1 And IsaGrupoDeMnemonica(mn) = "UNARIA" Then
        If Not EsRegGeneral(ops(0)) Then
            Falla i, mn & " necesita un registro (AX, BX, CX o DX): " & ops(0)
            Exit Function
        End If
    End If
    If op < 0 Then
        Falla i, T("Combinaci~on no soportada: ") & mn & " " & DescribirTipos(t1, t2)
        Exit Function
    End If

    ' el operando que viaja en el 2o byte (inmediato, [dir] o destino)
    If IsaInfo(op).Bytes = 2 Then
        If t1 = "IMM" Or t1 = "MEM" Or t1 = "DIR" Then mArg(i) = ops(0) Else mArg(i) = ops(1)
    End If
    ResolverOpcode = True
End Function

' =====================================================================
'  SEGUNDA PASADA
' =====================================================================
Private Function SegundaPasada(ByVal cod As Range, ByVal etiquetas As Object, _
                               ByRef total As Long, ByRef maxDir As Long, ByRef minDato As Long) As Boolean
    Dim ws As Worksheet, i As Long, k As Long, v As Long, bytesTxt As String, op As Long
    Dim ocupadas(0 To &H1FF) As Boolean, vals() As String, d As Long
    Dim info As TInstr, tipoArg As String

    Set ws = Sim()
    total = 0: maxDir = 0: minDato = 999
    Application.EnableEvents = False

    For i = 1 To N_LINEAS
        Select Case mTipo(i)
            Case "I"
                op = mOp(i)
                If mTam(i) = 2 Then
                    ' el 2o byte: direccion de datos (9 bits), destino de salto o inmediato
                    info = IsaInfo(op)
                    If info.Op1 = "MEM" Or info.Op2 = "MEM" Then
                        tipoArg = "MEM"
                    ElseIf info.Op1 = "DIR" Then
                        tipoArg = "DIR"
                    Else
                        tipoArg = "IMM"
                    End If
                    If Not Valor(i, mArg(i), etiquetas, v, tipoArg) Then GoTo fin
                    If tipoArg = "MEM" And v >= &H100 Then op = op Or 4     ' bit A8
                End If
                bytesTxt = Hex2(op)
                If Not Reservar(i, mLoc(i), ocupadas) Then GoTo fin
                Poner mLoc(i), op, i, "I"
                If mTam(i) = 2 Then
                    If Not Reservar(i, mLoc(i) + 1, ocupadas) Then GoTo fin
                    Poner mLoc(i) + 1, v And &HFF, i, "O"
                    bytesTxt = bytesTxt & " " & Hex2(v)
                End If
                If mLoc(i) + mTam(i) - 1 > maxDir Then maxDir = mLoc(i) + mTam(i) - 1
                EscribirTexto ws.Range("EDITOR_DIR").Cells(i, 1), Hex3(mLoc(i))
                EscribirTexto ws.Range("EDITOR_HEX").Cells(i, 1), bytesTxt
                total = total + mTam(i)

            Case "D"
                vals = Split(mDB(i), ",")
                bytesTxt = ""
                For k = 0 To UBound(vals)
                    d = mLoc(i) + k
                    If Not Valor(i, vals(k), etiquetas, v) Then GoTo fin
                    If Not Reservar(i, d, ocupadas) Then GoTo fin
                    Poner d, v, i, "D"
                    bytesTxt = bytesTxt & IIf(k > 0, " ", "") & Hex2(v)
                Next k
                If mLoc(i) < minDato Then minDato = mLoc(i)
                EscribirTexto ws.Range("EDITOR_DIR").Cells(i, 1), Hex3(mLoc(i))
                EscribirTexto ws.Range("EDITOR_HEX").Cells(i, 1), bytesTxt
                total = total + mTam(i)

            Case "ORG"
                EscribirTexto ws.Range("EDITOR_DIR").Cells(i, 1), Hex3(mLoc(i))
        End Select
    Next i
    SegundaPasada = True
fin:
    Application.EnableEvents = True
End Function

' Reserva la direccion virtual d (con la MMU, cada una tiene su propio
' byte en el swap: va y va + 100h ya no comparten celda)
Private Function Reservar(ByVal i As Long, ByVal d As Long, ocupadas() As Boolean) As Boolean
    If d > &H1FF Then Falla i, T("Se sale del espacio virtual (m~as all~a de 1FFh)"): Exit Function
    If ocupadas(d) Then Falla i, T("Solapamiento: la direcci~on ") & HexV(d) & T(" ya est~a ocupada"): Exit Function
    ocupadas(d) = True
    Reservar = True
End Function

' Valor numerico de un operando: numero, etiqueta o [numero/etiqueta].
' tipo: IMM o DB (8 bits, admite negativos) | MEM (direccion de datos,
' 000h-1FFh) | DIR (destino de salto, 000h-0FFh)
Private Function Valor(ByVal i As Long, ByVal s As String, ByVal etiquetas As Object, ByRef v As Long, _
                       Optional ByVal tipo As String = "IMM") As Boolean
    Dim neg As Boolean
    s = Trim$(s)
    If Left$(s, 1) = "[" And Right$(s, 1) = "]" Then s = Trim$(Mid$(s, 2, Len(s) - 2))
    If Left$(s, 1) = "-" Then neg = True: s = Trim$(Mid$(s, 2))

    If LeerNumero(s, v) Then
        ' ok
    ElseIf etiquetas.Exists(s) Then
        v = etiquetas(s)
    ElseIf EsIdentificador(s) Then
        Falla i, "Etiqueta no definida: " & s: Exit Function
    Else
        Falla i, T("Valor inv~alido: ") & s: Exit Function
    End If

    If neg And (tipo = "MEM" Or tipo = "DIR") Then
        Falla i, T("Una direcci~on no puede ser negativa: -") & s: Exit Function
    ElseIf neg Then
        If v > 128 Then Falla i, T("Negativo fuera de rango (m~inimo -128): -") & v: Exit Function
        v = (256 - v) And &HFF
    ElseIf tipo = "MEM" Then
        If v > &H1FF Then Falla i, T("Direcci~on fuera del espacio virtual (m~axima 1FFh): ") & s: Exit Function
    ElseIf tipo = "DIR" Then
        If v > &HFF Then Falla i, T("El destino de un salto debe estar en el c~odigo (000h-0FFh): ") & s: Exit Function
    ElseIf v > 255 Then
        Falla i, T("No cabe en 8 bits (m~aximo 255): ") & s: Exit Function
    End If
    Valor = True
End Function

' =====================================================================
'  AYUDANTES DE PARSEO
' =====================================================================
Private Function QuitarComentario(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, ";")
    If p > 0 Then s = Left$(s, p - 1)
    QuitarComentario = Trim$(Replace(s, vbTab, " "))
End Function

Private Sub SepararEtiqueta(ByVal linea As String, ByRef etq As String, ByRef resto As String)
    Dim p As Long
    p = InStr(linea, ":")
    If p > 0 And InStr(Left$(linea, p), "[") = 0 Then
        etq = Trim$(Left$(linea, p - 1))
        resto = Trim$(Mid$(linea, p + 1))
    Else
        etq = "": resto = linea
    End If
End Sub

Private Sub SepararMnemonica(ByVal s As String, ByRef mn As String, ByRef ops() As String)
    Dim p As Long, lista As String, k As Long
    s = Trim$(s)
    If Len(s) = 0 Then mn = "": ops = Split(""): Exit Sub
    p = InStr(s, " ")
    If p = 0 Then
        mn = UCase$(s): lista = ""
    Else
        mn = UCase$(Left$(s, p - 1)): lista = Trim$(Mid$(s, p + 1))
    End If
    If Len(lista) = 0 Then
        ops = Split("")
    Else
        ops = Split(lista, ",")
        For k = 0 To UBound(ops)
            ops(k) = Trim$(ops(k))
        Next k
    End If
End Sub

Private Function TipoOperando(ByVal s As String) As String
    s = UCase$(Trim$(s))
    If EsRegGeneral(s) Then
        TipoOperando = s
    ElseIf s = "[KBD]" Or s = "[LCD]" Then
        TipoOperando = Mid$(s, 2, 3)  ' puerto de E/S
    ElseIf Left$(s, 1) = "[" And Right$(s, 1) = "]" Then
        ' [BX]: indirecto por BX (EF-22); [AX], [CX] y [DX] no existen
        Select Case Trim$(Mid$(s, 2, Len(s) - 2))
            Case "BX": TipoOperando = "BXI"
            Case "AX", "CX", "DX": TipoOperando = "REGI"
            Case Else: TipoOperando = "MEM"
        End Select
    ElseIf Len(s) = 0 Then
        TipoOperando = ""
    Else
        TipoOperando = "IMM"          ' numero o etiqueta
    End If
End Function

' KBD y LCD nombran los puertos de E/S: no valen como etiqueta
Private Function EsPuerto(ByVal s As String) As Boolean
    s = UCase$(Trim$(s))
    EsPuerto = (s = "KBD" Or s = "LCD")
End Function

Private Function DescribirTipos(ByVal t1 As String, ByVal t2 As String) As String
    Dim s As String
    s = NombreT(t1)
    If Len(t2) > 0 Then s = s & ", " & NombreT(t2)
    DescribirTipos = s
End Function

' OJO: el parametro NO puede llamarse "t": VBA no distingue mayusculas y
' taparia la funcion T() de ModUtil.
Private Function NombreT(ByVal tipo As String) As String
    Select Case tipo
        Case "IMM": NombreT = "inmediato"
        Case "MEM": NombreT = "[memoria]"
        Case "KBD", "LCD": NombreT = "[" & tipo & "]"
        Case "BXI": NombreT = "[BX]"
        Case "DIR": NombreT = T("direcci~on")
        Case "": NombreT = "(nada)"
        Case Else: NombreT = tipo
    End Select
End Function

Private Function EsIdentificador(ByVal s As String) As Boolean
    Dim i As Long, c As String
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = UCase$(Mid$(s, i, 1))
        If Not ((c >= "A" And c <= "Z") Or c = "_" Or (i > 1 And c >= "0" And c <= "9")) Then Exit Function
    Next i
    EsIdentificador = True
End Function

Private Sub Falla(ByVal fila As Long, ByVal msg As String)
    mErrorFila = fila
    mError = msg
End Sub

' =====================================================================
'  EJEMPLOS  (hoja oculta _Ejemplos: A nombre | B linea)
' =====================================================================
Public Sub EjemploCargar(ByVal titulo As String)
    Dim ws As Worksheet, r As Long, ultima As Long, k As Long, cod As Range
    Set ws = Hoja(HOJA_EJEMPLOS)
    Set cod = Sim().Range("EDITOR_COD")
    Application.EnableEvents = False
    cod.ClearContents
    cod.Interior.Color = RGB(255, 255, 255)
    Sim().Range("EDITOR_DIR").ClearContents
    Sim().Range("EDITOR_HEX").ClearContents
    ultima = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    k = 0
    For r = 2 To ultima
        If CStr(ws.Cells(r, 1).Value) = titulo Then
            k = k + 1
            If k > N_LINEAS Then Exit For
            cod.Cells(k, 1).Value = "'" & CStr(ws.Cells(r, 2).Value)
        End If
    Next r
    Application.EnableEvents = True
    EditorColorearTodo
    CpuSet R_ELEGIDO, 0                 ' el editor ya tiene un programa del catalogo
End Sub
