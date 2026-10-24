Attribute VB_Name = "ModCache"
Option Explicit

' =====================================================================
'  ModCache - jerarquia de cache L1I, L1D y L2 (T23, diseno de T22).
'
'  Es la etapa de cache de la interfaz de acceso (ModAcceso): recibe la
'  direccion fisica que da la MMU. Lineas de 8 B: etiqueta = PA \ 8 (5
'  bits; sus 3 altos son el marco) y desplazamiento = PA Mod 8.
'    L1I  1 linea   busquedas de instruccion (ACC_INSTR: F2, D3)
'    L1D  1 linea   lecturas de dato (E2 de LOAD) y escrituras (S1 de STORE)
'    L2   4 lineas  totalmente asociativa con reemplazo LRU; recibe los
'                   fallos de L1I y L1D
'  Lectura: acierto en L1; si no, la linea pasa de L2 a L1, o de la RAM a
'  L2 y a L1. La victima de L2 es una linea invalida o la de uso mas
'  antiguo, y sale tambien de L1I y L1D (cache inclusiva). Los aciertos en
'  L1 no pasan por L2 ni cambian su LRU. El dato sale siempre de L1.
'  Escritura: write-through sin write-allocate. El byte se actualiza en
'  L1D, en L1I (por si el programa escribe sobre su codigo) y en L2 si
'  tienen la linea, y siempre en la RAM; si no estaba, no se carga.
'  Ninguna linea queda sucia: la RAM siempre tiene el valor vigente.
'  E/S: el marco 7 (PA >= E0h) no se cachea; va directo a la RAM.
'
'  Estado en la hoja oculta _Cache:
'     filas 1-6  L1I, L1D y las 4 lineas de L2: B = V, C = etiqueta,
'                D = ultimo uso en L2 (reloj de accesos), E:L = 8 bytes
'     filas 8-10 aciertos (B) y fallos (C) de L1I, L1D y L2
'     fila 11    lineas leidas de la RAM (B) y bytes escritos en ella (C)
'     fila 12    reloj: accesos desde el ultimo LOAD o RESET (B); de E/S (C)
'     fila 13    ultimo acceso: tipo I, D o W (B), PA (C), resultado en L1
'                (D) y en L2 (E): HIT, MISS o "-", y quien lo atendio (F)
'
'  Para ModAcceso:
'    CacheLeer(pa, tipo) / CacheEscribir(pa, v)   las etapas de cache
'    CacheInvalidarMarco(pfn)    el gancho AccesoMarcoReemplazado: las 4
'                                lineas del marco salen de las tres caches
'    CacheReiniciar              LOAD y RESET: todo invalido y a cero
'  CacheInvalidarDireccion(pa): la RAM cambio sin pasar por la CPU (la
'  edicion en vivo de la matriz); su linea sale de las tres caches.
'  Para los paneles de T24 y los buffers de T13:
'    CacheFuente                 quien atendio el ultimo acceso: L1I, L1D,
'                                L2, RAM (fallo en las dos, o escritura) o E/S
'    CacheUltimo                 "D 81h: L1D MISS, L2 HIT -> L2"
'    CacheAciertos(nivel), CacheFallos(nivel)   nivel = L1I, L1D o L2
'    CacheLineasLeidas, CacheBytesEscritos, CacheContadores
'    CacheValida(nivel, k), CacheEtiqueta(nivel, k), CacheByte(nivel, k, i),
'    CacheUltimoUso(k), CacheLinea(nivel, k), CacheEstado
'  (k = linea: 0 en L1I y L1D, 0-3 en L2; i = byte de la linea, 0-7)
' =====================================================================

Private Const HOJA_CACHE As String = "_Cache"
Private Const LIN_TAM As Long = 8            ' bytes por linea
Private Const L2_LINEAS As Long = 4
Private Const PA_ES As Long = &HE0           ' marco 7 de E/S: sin cache

' filas de _Cache
Private Const F_L1I As Long = 1
Private Const F_L1D As Long = 2
Private Const F_L2 As Long = 3               ' 3-6: las lineas 0-3 de L2
Private Const F_CUENTA As Long = 8           ' 8 L1I, 9 L1D, 10 L2
Private Const F_RAM As Long = 11
Private Const F_RELOJ As Long = 12
Private Const F_ULTIMO As Long = 13

' =====================================================================
'  ETAPAS DE LA INTERFAZ DE ACCESO
' =====================================================================
Public Function CacheLeer(ByVal pa As Long, ByVal tipo As String) As Long
    Dim l1 As Long, k As Long, etq As Long, r2 As String, fuente As String
    pa = pa And &HFF
    Contar F_RELOJ, 2
    If pa >= PA_ES Then
        Contar F_RELOJ, 3
        Anotar tipo, pa, "-", "-", "E/S"
        CacheLeer = MemRead(pa)
        Exit Function
    End If
    etq = pa \ LIN_TAM
    If tipo = ACC_INSTR Then l1 = F_L1I Else l1 = F_L1D
    If Tiene(l1, etq) Then
        Contar F_CUENTA + l1 - 1, 2
        Anotar tipo, pa, "HIT", "-", NombreNivel(l1)
    Else
        Contar F_CUENTA + l1 - 1, 3
        k = BuscarL2(etq)
        If k > 0 Then
            Contar F_CUENTA + 2, 2
            r2 = "HIT": fuente = "L2"
        Else
            Contar F_CUENTA + 2, 3
            r2 = "MISS": fuente = "RAM"
            k = VictimaL2()
            CargarDeRam k, etq
        End If
        UsarL2 k
        Copiar k, l1
        Anotar tipo, pa, "MISS", r2, fuente
    End If
    CacheLeer = LeerByte(l1, pa Mod LIN_TAM)
End Function

Public Sub CacheEscribir(ByVal pa As Long, ByVal v As Long)
    Dim k As Long, etq As Long, r1 As String, r2 As String
    pa = pa And &HFF
    v = v And &HFF
    Contar F_RELOJ, 2
    If pa >= PA_ES Then
        Contar F_RELOJ, 3
        Anotar "W", pa, "-", "-", "E/S"
        MemWrite pa, v
        Exit Sub
    End If
    etq = pa \ LIN_TAM
    If Tiene(F_L1D, etq) Then
        EscribirByte F_L1D, pa Mod LIN_TAM, v
        Contar F_CUENTA + 1, 2
        r1 = "HIT"
    Else
        Contar F_CUENTA + 1, 3
        r1 = "MISS"
    End If
    If Tiene(F_L1I, etq) Then EscribirByte F_L1I, pa Mod LIN_TAM, v
    k = BuscarL2(etq)
    If k > 0 Then
        EscribirByte k, pa Mod LIN_TAM, v
        UsarL2 k
        Contar F_CUENTA + 2, 2
        r2 = "HIT"
    Else
        Contar F_CUENTA + 2, 3                   ' no-write-allocate: no se carga
        r2 = "MISS"
    End If
    MemWrite pa, v                               ' write-through
    Contar F_RAM, 3
    Anotar "W", pa, r1, r2, "RAM"
End Sub

' Gancho de reemplazo de marco (T20): las lineas del marco pfn, etiquetas
' pfn * 4 a pfn * 4 + 3, salen de L1I, L1D y L2
Public Sub CacheInvalidarMarco(ByVal pfn As Long)
    Dim f As Long
    For f = F_L1I To F_L2 + L2_LINEAS - 1
        If Valida(f) Then
            If Etiqueta(f) \ 4 = (pfn And 7) Then Hoja(HOJA_CACHE).Cells(f, 2).Value = 0
        End If
    Next f
End Sub

' La RAM cambio sin pasar por la CPU: la linea de pa sale de las tres caches
Public Sub CacheInvalidarDireccion(ByVal pa As Long)
    Dim f As Long
    For f = F_L1I To F_L2 + L2_LINEAS - 1
        If Tiene(f, (pa And &HFF) \ LIN_TAM) Then Hoja(HOJA_CACHE).Cells(f, 2).Value = 0
    Next f
End Sub

' LOAD y RESET: las tres caches invalidas y vacias, contadores a cero
Public Sub CacheReiniciar()
    With Hoja(HOJA_CACHE)
        .Range("B1:L6").Value = 0
        .Range("B8:C12").Value = 0
        .Range("B13:F13").Value = "-"
    End With
End Sub

' =====================================================================
'  CONSULTAS (T24 y T13)
' =====================================================================
Public Function CacheFuente() As String
    CacheFuente = CStr(Hoja(HOJA_CACHE).Cells(F_ULTIMO, 6).Value)
End Function

' "D 81h: L1D MISS, L2 HIT -> L2" ("-" antes del primer acceso)
Public Function CacheUltimo() As String
    Dim r As Range, l1 As String
    Set r = Hoja(HOJA_CACHE).Range("B13:F13")
    If CStr(r.Cells(1, 1).Value) = "-" Then CacheUltimo = "-": Exit Function
    If CStr(r.Cells(1, 1).Value) = ACC_INSTR Then l1 = "L1I" Else l1 = "L1D"
    CacheUltimo = r.Cells(1, 1).Value & " " & HexH(CLng(r.Cells(1, 2).Value)) & ": " & l1 & " " & _
                  r.Cells(1, 3).Value & ", L2 " & r.Cells(1, 4).Value & T(" -> ") & r.Cells(1, 5).Value
End Function

Public Function CacheAciertos(ByVal nivel As String) As Long
    CacheAciertos = Campo(F_CUENTA + IndiceNivel(nivel), 2)
End Function

Public Function CacheFallos(ByVal nivel As String) As Long
    CacheFallos = Campo(F_CUENTA + IndiceNivel(nivel), 3)
End Function

Public Function CacheLineasLeidas() As Long
    CacheLineasLeidas = Campo(F_RAM, 2)
End Function

Public Function CacheBytesEscritos() As Long
    CacheBytesEscritos = Campo(F_RAM, 3)
End Function

' "L1I 1/2 L1D 1/6 L2 2/7 RAM 6/2 E/S 0": aciertos/fallos de cada nivel,
' lineas leidas de la RAM / bytes escritos y accesos al marco de E/S
Public Function CacheContadores() As String
    Dim nivel As Variant, s As String
    For Each nivel In Array("L1I", "L1D", "L2")
        s = s & nivel & " " & CacheAciertos(CStr(nivel)) & "/" & CacheFallos(CStr(nivel)) & " "
    Next nivel
    CacheContadores = s & "RAM " & CacheLineasLeidas() & "/" & CacheBytesEscritos() & " E/S " & Campo(F_RELOJ, 3)
End Function

Public Function CacheValida(ByVal nivel As String, ByVal k As Long) As Boolean
    CacheValida = Valida(FilaDe(nivel, k))
End Function

Public Function CacheEtiqueta(ByVal nivel As String, ByVal k As Long) As Long
    CacheEtiqueta = Etiqueta(FilaDe(nivel, k))
End Function

Public Function CacheByte(ByVal nivel As String, ByVal k As Long, ByVal i As Long) As Long
    CacheByte = LeerByte(FilaDe(nivel, k), i)
End Function

' Ultimo uso de la linea k de L2, en accesos desde el ultimo LOAD o RESET
Public Function CacheUltimoUso(ByVal k As Long) As Long
    CacheUltimoUso = Campo(F_L2 + (k And 3), 4)
End Function

' Una linea: "80h: 05 03 00 00 00 00 00 00" (su direccion inicial y sus
' 8 bytes), o "--" si no es valida
Public Function CacheLinea(ByVal nivel As String, ByVal k As Long) As String
    Dim f As Long, i As Long, s As String
    f = FilaDe(nivel, k)
    If Not Valida(f) Then CacheLinea = "--": Exit Function
    s = HexH(Etiqueta(f) * LIN_TAM) & ":"
    For i = 0 To LIN_TAM - 1
        s = s & " " & Hex2(LeerByte(f, i))
    Next i
    CacheLinea = s
End Function

' "L1I 00h | L1D A0h | L2 A0h@9 80h@7 00h@10 98h@8": la direccion inicial
' de cada linea valida ("--" si no) y, en L2, su ultimo uso
Public Function CacheEstado() As String
    Dim s As String, k As Long
    s = "L1I " & Inicio(F_L1I) & " | L1D " & Inicio(F_L1D) & " | L2"
    For k = 0 To L2_LINEAS - 1
        s = s & " " & Inicio(F_L2 + k)
        If Valida(F_L2 + k) Then s = s & "@" & Campo(F_L2 + k, 4)
    Next k
    CacheEstado = s
End Function

' Prueba: cada linea valida es igual, byte a byte, a la RAM.
' "OK n lineas" o la primera diferencia
Public Function Test_CacheIgualRam() As String
    Dim f As Long, i As Long, n As Long, pa As Long
    For f = F_L1I To F_L2 + L2_LINEAS - 1
        If Valida(f) Then
            n = n + 1
            For i = 0 To LIN_TAM - 1
                pa = Etiqueta(f) * LIN_TAM + i
                If LeerByte(f, i) <> MemRead(pa) Then
                    Test_CacheIgualRam = "DIFIERE fila " & f & " en " & HexH(pa) & ": " & Hex2(LeerByte(f, i)) & " / RAM " & Hex2(MemRead(pa))
                    Exit Function
                End If
            Next i
        End If
    Next f
    Test_CacheIgualRam = "OK " & n & " lineas"
End Function

' =====================================================================
'  LINEAS (f = fila de _Cache)
' =====================================================================
Private Function Valida(ByVal f As Long) As Boolean
    Valida = (Campo(f, 2) = 1)
End Function

Private Function Etiqueta(ByVal f As Long) As Long
    Etiqueta = Campo(f, 3)
End Function

Private Function Tiene(ByVal f As Long, ByVal etq As Long) As Boolean
    If Valida(f) Then Tiene = (Etiqueta(f) = etq)
End Function

Private Function LeerByte(ByVal f As Long, ByVal i As Long) As Long
    LeerByte = Campo(f, 5 + (i And 7)) And &HFF
End Function

Private Sub EscribirByte(ByVal f As Long, ByVal i As Long, ByVal v As Long)
    Hoja(HOJA_CACHE).Cells(f, 5 + (i And 7)).Value = v And &HFF
End Sub

' Fila de L2 que tiene la etiqueta etq, o 0
Private Function BuscarL2(ByVal etq As Long) As Long
    Dim f As Long
    For f = F_L2 To F_L2 + L2_LINEAS - 1
        If Tiene(f, etq) Then BuscarL2 = f: Exit Function
    Next f
End Function

' Victima de L2: la primera linea invalida o, si estan todas, la de uso mas
' antiguo. Si la victima esta tambien en L1I o L1D, sale de ellas (inclusion)
Private Function VictimaL2() As Long
    Dim f As Long, v As Long
    For f = F_L2 To F_L2 + L2_LINEAS - 1
        If Not Valida(f) Then VictimaL2 = f: Exit Function
        If v = 0 Then
            v = f
        ElseIf Campo(f, 4) < Campo(v, 4) Then
            v = f
        End If
    Next f
    If Tiene(F_L1I, Etiqueta(v)) Then Hoja(HOJA_CACHE).Cells(F_L1I, 2).Value = 0
    If Tiene(F_L1D, Etiqueta(v)) Then Hoja(HOJA_CACHE).Cells(F_L1D, 2).Value = 0
    VictimaL2 = v
End Function

' Relleno: los 8 bytes de la linea etq pasan de la RAM a la fila f de L2
Private Sub CargarDeRam(ByVal f As Long, ByVal etq As Long)
    Dim d(1 To 1, 1 To LIN_TAM) As Variant, i As Long
    For i = 0 To LIN_TAM - 1
        d(1, i + 1) = MemRead(etq * LIN_TAM + i)
    Next i
    With Hoja(HOJA_CACHE)
        .Range(.Cells(f, 5), .Cells(f, 4 + LIN_TAM)).Value = d
        .Cells(f, 2).Value = 1
        .Cells(f, 3).Value = etq
    End With
    Contar F_RAM, 2
End Sub

' La linea de la fila de L2 origen pasa a L1 (fila destino)
Private Sub Copiar(ByVal origen As Long, ByVal destino As Long)
    With Hoja(HOJA_CACHE)
        .Range(.Cells(destino, 2), .Cells(destino, 3)).Value = .Range(.Cells(origen, 2), .Cells(origen, 3)).Value
        .Range(.Cells(destino, 5), .Cells(destino, 4 + LIN_TAM)).Value = .Range(.Cells(origen, 5), .Cells(origen, 4 + LIN_TAM)).Value
    End With
End Sub

Private Sub UsarL2(ByVal f As Long)
    Hoja(HOJA_CACHE).Cells(f, 4).Value = Campo(F_RELOJ, 2)
End Sub

Private Sub Anotar(ByVal tipo As String, ByVal pa As Long, ByVal r1 As String, ByVal r2 As String, ByVal fuente As String)
    Hoja(HOJA_CACHE).Range("B13:F13").Value = Array(tipo, pa, r1, r2, fuente)
End Sub

Private Sub Contar(ByVal f As Long, ByVal col As Long)
    Hoja(HOJA_CACHE).Cells(f, col).Value = Campo(f, col) + 1
End Sub

Private Function Campo(ByVal f As Long, ByVal col As Long) As Long
    Campo = CLng(Val(CStr(Hoja(HOJA_CACHE).Cells(f, col).Value)))
End Function

' Direccion inicial de la linea de la fila f ("80h"), o "--" si no es valida
Private Function Inicio(ByVal f As Long) As String
    If Valida(f) Then Inicio = HexH(Etiqueta(f) * LIN_TAM) Else Inicio = "--"
End Function

Private Function NombreNivel(ByVal f As Long) As String
    If f = F_L1I Then
        NombreNivel = "L1I"
    ElseIf f = F_L1D Then
        NombreNivel = "L1D"
    Else
        NombreNivel = "L2"
    End If
End Function

' 0 = L1I, 1 = L1D, 2 = L2
Private Function IndiceNivel(ByVal nivel As String) As Long
    Select Case UCase$(nivel)
        Case "L1I": IndiceNivel = 0
        Case "L1D": IndiceNivel = 1
        Case Else: IndiceNivel = 2
    End Select
End Function

Private Function FilaDe(ByVal nivel As String, ByVal k As Long) As Long
    Select Case IndiceNivel(nivel)
        Case 0: FilaDe = F_L1I
        Case 1: FilaDe = F_L1D
        Case Else: FilaDe = F_L2 + (k And 3)
    End Select
End Function
