Attribute VB_Name = "ModAcceso"
Option Explicit

' =====================================================================
'  ModAcceso - interfaz de acceso a memoria de la CPU.
'
'  Punto de entrada unico de los accesos que hace la CPU. Solo lo llaman
'  las micro-operaciones MEMREAD y MEMWRITE (MicroEjecutar):
'
'    AccesoLeer(va, tipo) As Long   lee un byte de la direccion virtual va
'    AccesoEscribir(va, valor)      escribe un byte (siempre es un dato)
'
'    va    direccion virtual de 9 bits (000h-1FFh, ver el mapa de memoria)
'    tipo  ACC_INSTR  busqueda de instruccion (F2, D3): ira a L1I
'          ACC_DATO   dato (E2 de LOAD): ira a L1D, igual que las escrituras
'
'  Orden de cada acceso:
'    1. MMU    pa = AccesoTraducir(va, escritura)            MMU (T19)
'    2. cache  AccesoCacheLeer(pa, tipo) / AccesoCacheEscribir   cache (T23)
'    3. RAM    MemRead(pa) / MemWrite(pa, valor)
'  Mientras no esten la MMU y la cache, sus etapas son stubs: la traduccion
'  es la identidad sobre los 256 B de RAM (pa = va And FFh) y la cache va
'  directa a la RAM. Cada tarea sustituye solo el cuerpo de su etapa.
'
'  Gancho de reemplazo de marco:
'    AccesoMarcoReemplazado(pfn)  lo llama la MMU (T20) cuando reutiliza un
'    marco; lo implementa la cache (T23) invalidando las lineas de ese
'    marco. Asi T20 y T23 no dependen entre si.
'
'  Arranque en frio: LOAD y RESET llaman a AccesoReiniciar, que pone a cero
'  los contadores y deja todas las paginas fuera de la RAM (el swap se
'  conserva); ahi vaciaran tambien su estado la MMU y la cache.
'
'  La pantalla (matriz, ventana de memoria, inspector) y el ensamblador
'  siguen usando MemRead y MemWrite directamente: no pasan por aqui y no
'  cambian los contadores. Para saber que celda corresponde a una
'  direccion virtual usan AccesoDireccionFisica(va), que no cuenta como
'  acceso; la MMU (T19) sustituye su cuerpo junto con el de AccesoTraducir.
' =====================================================================

Public Const ACC_INSTR As String = "I"
Public Const ACC_DATO As String = "D"

' contadores desde el ultimo LOAD o RESET
Private mLecturasInstr As Long
Private mLecturasDato As Long
Private mEscrituras As Long

' =====================================================================
'  PUNTOS DE ENTRADA
' =====================================================================
Public Function AccesoLeer(ByVal va As Long, ByVal tipo As String) As Long
    Dim pa As Long
    If tipo = ACC_INSTR Then mLecturasInstr = mLecturasInstr + 1 Else mLecturasDato = mLecturasDato + 1
    pa = AccesoTraducir(va, False)
    AccesoLeer = AccesoCacheLeer(pa, tipo)
End Function

Public Sub AccesoEscribir(ByVal va As Long, ByVal valor As Long)
    Dim pa As Long
    mEscrituras = mEscrituras + 1
    pa = AccesoTraducir(va, True)
    AccesoCacheEscribir pa, valor
End Sub

' La MMU avisa de que el marco pfn pasa a guardar otra pagina
Public Sub AccesoMarcoReemplazado(ByVal pfn As Long)
    CacheInvalidarMarco pfn
End Sub

' Arranque en frio (LOAD y RESET)
Public Sub AccesoReiniciar()
    mLecturasInstr = 0
    mLecturasDato = 0
    mEscrituras = 0
    CacheReiniciar                     ' L1I, L1D y L2 invalidas y sus contadores (ModCache)
    SwapOlvidarResidentes
    TecladoVaciar                      ' cola de teclado vacia (ModES)
End Sub

' "I=n D=n W=n": lecturas de instruccion, lecturas de dato y escrituras
Public Function AccesoContadores() As String
    AccesoContadores = "I=" & mLecturasInstr & " D=" & mLecturasDato & " W=" & mEscrituras
End Function

' =====================================================================
'  ETAPAS (stubs hasta la MMU y la cache)
' =====================================================================
' MMU: direccion virtual -> fisica. Stub: identidad sobre los 256 B de RAM
Private Function AccesoTraducir(ByVal va As Long, ByVal escritura As Boolean) As Long
    AccesoTraducir = AccesoDireccionFisica(va)
End Function

' Celda fisica que corresponde hoy a va, para la pantalla y el cargador:
' consulta la traduccion sin contar un acceso ni tocar los bits R y D.
' Stub: los 8 bits bajos, asi que hasta la MMU va y va + 100h comparten
' celda (el ensamblador avisa si un programa las usa las dos).
Public Function AccesoDireccionFisica(ByVal va As Long) As Long
    AccesoDireccionFisica = va And &HFF
End Function

' Cache (T23): L1I para las instrucciones y L1D para los datos, luego L2 y
' la RAM; el marco 7 de E/S va directo a la RAM (ModCache)
Private Function AccesoCacheLeer(ByVal pa As Long, ByVal tipo As String) As Long
    AccesoCacheLeer = CacheLeer(pa, tipo)
End Function

' Cache (T23): write-through sin write-allocate, siempre llega a la RAM
Private Sub AccesoCacheEscribir(ByVal pa As Long, ByVal valor As Long)
    CacheEscribir pa, valor
End Sub
