Attribute VB_Name = "ModAcceso"
Option Explicit

' =====================================================================
'  ModAcceso - interfaz de acceso a memoria de la CPU.
'
'  Punto de entrada unico de los accesos que hace la CPU. Solo lo llaman
'  las micro-operaciones MEMREAD y MEMWRITE (MicroEjecutar):
'
'    AccesoLeer(va, tipo) As Long   lee un byte de la direccion virtual va
'    AccesoEscribir(va, v)          escribe un byte (siempre es un dato)
'
'    va    direccion virtual de 9 bits (000h-1FFh, ver el mapa de memoria)
'    tipo  ACC_INSTR  busqueda de instruccion (F2, D3): ira a L1I
'          ACC_DATO   dato (E2 de LOAD): ira a L1D, igual que las escrituras
'
'  Orden de cada acceso:
'    1. MMU    pa = AccesoTraducir(va, escritura)            MMU (T19)
'    2. cache  AccesoCacheLeer(pa, tipo) / AccesoCacheEscribir   cache (T23)
'    3. RAM    MemRead(pa) / MemWrite(pa, v)
'  Cada etapa tiene su propio cuerpo, abajo, y cada tarea sustituye solo
'  el suyo. Una etapa que aun no existe es un stub que deja pasar el acceso.
'
'  Gancho de reemplazo de marco:
'    AccesoMarcoReemplazado(pfn)  lo llama la MMU (T20) cuando reutiliza un
'    marco; lo implementa la cache (T23) invalidando las lineas de ese
'    marco. Asi T20 y T23 no dependen entre si.
'
'  Arranque en frio: LOAD y RESET llaman a AccesoReiniciar, que pone a cero
'  los contadores, vacia la cache, devuelve al swap las paginas con D = 1,
'  deja todas fuera de la RAM y despues pone a 00h los marcos 0-6 (T46; el
'  swap se conserva), y reinicia la MMU y los dispositivos de E/S. Al final
'  avisa al recorrido de la tecla (RecorridoReinicio, T55).
'
'  La pantalla (matriz, ventana de memoria, inspector) y el ensamblador
'  siguen usando MemRead y MemWrite directamente: no pasan por aqui y no
'  cambian los contadores. Para saber que celda corresponde a una
'  direccion virtual usan AccesoDireccionFisica(va): la consulta de la MMU,
'  que no cuenta como acceso ni toca los bits R y D.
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

Public Sub AccesoEscribir(ByVal va As Long, ByVal v As Long)
    Dim pa As Long
    mEscrituras = mEscrituras + 1
    pa = AccesoTraducir(va, True)
    AccesoCacheEscribir pa, v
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
    SwapOlvidarResidentes              ' write-back de las paginas con D = 1; ninguna queda en RAM
    MemVaciarMarcos                    ' despues, los marcos 0-6 a 00h (T46, ModMemoria)
    MmuReiniciar                       ' panel MMU y sus contadores (ModVirtual)
    TecladoVaciar                      ' cola de teclado vacia (ModES)
    LcdVaciar                          ' bufer de video y cursor del LCD (ModES)
    RecorridoReinicio                  ' la tecla seguida: solo queda la del swap (T55, ModRecorrido)
End Sub

' "I=n D=n W=n": lecturas de instruccion, lecturas de dato y escrituras
Public Function AccesoContadores() As String
    AccesoContadores = "I=" & mLecturasInstr & " D=" & mLecturasDato & " W=" & mEscrituras
End Function

' =====================================================================
'  ETAPAS
' =====================================================================
' MMU (T19): direccion virtual -> fisica con la tabla de marcos. Es el
' acceso real: marca R (y D si escribe) y se ve en el panel MMU
Private Function AccesoTraducir(ByVal va As Long, ByVal escritura As Boolean) As Long
    AccesoTraducir = MmuTraducir(va, escritura)
End Function

' Celda fisica que corresponde hoy a va, para la pantalla y el cargador:
' consulta la traduccion sin contar un acceso ni tocar los bits R y D.
' Una pagina con P = 0 no tiene celda (-1, solo esta en el swap), salvo
' mientras se carga un programa: hasta T21 el cargador escribe en la celda
' de sus 8 bits bajos, asi que va y va + 100h comparten celda y el
' ensamblador avisa si un programa las usa las dos.
Public Function AccesoDireccionFisica(ByVal va As Long) As Long
    AccesoDireccionFisica = MmuConsultar(va)
End Function

' Cache (T23): L1I para las instrucciones y L1D para los datos, luego L2 y
' la RAM; el marco 7 de E/S va directo a la RAM (ModCache)
Private Function AccesoCacheLeer(ByVal pa As Long, ByVal tipo As String) As Long
    AccesoCacheLeer = CacheLeer(pa, tipo)
End Function

' Cache (T23): write-through sin write-allocate, siempre llega a la RAM
Private Sub AccesoCacheEscribir(ByVal pa As Long, ByVal v As Long)
    CacheEscribir pa, v
End Sub
