# Manual de uso — Simulador de CPU de 8 bits

**Español** · [English](MANUAL_EN.md)

Guía práctica del libro `SimuladorCPU8bits.xlsm`: qué hay en la hoja, dónde
se escribe el código, qué hace cada control y cómo se lee cada panel. La
arquitectura (buses, micro-palabra, memoria virtual, cachés, ISA) se explica
en el [README](../README.md). El [portal del proyecto](https://duranzzz.github.io/von-neumann-cpu-8bits-final/)
reúne este manual, la descarga, los videos y el módulo cuántico, en español
e inglés.

## Contenido

1. [Abrir el simulador](#1-abrir-el-simulador)
2. [Mapa de la hoja](#2-mapa-de-la-hoja)
3. [Navegar y leer](#3-navegar-y-leer)
4. [Escribir un programa](#4-escribir-un-programa)
5. [Mandos de ejecución](#5-mandos-de-ejecución)
6. [Catálogo de programas](#6-catálogo-de-programas)
7. [Qué se ve mientras corre](#7-qué-se-ve-mientras-corre)
8. [Memoria virtual: MMU, tabla de marcos y política](#8-memoria-virtual-mmu-tabla-de-marcos-y-política)
9. [Paneles de caché](#9-paneles-de-caché)
10. [Matriz de la RAM e inspector](#10-matriz-de-la-ram-e-inspector)
11. [Teclado, cola y LCD](#11-teclado-cola-y-lcd)
12. [Consola del sistema](#12-consola-del-sistema)
13. [Mensajes de error](#13-mensajes-de-error)
14. [Recetas rápidas](#14-recetas-rápidas)
15. [Guion para la demostración](#15-guion-para-la-demostración)

---

## 1. Abrir el simulador

1. Descarga **SimuladorCPU8bits.xlsm** con el
   [enlace directo](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/releases/latest/download/SimuladorCPU8bits.xlsm),
   que lleva siempre a la última versión. Antes de abrirlo, haz clic derecho
   en el archivo, abre **Propiedades**, marca **Desbloquear** y pulsa
   **Aceptar**.

   ![Propiedades de Windows con la casilla Desbloquear marcada](img/instalacion-1-desbloquear.png)

   Si Excel muestra la barra roja *Riesgo de seguridad*, cierra el libro y
   repite el desbloqueo.

   ![Aviso rojo Riesgo de seguridad de Excel que indica que las macros están bloqueadas](img/instalacion-2-riesgo.png)
2. Ábrelo con **Excel de escritorio para Windows**. Si aparece *Vista
   protegida*, pulsa **Habilitar edición**.

   ![Barra Vista protegida de Excel con el botón Habilitar edición](img/instalacion-3-vista-protegida.png)

   Pulsa **Habilitar contenido** en la barra amarilla. Sin macros, el mapa
   se ve y los botones quedan inactivos. Excel para la web no ejecuta VBA.

   ![Barra amarilla de Excel con el botón Habilitar contenido](img/instalacion-4-habilitar-contenido.png)
3. Trabaja en la hoja **Simulador**. Las hojas **Log** (la traza completa de
   micro-operaciones) y **Teoria** (resumen teórico y tabla de la ISA) son de
   consulta. La hoja **C++ (subconjunto)** traduce un subconjunto de C/C++ a
   ASM (apartado 4).
4. Al abrirlo, el simulador está **encendido** (botón **Power** en verde) y
   la CPU, en su **estado inicial**: registros a cero, log vacío y el
   programa elegido ya cargado.
5. Al cerrar **no pregunta si guardar**: lo que pasó durante la ejecución no
   se guarda. Para conservar un programa propio usa **Save** del catálogo
   (apartado 6), que guarda también el libro, o **Ctrl+S**.

---

## 2. Mapa de la hoja

La hoja **Simulador** es un mapa plano y grande, sin paneles inmovilizados.

| Zona | Dónde está | Qué contiene |
|---|---|---|
| **Banda de identidad** | Fila 1, a lo ancho | Logo, nombre del equipo, integrantes y proyecto. |
| **Mandos** | Arriba a la izquierda | **Power** (junto al título), botones de ejecución, *Velocidad*, *Animar datos*, el contador de instrucciones y ciclos, los botones de vista y *Seguir la acción*. |
| **Editor** | Debajo de los mandos | El programa en ensamblador y, debajo, los mensajes de estado. |
| **Disco** | Columna izquierda del mapa | *Program:* con su **Load**, el **catálogo** de programas y el **área de swap** (16 páginas). |
| **Memoria virtual (MMU)** | A la derecha del disco | La **tabla de marcos**, el panel **MMU · VA → PA** y la **política** de reemplazo (*Policy*). |
| **CPU** | Centro, arriba | Lista *Microprogram*, Control Unit (Clock, Decoder, Sequencer, fases y **Control word**), ALU con TMP1/TMP2, Op 1/Op 2 y Flags, registros AX–DX, PC, IR, MAR y MDR, el bus interno de datos y los indicadores tri-estado. |
| **Traza** | Derecha, arriba | El **log** de micro-operaciones, el panel de **narración** y la **leyenda** del mapa. |
| **Bus externo** | Franja central | Carriles de dirección virtual, direcciones, datos y control, con el valor de cada uno. |
| **RAM** | Abajo, a la izquierda | La **matriz** de 256 bytes (8 marcos de 32 B) y el **inspector** de celda. |
| **Cachés** | Abajo, al centro | Paneles **L1I**, **L1D** y **L2** y el tráfico con la RAM. |
| **Entrada / salida** | Abajo, a la derecha | **Teclado** (cola de 8 B), **LCD 8×1**, **consola del sistema** y, debajo, el **teclado en pantalla**. |

Los rótulos del mapa están en inglés (`MAR`, `Sequencer`, `Cache
hierarchy`…); los mensajes y la narración, en español.

![El mapa completo de la hoja Simulador con el ejemplo 1 a mitad de camino: arriba la banda del equipo, los mandos con el editor, el disco, la MMU, la CPU y la traza; en medio el bus externo; abajo la RAM, las cachés y la entrada/salida](img/vista-todo.png)

---

## 3. Navegar y leer

Los botones **Todo**, **CPU**, **Memoria**, **Disco**, **E/S** y **Demo**
(bajo los mandos) ajustan el zoom y el desplazamiento a cada zona. El zoom se
calcula con el tamaño de la ventana de Excel, así que cambia de un equipo a
otro.

| Vista | Qué encuadra | Zoom observado* |
|---|---|:---:|
| **Todo** | El mapa entero, para orientarse | 35 % |
| **CPU** | La CPU y la traza (log, narración y leyenda) | 65 % |
| **Memoria** | **Solo la matriz de la RAM**, para leer sus bytes | 130 % |
| **Disco** | Catálogo, swap, tabla de marcos y MMU | 51 % |
| **E/S** | Teclado, LCD, consola y teclado en pantalla | 65 % |
| **Demo** | **La Unidad de Control y el log, lado a lado**, para seguir STEP a STEP | 121 % |

\* En un monitor de 1360×768 con Excel maximizado y la cinta visible. En
otras pantallas el zoom será otro: las vistas Memoria y Demo acercan su
contenido todo lo que quepa (hasta el 400 % de Excel) y las demás quedan por
debajo del 100 %.

![Vista CPU con el ejemplo 1 en la micro-operación D5: la lista Microprogram, la Unidad de Control con la lámpara FAULT apagada, la ALU, los registros, el bus interno y, a la derecha, el log y la narración](img/vista-cpu.png)

![Vista Disco: el programa elegido con su Load, el catálogo, el área de swap con sus 16 páginas, la tabla de marcos y el panel MMU](img/vista-disco.png)

### Vista recomendada para la demostración: Demo

Para explicar el ciclo de instrucción con **STEP**, usa la vista **Demo**.
Divide la ventana en dos paneles que comparten las filas:

- **A la izquierda, la Unidad de Control:** el reloj (*Clock*, `T n`), el
  *Sequencer* con la fase, el *Decoder*, el IR, el PC y el panel **Control
  word** con sus 32 señales y la palabra en hexadecimal, binario y vertical.
- **A la derecha, el log:** sus 18 últimas líneas, con la más reciente arriba
  y resaltada.
- **Encima de la Unidad de Control:** los botones **STEP**, **STEP INSTR** y
  **Vista CPU**. Son los mismos mandos de siempre, así que no hace falta salir
  de la vista.

![Vista Demo: a la izquierda la Unidad de Control con el reloj en T 23, el Decoder, el IR, el PC y la palabra de control; a la derecha el log, con la micro-operación más reciente arriba](img/vista-demo.png)

Con 1360×768, Excel maximizado y la cinta visible abrió al **121 %**. A ese
zoom, la palabra en hexadecimal se lee a unos 8 pt, las señales a unos 7 pt y
el log a unos 10 pt, sin desplazarse ni cambiar de hoja. En cada STEP, el
reloj (`T 5`), la línea de arriba del log (`[0005] FETCH F5 …`) y las señales
encendidas corresponden al mismo micropaso.

Para enseñar los **registros y los buses**, pulsa **Vista CPU** (encima de la
Unidad de Control o en los mandos): quita la división y vuelve a encuadrar la
CPU entera. *Seguir la acción* no mueve los paneles de la vista Demo.

- En la vista **Memoria**, a ese 130 % el hexadecimal y el decimal se leen a
  unos 12 pt. El **binario** y el **mnemónico** van en dos líneas dentro de
  cada casilla y se ven a unos **6 pt**: pequeños, pero legibles. Si hace
  falta, acerca un poco más con el zoom de Excel.
- La **leyenda** del mapa (8 pt) está en la zona de la traza y el título del
  log, a 10,5 pt; se leen bien en la vista **CPU** o acercando el zoom.
- Con **Seguir la acción** marcado, el mapa se desplaza solo hasta la ruta
  que se ilumina, sin cambiar el zoom. Viene desmarcado.
- Para leer un panel pequeño, también vale el zoom de Excel (Ctrl + rueda del
  ratón): la hoja no tiene paneles inmovilizados. La vista Demo divide la
  ventana, y cualquier otra vista la deja entera de nuevo.

---

## 4. Escribir un programa

El código se escribe **solo en la columna `Código` del editor**: las 40
celdas **`C13:C52`**, bajo el título *Programa en ensamblador* y la
cabecera *Dir · Código · Bytes*.

```
        B      C                          D
  11    Programa en ensamblador
  12    Dir    Código                     Bytes
  13    000    MOV AX, 5                  10 05     <- escribe aquí
  14    002    HLT                        00        <- y aquí
  ...
  52
  53    (mensajes de estado: errores y confirmaciones)
```

- **`Dir`** y **`Bytes`** no se escriben a mano: las rellena **LOAD** con la
  dirección virtual de cada línea y su código máquina.
- **Una instrucción por línea.** Puedes dejar líneas en blanco. Si una línea
  es muy larga, Excel la encoge para que quepa; se ensambla igual.
- El apóstrofo que ves en la barra de fórmulas (`'MOV AX, 0`) no forma parte
  del programa: es la marca de Excel para «esto es texto». No hace falta
  escribirlo.
- Para empezar rápido, elige un programa del catálogo (apartado 6).

### Formato de una línea

```
[etiqueta:]  instrucción  [operando[, operando]]   [; comentario]
```

| Elemento | Regla | Ejemplo |
|---|---|---|
| Etiqueta | letras, dígitos y `_`; termina en `:`; no distingue mayúsculas | `bucle:` |
| Registro | `AX`, `BX`, `CX` o `DX` | `ADD CX, DX` |
| Inmediato | un número de un byte | `MOV AX, 5` |
| Memoria | entre corchetes, de `000h` a `1FFh` | `LOAD AX, [80h]` · `STORE [1A0h], BX` · `LOAD CX, [NUM1]` |
| Indirecto por BX | `[BX]`: la dirección es el valor de BX (`000h`–`0FFh`); solo BX | `LOAD DX, [BX]` · `STORE [BX], AX` |
| Destino de salto | etiqueta o dirección, **sin** corchetes, en `000h`–`0FFh` | `JNZ bucle` |
| Puertos de E/S | `[KBD]` y `[LCD]` | `IN AX, [KBD]` · `OUT [LCD], AX` |
| Comentario | desde `;` hasta el final | `; producto = 0` |

**Números:** `12` decimal · `0Ch` o `0x0C` hexadecimal · `1010b` binario ·
`-1` negativo (se guarda como `FFh`, complemento a 2). Los inmediatos y los
datos de `DB` caben en un byte: 0–255, o −128 a 127 con signo.

**Direcciones:** son virtuales, de 9 bits. Los datos pueden ir en
`000h`–`1FFh`; las instrucciones y los destinos de salto, en `000h`–`0FFh`,
porque el PC es de 8 bits. Cada dirección virtual tiene su propio byte:
`0A0h` y `1A0h` son datos distintos.

**Directivas:** `ORG n` sigue ensamblando en la dirección `n` (hasta
`1FFh`); `DB a, b, …` reserva bytes con esos valores (`NUM1: DB 5`).

**Alias de x86:** `MOV reg, [dir]` = `LOAD`, `MOV [dir], reg` = `STORE`
(también con `[BX]`), `JE` = `JZ`, `JNE` = `JNZ`. No hay registros de 32
bits, direccionamiento indexado con desplazamiento, `MUL`, `DIV`, `PUSH`,
`POP`, `CALL` ni `RET`: la multiplicación se hace con un bucle de sumas
(programa 1 del catálogo).

**Indirecto por BX:** `LOAD reg, [BX]` lee la celda cuya dirección es BX, y
`STORE [BX], reg` escribe en ella. Ocupan 1 byte (`C0h`–`C3h` y
`C8h`–`CBh`), y el bit A8 vale 0, así que llegan a `000h`–`0FFh`. Con STEP
se ve `E1 MAR ← BX`: el cable `BX → MAR` se enciende y la micro-palabra
lleva `En_BX` y `Ld_MAR`. `[AX]`, `[CX]` y `[DX]` son un error: solo BX
sirve de base. Para recorrer un arreglo, se incrementa BX en un bucle
(ejemplo 4 del catálogo).

### Instrucciones

| Grupo | Instrucciones | Notas |
|---|---|---|
| Transferencia | `MOV AX, 5` · `MOV DX, CX` | No alteran flags. |
| Memoria | `LOAD CX, [80h]` · `STORE [1A0h], AX` | Direcciones `000h`–`1FFh`; no alteran flags. |
| Memoria indirecta | `LOAD DX, [BX]` · `STORE [BX], AX` | 1 byte; la dirección es BX (`000h`–`0FFh`); no alteran flags. |
| Aritméticas | `ADD` · `SUB` · `INC CX` · `DEC DX` | Actualizan `ZF CF SF OF`; `INC` y `DEC` no tocan `CF`. |
| Lógicas | `AND` · `OR` · `XOR` · `NOT AX` | Ponen `CF = OF = 0`; `NOT` no toca flags. |
| Comparación | `CMP CX, 5` | Resta sin guardar: solo deja los flags. |
| Saltos | `JMP` · `JZ`/`JE` · `JNZ`/`JNE` · `JC` · `JNC` · `JS` · `JNS` | Destino: etiqueta o dirección. |
| E/S | `IN reg, [KBD]` · `OUT [LCD], reg` | 1 byte; no tocan flags. `IN` da `00h` con la cola vacía. |
| Control | `HLT` · `NOP` | `HLT` detiene el reloj. |

Las operaciones de dos operandos aceptan registro e inmediato (`ADD CX, 5`) o
dos registros distintos (`SUB DX, BX`); un registro consigo mismo
(`MOV CX, CX`) no existe. `INC`, `DEC` y `NOT` operan sobre un registro. La
tabla completa, con los 165 opcodes, está en la hoja **Teoria** y en el
README.

### Colores del editor

Al cargar o escribir, cada palabra se colorea según lo que el ensamblador
entendió. Si una palabra sale en **rojo** sin ser `HLT` o `NOP`, el
ensamblador no la reconoce.

| Color | Qué es |
|---|---|
| Gris claro en cursiva | Comentario |
| Morado en negrita | Etiqueta o referencia a una etiqueta |
| Azul | `MOV` |
| Azul oscuro | `LOAD`, `STORE` y los operandos `[dir]` |
| Verde | `ADD`, `SUB`, `CMP`, `INC`, `DEC` |
| Verde azulado | `AND`, `OR`, `XOR`, `NOT` |
| Naranja | Saltos |
| Rojo | `HLT`, `NOP` y toda palabra que no reconoce |
| Gris oscuro | `ORG` y `DB` |
| Magenta | Registros |
| Ámbar | Números |
| Verde oscuro | `IN`, `OUT`, `[KBD]` y `[LCD]` |

### Ejemplo mínimo

```asm
        LOAD AX, [NUM1]    ; AX = primer número
        LOAD BX, [NUM2]    ; BX = segundo número
        ADD AX, BX         ; AX = AX + BX
        STORE [RES], AX    ; guarda el resultado
        HLT                ; detiene el reloj

        ORG 80h            ; datos
NUM1:   DB 5
NUM2:   DB 3
RES:    DB 0
```

Pulsa **LOAD** y después **RUN**: al llegar a `HLT`, `RES` (`082h`) vale 8.

### En el subconjunto C/C++ (hoja «C++ (subconjunto)»)

Es un **subconjunto pequeño de C/C++, no C++ completo**: el libro lo traduce
a ASM de la ISA sin programas externos, y ese ASM se carga como cualquier
programa del editor.

1. En la hoja **C++ (subconjunto)**, elige un ejemplo en la celda amarilla y
   pulsa **Abrir**, o escribe tu código en la columna *Código C/C++*, una
   sentencia por línea.
2. **Compilar** traduce sin tocar el simulador. Muestra el ASM, la línea de C
   de cada instrucción y las variables con su dirección (`100h`, `101h`…). Si
   hay un error, el mensaje dice su línea y la marca en rojo.
3. **Compilar y cargar** traduce, copia el ASM al editor del simulador y
   pulsa LOAD; después lleva a la hoja **Simulador**.
4. Ejecuta con **RUN** o **STEP** como cualquier programa.
5. De vuelta en la hoja C++, **Variables** muestra el valor de cada variable
   en memoria, sin contar accesos.

Lo que admite está en la tabla de la propia hoja. En resumen:

- **Tipos:** `int`, `char`, `unsigned char` y `uint8_t`, todos de 8 bits sin
  signo (0–255).
- **Declaraciones:** fuera de `if` y `while`.
- **Asignaciones:** `=`, `+=`, `-=`, `++` y `--`.
- **Expresiones:** con `+` y `-`.
- **Condiciones:** una comparación (`==`, `!=`, `<`, `>`, `<=`, `>=`), sin
  signo.
- **Control:** `if`/`else` y `while`, con la `{` en la misma línea;
  `int main() { … }` y `return 0;` son opcionales.

La aritmética es módulo 256 (`255 + 1 = 0`). El ASM generado tiene que caber
en las 40 líneas del editor del simulador.

Un error de traducción no toca el programa que ya está cargado. Errores
típicos:

| Mensaje | Qué pasa |
|---|---|
| `la variable y no está declarada` | Falta `int y;` antes de usarla. |
| `el número 300 no cabe en 8 bits (0-255)` | Los valores van de 0 a 255. |
| `solo se admiten + y -` | No hay `*`, `/` ni `%`. |
| `for no está admitido: usa while` | Igual con `do`, `switch` y `break`. |
| `falta la } que cierra el while de esta línea` | Bloque sin cerrar. |
| `el ASM generado ocupa 43 líneas y el editor del simulador tiene 40` | Hay que acortar el programa. |

---

## 5. Mandos de ejecución

![Los mandos (Power, LOAD, STEP, STEP INSTR, RUN, PAUSE, RESET, la velocidad, Animar datos y los botones de vista), el editor con el ejemplo 1 y, a la derecha, el catálogo de programas](img/crud-catalogo.png)

| Mando | Qué hace |
|---|---|
| **LOAD** | Ensambla el editor y carga el programa en las **páginas virtuales** del swap. Si acabas de elegir otro programa en el catálogo y no has tocado el editor después, carga ese, como el **Load** del catálogo. Registros y PC a 0, RAM a `00h`, todas las páginas fuera de la RAM, cachés vacías y contadores a 0, cola y LCD vacíos. La primera búsqueda provocará un fallo de página. |
| **STEP** | Una **micro-operación** (un ciclo de reloj). |
| **STEP INSTR** | Termina la instrucción en curso. |
| **RUN ▶** | Ejecuta hasta `HLT` (o PAUSE). Si pasa de 20 000 ciclos se detiene y avisa de un posible bucle infinito. |
| **PAUSE ‖** | Detiene RUN al acabar la micro-operación en curso. |
| **↺ RESET** | Registros y PC a 0. Las páginas modificadas (`D = 1`) **vuelven antes al swap**, los marcos 0–6 quedan a `00h`, las cachés vacías y la cola y el LCD vacíos. El swap conserva el programa y los datos que cambió la ejecución. |
| **Power** | Junto al título. Verde *ON*: encendido; gris *OFF*: apagado (el Sequencer y el reloj dicen `OFF`). Apagar hace lo mismo que RESET con la memoria; encender es un arranque en frío. |
| **Velocidad** | Deslizador de 1 (lento) a 10 (máximo); el rótulo dice el valor (*Velocidad 10/10*). |
| **Animar datos** | Marcado, el dato viaja por los buses y se ven los pasos de cada fallo de página. Desmarcado, solo se iluminan las rutas y todo va mucho más rápido. |
| **Instrucciones / Ciclos T** | Cuántas instrucciones y micro-operaciones lleva el programa. |

- **LOAD y RESET no son lo mismo:** RESET conserva en el swap lo que la
  ejecución anterior escribió (por ejemplo, el ejemplo 1 deja `NUM2` en 0),
  así que repetir tras RESET no da necesariamente los mismos resultados ni
  los mismos contadores. Para repetir exactamente, usa **LOAD**.
- **Mientras RUN está en marcha**, pulsar otro botón no lo interrumpe a medias:
  el simulador detiene la CPU al acabar la micro-operación en curso y después
  hace lo que pide el botón, sin que haga falta pulsarlo otra vez. Las órdenes
  de la consola que cambian la CPU o el editor esperan igual.
- **Power apaga de forma ordenada:**
  - Con RUN en marcha, la CPU se detiene al acabar la micro-operación en
    curso y entonces se apaga. El apagado sustituye a un botón pendiente, y
    ningún otro botón lo sustituye a él.
  - Como RESET, primero devuelve al swap las páginas modificadas y después
    deja a cero la CPU, la RAM, las cachés, el teclado y el LCD.
  - El swap y el catálogo, que están en el disco, se conservan; también el
    editor, el programa elegido y la vista.
- **Encender** es un arranque en frío: el programa sigue en el swap, y STEP o
  RUN lo ejecutan desde el PC 0. Para empezar con el programa del editor,
  pulsa LOAD.
- **Apagado no hacen nada** LOAD, STEP, STEP INSTR, RUN, RESET, los **Load**
  del catálogo, **Assemble & Run**, el teclado ni la edición de la matriz,
  ni sus órdenes de consola (`CARGAR`, `PASO`, `INSTR`, `EJECUTAR`, `RESET`,
  `TECLA`). Lo avisan en la barra de estado, en el aviso del teclado o en la
  consola.
- **Apagado siguen funcionando** Power, las vistas, el editor, New, Open,
  Verify, Save, Delete, Restore examples, los formatos de la matriz y las
  órdenes de consulta.
- **Duración orientativa de RUN** sin animación y a velocidad 10, medida en
  el equipo de pruebas: unos 0,2 s por micro-operación. El ejemplo 1
  (470 ciclos) tarda menos de 2 minutos; el programa 1 (582 ciclos), unos
  2.

---

## 6. Catálogo de programas

Está arriba, en el **disco**:

- **Program:** — desplegable con el programa elegido. Su botón **Load**
  copia ese programa al editor y lo carga (como LOAD).
- **Program catalog** — la lista (`#`, *Program*, *Lines*, *Origin*:
  `example` los del libro, `edited` un ejemplo guardado con otro texto, en
  ámbar, y `user` los guardados por ti). **Un clic en una fila** elige ese
  programa. Si hay más de siete, la lista se desplaza para que el elegido se
  vea.

Debajo de la lista está el **editor CRUD**: crear, leer, modificar y borrar
programas, y ejecutarlos.

| Botón | Qué hace |
|---|---|
| **New** | Vacía el editor y el nombre de *Save as*. Si el editor tiene cambios sin guardar, el primer clic **solo avisa**; el segundo seguido (o **Confirm**) los descarta y **Cancel** los conserva |
| **Open** | Copia el programa elegido al editor, sin cargarlo, y pone su nombre en *Save as* |
| **Delete** | Pregunta «¿Borrar "X"?» y, con **Confirm**, quita el programa elegido. También vale para un ejemplo del libro |
| **Verify** | Ensambla el editor **sin cargarlo**: no toca la RAM, el swap ni el programa que ya estaba cargado. Si hay un error, marca la línea en rojo y lo dice en la fila de resultado |
| **Load** | Abre el programa elegido y lo carga en las páginas virtuales |
| **Assemble & Run** | Ensambla **lo que hay en el editor**, lo carga y arranca **RUN**, todo en un clic. Con un error de ensamblado no carga nada, marca la línea en rojo y no arranca |
| **Save as:** + **Save** | Guarda el editor con el nombre de la celda amarilla **y guarda el libro**, así sigue ahí al reabrirlo. Si el nombre ya existe (un ejemplo del libro o un programa tuyo), pregunta «¿Reemplazar "X" con el editor?» |
| **Restore examples** | Si algún ejemplo cambió o falta, pregunta y, con **Confirm**, devuelve los 11 ejemplos de fábrica, con su texto y su orden. Tus programas se quedan detrás |

**La pregunta.** Reemplazar, borrar, restaurar y descartar cambios preguntan
en la última fila del panel, en ámbar, con los botones **Confirm** y
**Cancel**. Esos botones solo aparecen cuando hay algo que confirmar:
- **Confirm** hace lo que se preguntó.
- **Cancel** lo deja todo como estaba.
- Cualquier otro botón del catálogo, elegir otro programa o escribir en el
  editor también cancela la pregunta.

No hay ventanas emergentes.

La fila de resultado, encima de la pregunta, muestra cómo terminó la última
acción: en verde si fue bien, en rojo si es un error y en ámbar si espera
una confirmación.

**Un ciclo completo**, paso a paso:

1. **New** vacía el editor y el nombre de *Save as*:

   ![Tras New: el editor vacío, Save as en blanco y la fila de resultado en verde](img/crud-nuevo.png)

2. Escribe el programa en la columna *Código*, ponle nombre en **Save as**
   («Mi programa») y pulsa **Save**. La lista lo añade con el origen `user`:

   ![Tras Save: «Mi programa» en la fila 12 del catálogo, con 5 líneas y origen user, y el editor con su código](img/crud-guardar.png)

3. Elígelo y pulsa **Delete**: la pregunta aparece en ámbar con **Confirm**
   y **Cancel**. **Cancel** lo deja en el catálogo:

   ![Tras Delete: la pregunta «¿Borrar "Mi programa"?» en ámbar con los botones Confirm y Cancel](img/crud-borrar.png)

**Editar un ejemplo del libro.** Pulsa **Open**, cambia el código y pulsa
**Save** (el nombre ya está puesto); confirma el reemplazo. La lista lo
marca como `edited`, y **Restore examples** devuelve el original, que el
libro guarda en una copia de fábrica oculta.

### Programas del libro

| Programa | Qué muestra | Resultado al llegar a `HLT` |
|---|---|---|
| 1. Multiplicación por sumas sucesivas | Bucle con `CMP` + `JZ` | `PROD` (`082h`) = 15 (5 × 3) |
| 2. c = a + b | El ejemplo de la diapositiva *Conexión con C++ y ASM* | `c` (`082h`) = 8 (5 + 3) |
| 3. Mayor de dos números | `CMP` + `JC` | `MAYOR` (`082h`) = 42 (entre 23 y 42) |
| 4. Suma de un arreglo con [BX] | Indirecto por BX: `LOAD DX, [BX]` en un bucle y `STORE [BX], AX` | `SUMA` (`085h`) = 51 (3 + 7 + 12 + 20 + 9), `BX` = `85h` |
| **Programa 1** · A x B con CX y DX (desborde) | Cuatro registros, bucle decreciente (`DEC CX` + `JNZ`) y desborde (`CF`) | Con `A = 12`, `B = 10`: `DX = 120`, `PROD = 120`, `DESB = 0`, `CF = 0` |
| **Programa 2** · Eco del teclado en el LCD | Sondeo con `IN`, eco con `OUT` | Las 8 teclas aparecen en el LCD |
| **Programa 3** · Fallos de página y caché (FIFO/LRU) | 8 páginas con 7 marcos: reemplazo, write-back y cachés | Ver la tabla de abajo |
| **Programa 4** · Presión del swap (16 páginas) | Las 16 páginas del swap con 7 marcos: write-back y swap lleno | Ver abajo |
| **Programa 5** · Del teclado al swap (write-back) | Una tecla leída por `IN` hasta el swap: página sucia y write-back | Ver abajo |
| **Programa 6** · Recorridos de la caché (L1/L2/RAM) | Llenados, aciertos, write-through, LRU e inclusión en L1I, L1D y L2 | Ver abajo |
| **Programa 7** · Demostración de todos los componentes | Una pasada por cada bloque: teclado, LCD, ALU, buses, MMU, cachés y swap | Ver abajo |

**Programa 1, segunda entrada (desborde):** pulsa **Open**, cambia en el
editor `A: DB 12` por `A: DB 30` y pulsa **LOAD**. La novena suma pasa de
255: `AX = 1`, `CX = 2` (quedaban 2 vueltas), `DX = 14`; `PROD = 14`,
`DESB = 1`, `CF = 1`.

**Programa 2:** carga el programa, escribe `ABCDEFGH` en la celda *Type* del
teclado (Enter) o pulsa esas teclas en el teclado en pantalla, y pulsa RUN:
el LCD muestra `ABCDEFGH` y el programa llega a `HLT`. Con 9 teclas (cambia
`CANT: DB 8` por `CANT: DB 9` y pulsa LOAD):

1. Teclea `ABCDEFGHI`: entran 8 y la novena se **rechaza a la vista**
   (`Queue full (8 of 8): key 'I' rejected`), porque la cola solo tiene
   8 bytes.
2. Pulsa RUN: el LCD repite las ocho y el programa sigue esperando la
   novena (si nadie teclea, RUN se detendría al llegar a 20 000 ciclos).
3. Pulsa **PAUSE**, teclea `I` (Enter) y vuelve a pulsar **RUN**: la `I`
   aparece en la posición 0 del LCD (`IBCDEFGH`) y el programa termina.

**Programa 3:** elige la política en *Policy* **después de Load y antes de
RUN**. Resultados exactos (calculados a mano en el README y comprobados por
las pruebas):

| Tras LOAD | Fallos | Expulsiones | Write-back | L1I | L1D | L2 | RAM (líneas / bytes) |
|---|:---:|:---:|:---:|:---:|:---:|:---:|:---:|
| FIFO | 17 | 10 | 1 | 33/8 | 2/14 | 0/22 | 20 / 2 |
| LRU | 15 | 8 | 1 | 35/6 | 2/14 | 0/20 | 18 / 2 |

Con FIFO, la página del código (la 0) es la más antigua y sale; la búsqueda
de `DEC CX` (`012h`) falla y hay que traerla otra vez. Con LRU se conserva,
porque se usa en cada búsqueda.

**Programa 4:** usa las 16 páginas del swap con solo 7 marcos.

1. **Load** del programa 4, elige la política en *Policy* y pulsa la vista
   **Disco**, que muestra el swap y la tabla de marcos.
2. Pulsa RUN, o STEP INSTR para ir página a página. Cada `STORE` escribe
   *k*·11h en la página *k* (de `22h` en la 2 a `FFh` en la 15).
3. Al llegar a `HLT`, compara el swap con la tabla:
   - las páginas 2–11 ya volvieron al swap con su byte (write-back);
   - las 12–15 siguen en la RAM con `D = 1`, y en el swap aún tienen `00h`;
   - la página 2 volvió a la RAM desde el swap: `BX = 22h`.
4. Pulsa **RESET**: las páginas 12–15 vuelven al swap y el swap queda lleno.
   La RAM queda vacía.

| Tras LOAD | Fallos | Expulsiones | Write-back | Al llegar a `HLT` |
|---|:---:|:---:|:---:|---|
| FIFO | 20 | 13 | 10 | `AX = FFh`, `BX = 22h`, `CX = 88h`; en RAM 1, 2, 8 y 12–15 |
| LRU | 18 | 11 | 10 | Lo mismo; LRU no saca la página del código mientras se usa |

No hay página 16. El ensamblador rechaza `STORE [200h], AX` y `ORG 200h`
(*máxima 1FFh*) y el código fuera de `000h`–`0FFh`, y un LOAD que falla no
deja ningún programa cargado.

**Programa 5:** sigue una tecla real desde la cola del teclado hasta el swap.

1. **Load** del programa 5 y elige la política en *Policy*.
2. Teclea una tecla (celda *Type* o teclado en pantalla), por ejemplo `A`.
   Si pulsas RUN antes, el programa espera la tecla.
3. Pulsa RUN, o STEP INSTR para ir instrucción a instrucción, y mira el
   panel **Byte trace**, bajo el disco (vista **Todo**). Marca en orden:
   cola (`E0h`) → `IN` y MDR → `AX` → `STORE [040h]`: la MMU traduce y la
   tecla llega a la RAM → página 2 sucia (`D = 1`).
4. Tras ese `STORE`, la fila **RAM / swap** sale en rojo: la RAM tiene la
   tecla y el swap aún `00h` en `040h`. Un `STORE` no escribe en el swap.
5. Cuando la página 2 sale de la RAM, su write-back lleva la tecla al swap
   (etapa 7) y la fila pasa a verde; `LOAD CX, [040h]` la trae de vuelta
   (etapa 8).

| Tras LOAD | Fallos | Expulsiones | Write-back | Write-back de la tecla | Al llegar a `HLT` |
|---|:---:|:---:|:---:|---|---|
| FIFO | 10 | 3 | 2 | En la búsqueda de `LOAD CX` (`015h`) | `AX = CX` = la tecla, `BX = 33h`; swap `040h` = la tecla |
| LRU | 9 | 2 | 2 | En `STORE [100h]` (`013h`) | Lo mismo |

Con *Animar datos* cada etapa se resalta en el panel, en la cola y en el
swap; sin animar se anota lo mismo, sin pausas. RESET o Power antes del
write-back también devuelven la página al swap (etapa 7, *RESET/Power*).

**Programa 6:** muestra los recorridos reales de las cachés.

1. **Load** del programa 6 y pulsa la vista **Todo** o acerca el zoom a la
   zona *Cache hierarchy*. Bajo L2, el panel **Cache path** lista los últimos
   sucesos, el más reciente arriba, y el detalle del último acceso.
2. Pulsa STEP INSTR, o RUN con *Animar datos*, y sigue cada acceso:
   - la primera vuelta llena L1I, L1D y L2 desde la RAM;
   - `LOAD BX, [B]` acierta en L1D;
   - cada `STORE [B]` es write-through: la L1D si tiene la línea, la L2 y
     siempre la RAM;
   - la segunda vuelta reutiliza la L2 (L1 MISS, L2 HIT) y la RAM no se lee.
3. `STORE [D]` no carga la línea (sin write-allocate): solo cambia la RAM.
4. La búsqueda de `018h` llena la L2 y saca la línea de `C`, la de uso más
   antiguo, que **sale también de L1D** (inclusión): `LOAD AX, [C]` vuelve a
   la RAM.

| Tras LOAD | L1I | L1D | L2 | RAM | Al llegar a `HLT` |
|---|:---:|:---:|:---:|---|---|
| Aciertos / fallos | 31 / 6 | 4 / 8 | 8 / 8 | 7 líneas leídas y 5 bytes escritos | `AX = BX = DX = 33h`, `CX = 2` |

Con *Animar datos* se ve el camino de cada acceso:

- un acierto sale de L1 por la guía de datos de la caché;
- un fallo trae la línea de L2, o de la RAM a L2 y a L1;
- la víctima de L2 (y el L1 que la pierde) se marca en salmón.

En una lectura que atiende la caché no se encienden las rutas de la RAM.
Sin animar, el resultado es el mismo. Editar un byte de la matriz durante
una pausa invalida su línea, y el panel lo anota.

**Programa 7:** la demostración de todos los componentes, en una pasada.

1. **Load** del programa 7 y vista **Todo**. Teclea `AB` (celda *Type* o
   teclado en pantalla); sin teclas, el programa espera.
2. Pulsa RUN con *Animar datos*, o STEP INSTR, y sigue:
   - las dos teclas salen de la cola, `IN` las deja en `AX` y `BX`, y `OUT`
     las muestra en el LCD;
   - `ADD CX, BX` da `83h` con SF = 1 y OF = 1;
   - el `STORE [SUMA]` provoca un fallo de página y, sin write-allocate, solo
     escribe la RAM;
   - el `LOAD` trae la línea a L2 y a L1D;
   - el `STORE [TECLA]` acierta en L1D y deja la tecla en la RAM con la
     página sucia (*Byte trace*, etapa 6).
3. Al llegar a `HLT`, `ADD DX, 7Dh` ha dado `00h` con ZF = 1 y CF = 1. Pulsa
   **RESET**: la página 2 vuelve al swap (`040h`–`041h` = `83 42`).
4. Pulsa **Power** dos veces, teclea `CD` y pulsa RUN: el programa sigue en
   el swap y termina con `DX = 04h` y CF = 1.
5. Para lo que no cabe en esta pasada, sigue la matriz de cobertura del
   README (programa 7): los programas 3, 4, 5 y 6 y la hoja C++.

| Con `AB` | Resultado al llegar a `HLT` |
|---|---|
| Registros | `AX = 41h`, `BX = 42h`, `CX = 83h`, `DX = 00h`; ZF = CF = 1 |
| E/S | LCD `AB`; la cola, vacía |
| MMU | 22 traducciones y 2 fallos de página, sin expulsiones |
| Cachés | L1I 16/3, L1D 1/2, L2 1/5; la RAM, 4 líneas leídas y 2 bytes escritos |

---

## 7. Qué se ve mientras corre

- **Editor:** la línea amarilla es la instrucción en ejecución.
- **Indicador de fases** (`FETCH`, `DECODE`, `EXECUTE`, `STORE`) y lista
  **Microprogram**: la micro-operación actual en naranja; las grises ya
  pasaron.
- **Control word** (bajo el Sequencer): las 32 señales de la micro-palabra,
  una caja por bit: **naranja** = `En` (pone su dato en un bus), **verde** =
  `Ld` (carga), **morado** = línea `MEM_R`, `MEM_W`, `IO_R` o `IO_W`,
  **azul** = la ALU. Debajo, la palabra en hexadecimal y binario y la
  **vertical** de 16 bits (emisor, destino, operación de la ALU y líneas).
- **Buses:** **azul** direcciones, **celeste** dirección virtual, **verde**
  datos, **morado** control. La ruta activa se ilumina en **naranja** y, con
  *Animar datos*, un rótulo ámbar lleva el valor. Discontinuo = libre.
- **Buffers tri-estado:** junto a cada componente de un bus, su valor si
  está habilitado (`En`), `Ld` si carga, `Z` si está desconectado y `X` si
  hay colisión.
- **Reglas de los buses:** si en un pulso hubiera dos emisores en un bus, o
  dos líneas `MEM`/`IO` a la vez, la CPU se detiene, la barra de estado dice
  qué señales chocan, el panel de la micro-palabra muestra `BUS COLLISION` y
  la lámpara FAULT se enciende. Ningún programa de la ISA lo provoca; LOAD o
  RESET permiten seguir.
- **Lámpara FAULT** (Unidad de Control, bajo el reloj): gris (`FAULT · none`)
  mientras no hay fallo. Un fallo de ejecución detiene la CPU y la enciende
  en rojo con la causa y la dirección: opcode inválido, E/S sin dispositivo,
  el PC más allá de `FFh`, un dato ejecutado, un acceso al marco 7 o una
  colisión. Un recuadro rojo rodea la celda en la matriz y el log añade una
  fila `FAULT`. RESET, LOAD y Power la apagan (apartado 13).
- **Registros:** chips azul marino con su valor; parpadean en ámbar al
  recibir uno nuevo. **Flags**: `1` en azul marino cuando están activos.
- **ALU:** los selectores **Op 1** (TMP1 o el PC) y **Op 2** (TMP2 o la
  constante 1) y el chip **Operation** (`ADD`, `SUB`, `INC`…).
- **Bus externo:** la etiqueta de cada carril (`VA 080h`, `PA 20h`,
  `Read 07h`, `MEM_R=1 …`).
- **Líneas del bus de control** (sobre el carril de control): `RD`, `WR`,
  `IOR`, `IOW`, `CLK` y `RST`, en **morado** con `1` cuando están activas.
  `CLK` cambia en cada micro-operación y `RST` se enciende durante RESET y
  Power (con *Animar datos* se deja ver un instante).
- **Log de micro-operaciones** (zona de la traza): las últimas 18
  micro-operaciones, la más reciente arriba. La hoja **Log** guarda todas,
  con los registros, los flags y la micro-palabra (columnas T, U y V).
- **Narración:** qué acaba de pasar, en palabras.

---

## 8. Memoria virtual: MMU, tabla de marcos y política

![Zona de memoria virtual con el programa 4 y la política Clock, tras el octavo fallo de página: la tabla de marcos con R = 0 en las páginas 2 a 7, la página 8 en el marco 0, el panel MMU y la política Clock con la manecilla en el marco 1](img/clock-politica.png)

- **Swap area** (disco): 16 páginas de 32 B, dos filas de 16 bytes por
  página; a la derecha, cada página y el marco en el que está, o `-`. Es solo
  de lectura: lo llenan LOAD y la paginación.
- **Frame table**: por página, `VPN`, `P` (presente), `PFN` (marco), `D`
  (modificada, la pone un `STORE`), `R` (referenciada), el orden de carga
  (FIFO) y el último uso (LRU). **Haz clic en una fila** para explorarla:
  un recuadro naranja rodea esa página en el swap y, si está en la RAM, su
  marco en la matriz; la barra de estado da su VA, el marco y su PA, `D`,
  `R`, el orden FIFO y el último uso, o avisa de que no está en la RAM
  (`P = 0`). Es solo una consulta: no cambia la tabla, los contadores ni la
  CPU, funciona con el simulador apagado y durante RUN, y el recuadro
  desaparece con el siguiente acceso a memoria.
- **MMU · VA → PA**: la traducción de cada acceso en hexadecimal y binario,
  `PA = PFN × 32 + offset` y la cuenta de traducciones (`T`) y fallos
  (`F`). Un fallo se marca en rojo y el aviso lo dice, por ejemplo
  `Page fault: page 8 -> frame 0, evicts page 0 (FIFO)`.
- **Policy**: desplegable **FIFO**, **LRU** o **Clock** (Reloj) y la cuenta
  de expulsiones y write-back; con Clock, también el marco al que apunta la
  manecilla (`hand → frame 3`). Cámbialo antes de RUN; vale para los fallos
  siguientes.

**Reloj (Clock).** Una manecilla recorre en círculo los marcos 0–6; el 7, el
de E/S, nunca entra.
- Sin marco libre, mira la página del marco al que apunta.
- Con `R = 1` (se usó desde la última pasada), la página pasa a `R = 0` y la
  manecilla avanza: es la segunda oportunidad.
- La primera página con `R = 0` sale, y la manecilla queda en el marco
  siguiente.

Ejemplo, en el programa 4: al escribir en la página 8 todas tienen `R = 1`.
La manecilla da una vuelta borrando R y sale la página 0, la del marco 0.
Más tarde, `LOAD BX, [040h]` encuentra la página 1 del código con `R = 1`,
la salva y saca la 10. Mira la columna `R` de la tabla de marcos durante un
fallo, con STEP: se ve cómo la manecilla la borra. LOAD, RESET y Power la
vuelven al marco 0.

La primera búsqueda tras LOAD falla en la página 0. Con *Animar datos* se ve
cada paso del fallo: elegir marco (el libre de número más bajo o la
víctima), write-back si la víctima tenía `D = 1`, traer la página e
invalidar sus líneas de caché.

**Comparar las tres políticas.** Usa el programa 3, que recorre dos veces
las mismas páginas con solo 7 marcos:
1. Pulsa **Load** en *Programa 3 · Fallos de página y caché (FIFO/LRU)*.
2. Elige la política en **Policy** y pulsa **RUN**.
3. Al llegar a `HLT`, lee los fallos (`F`) en el panel MMU y las
   expulsiones y los write-back en *Policy*.
4. Repite desde **Load** con las otras dos políticas. RESET no vale para
   comparar: conserva en el swap lo que escribió la ejecución anterior.

| Policy | Fallos | Expulsiones | Write-back |
|---|:---:|:---:|:---:|
| FIFO | 17 | 10 | 1 |
| LRU | 15 | 8 | 1 |
| Clock | 16 | 9 | 1 |

El README compara las tres políticas [fallo a fallo](../README.md#las-tres-políticas-sobre-la-misma-cadena),
con los bits `R` y `D` de cada marco y el write-back de la página 4.

---

## 9. Paneles de caché

![Paneles L1I, L1D y L2 tras el programa 6: sus líneas, los aciertos y fallos de cada nivel y, debajo, Cache path con el recorrido real de los últimos accesos](img/caches.png)

Tres tablas, **L1I** (búsquedas de instrucción), **L1D** (datos) y **L2**
(común, 4 líneas, LRU):

- Columnas: `V` (válida), `Tag`, `Line` (dirección de la línea), los
  **8 bytes** y, en L2, el orden **LRU** y el último uso.
- Encima de cada tabla, el último acceso: **`HIT`** en verde, **`MISS`** en
  rojo o `-` si ese nivel no intervino; los aciertos, los fallos y la tasa.
- Debajo, la nota del último acceso (`D 81h: L1D MISS, L2 HIT → L2`) y, bajo
  L2, el tráfico con la RAM (líneas leídas y bytes escritos).
- Con *Animar datos*, la línea que entra viaja de la RAM a L2 y de L2 a L1.

Las cachés son **write-through sin write-allocate** e **inclusivas**; el
marco de E/S (`E0h`–`FFh`) no pasa por ellas. LOAD y RESET las vacían.

---

## 10. Matriz de la RAM e inspector

La vista **Memoria** con el ejemplo 1 cargado, en los cuatro formatos de la
matriz:

| Hexadecimal | Binario |
|---|---|
| ![Matriz de la RAM en hexadecimal: el código en azul, los datos en verde y el borde del PC](img/memoria-hex.png) | ![La misma matriz en binario, con dos líneas por casilla](img/memoria-bin.png) |

| Decimal | Mnemónico |
|---|---|
| ![La misma matriz en decimal](img/memoria-dec.png) | ![La misma matriz en mnemónico: cada opcode con su instrucción](img/memoria-mnem.png) |

- **256 bytes** físicos: la fila es la decena hexadecimal (`00`…`F0`) y la
  columna la unidad (`0`–`F`); la celda de la fila `80`, columna `2`, es
  `82h`.
- **8 marcos de 32 B**, dos filas cada uno, con una línea gruesa entre
  marcos. A la derecha, `M0`…`M7` y la página que guarda cada marco (`P4`) o
  `-`. El **marco 7** (`E0h`–`FFh`, verde claro) es el de E/S: cola de
  teclado, búfer del LCD y reservado.
- **Código y datos:** cada byte se tiñe según su origen, que el cargador
  guarda en el swap: **azul** = opcode (el primer byte de cada instrucción,
  además en negrita), **azul claro** = operando, **verde** = dato (declarado
  con `DB`, o un byte distinto de `00h` escrito durante la ejecución, con
  `STORE` o a mano). Lo libre conserva el tinte de su marco, blanco o gris
  azulado, y el marco 7, su verde claro. Al traer o expulsar una página, el
  tinte sigue a la página que guarda el marco. La leyenda está bajo la
  matriz.
- **Colores encima del tinte:** borde azul grueso = celda a la que apunta el
  PC; amarillo = última celda leída; salmón = última escrita.
- **Inspector de celda** (debajo de la matriz): selecciona una celda y
  muestra su dirección física y la virtual que guarda, y el byte en
  hexadecimal, binario, decimal y como instrucción.
- **Formatos de toda la matriz:** los rótulos **Hexadecimal**, **Binario**,
  **Decimal** y **Mnemónico** del inspector son botones; el elegido queda
  oscuro. Binario y mnemónico van en **dos líneas** por casilla (por ejemplo
  `0001` sobre `0000`, o `STORE` sobre `AX`). LOAD y RESET vuelven a
  hexadecimal.
- **Editar en vivo:** escribe un byte en una celda: `3F` o `0x3F`
  (hexadecimal), `#63` (decimal) o `00111111b` (binario). Con la matriz en
  **binario** basta con hasta 8 cifras `0`/`1` sin la `b`; en **decimal**,
  un número 0–255 sin `#`. Cada edición queda en el Log (`EDIT`) e invalida
  la línea de caché de esa dirección.

> La edición cambia la **RAM física**: dura mientras esa página siga en su
> marco. La página no queda marcada como modificada, así que **RESET o una
> expulsión la descartan**. Para cambiar un dato de forma permanente,
> cámbialo en el editor (`DB`) y pulsa LOAD.

---

## 11. Teclado, cola y LCD

![Vista E/S tras el programa 2 con «HOLA CPU» en la cola: el teclado con la cola ya leída, el LCD mostrando HOLA CPU, la consola y el teclado en pantalla](img/vista-es.png)

**Teclado** (*Keyboard · 8-byte queue in RAM (E0h–E7h)*):

1. Escribe texto en la celda **Type:** y pulsa **Enter**. Cada carácter
   entra en la cola como su código ASCII y la celda se vacía.
2. La fila de la cola muestra los 8 bytes (`E0h`–`E7h`) con el carácter y su
   valor; **H** marca la cabeza (lo próximo que leerá `IN`) y **T** la cola
   (dónde entra la siguiente tecla). *In queue* dice cuántos hay.
3. Con la cola llena (8 de 8), la tecla siguiente **se rechaza a la vista**:
   `Queue full (8 of 8): key 'I' rejected`. Solo entran caracteres ASCII
   imprimibles.
4. Durante `IN` se enciende **En_KBD**: el teclado pone la cabeza de la cola
   en el bus de datos. Con la cola vacía, `IN` da `00h`.

**Teclado en pantalla** (*On-screen keyboard*, bajo el LCD y la consola):

- Un clic en una tecla mete su byte en la cola, igual que escribirla en
  *Type* (`A` = `41h`, `a` = `61h`, `0` = `30h`, **Space** = `20h`). La
  flecha del panel sube hasta la cola.
- **Caps** cambia entre mayúsculas (como viene el libro) y minúsculas.
- **Shift** vale para la tecla siguiente y se suelta solo: `1`–`0` dan
  `! " # $ % & / ( ) =`, `, . -` dan `; : _` y las letras salen en el otro
  caso. Púlsalo otra vez para anularlo.
- **Backspace** borra la última tecla que sigue en la cola (la que `IN` aún
  no leyó); con la cola vacía avisa `Nothing to delete: the queue is empty`.
- Los rótulos muestran lo que dará cada tecla; Caps y Shift se ven en verde
  mientras están activas. LOAD y RESET no las cambian.
- Con la cola llena, la tecla se rechaza igual: el mismo aviso, el destello y
  el pitido.
- No hay acentos, `ñ` ni otros signos (no son ASCII o no están en el
  teclado): para otros caracteres ASCII, usa la celda *Type* o la orden
  `TECLA` de la consola.

**LCD 8×1** (*LCD 8×1 · video buffer in RAM (E8h–EFh)*):

- La pantalla (*Screen*) muestra los 8 bytes del búfer `E8h`–`EFh`; el
  **cursor** marca la próxima posición. Tras `EFh` vuelve a `E8h`: diez
  caracteres `ABCDEFGHIJ` se ven `IJCDEFGH`.
- Durante `OUT`, el latch **Ld_LCD** se abre y el byte del bus va a la
  posición del cursor; el panel dice la última escritura.
- Escribir un byte en `E8h`–`EFh` de la matriz cambia la pantalla.

LOAD y RESET vacían la cola y el búfer y ponen el cursor en `E8h`.

---

## 12. Consola del sistema

![La consola tras las órdenes ESTADO, REG, MEM 80h 4 y PAGINAS: cada orden en verde y sus respuestas en cian](img/consola.png)

Junto al teclado y el LCD: fondo negro, **19 líneas** a la vista y un
historial de 400. Escribe la orden tras el `>` y pulsa **Enter** o
**Send**; la entrada se vacía para la siguiente. Colores: **verde** la orden
y lo que sale bien, **cian** la información, **ámbar** los avisos y **rojo**
los errores (una orden desconocida responde en rojo con la pista de
`AYUDA`).

Cada orden llama a la misma rutina que su botón o panel y dice qué hizo y
dónde mirarlo. Órdenes en español con alias en inglés:

<!-- CONSOLA:INICIO -->
| Orden | Alias | Argumentos | Qué hace |
|---|---|---|---|
| `AYUDA` | `HELP` |  | lista las órdenes |
| `LIMPIAR` | `CLEAR` |  | borra la consola |
| `ESTADO` | `STATUS` |  | estado de la CPU y del programa |
| `CATALOGO` | `CATALOG` |  | programas del disco: [n] y el elegido con * |
| `ABRIR` | `OPEN` | `n` | abre el programa n (o por nombre) en el editor |
| `VERIFICAR` | `VERIFY` |  | ensambla el editor sin cargarlo |
| `CARGAR` | `LOAD` |  | carga el programa elegido en las páginas virtuales |
| `PASO` | `STEP` | `[n]` | n micro-operaciones (STEP) |
| `INSTR` | `INSTR` |  | una instrucción completa (STEP INSTR) |
| `EJECUTAR` | `RUN` |  | el programa hasta HLT o PAUSE (RUN) |
| `PAUSA` | `PAUSE` |  | detiene un RUN en marcha |
| `RESET` | `RESET` |  | registros y PC a cero (RESET) |
| `REG` | `REGS` |  | registros y flags |
| `MEM` | `MEM` | `dir [n]` | n bytes desde la dirección virtual dir |
| `PAGINAS` | `PAGES` |  | páginas en RAM, marcos y contadores de la MMU |
| `CACHE` | `CACHE` |  | líneas y contadores de L1I, L1D y L2 |
| `TECLA` | `KEY` | `texto` | teclea el texto en la cola del teclado (8 B) |
<!-- CONSOLA:FIN -->

`TECLA abc` deja `61 62 63` en `E0h`–`E2h`; lo que no cabe en la cola, o no
es ASCII imprimible, aparece en rojo con el motivo. El LCD sigue siendo la
salida de los programas: la consola no la sustituye.

---

## 13. Mensajes de error

**Al ensamblar** (bajo el editor; la línea culpable se marca en rojo):

| Mensaje | Qué pasó |
|---|---|
| `Instrucción desconocida: XXX` | La mnemónica no existe (apartado 4). |
| `Combinación no soportada: MOV …` | Esa pareja de operandos no está en la ISA (por ejemplo `MOV CX, CX`). |
| `INC necesita un registro (AX, BX, CX o DX): …` | `INC`, `DEC` y `NOT` solo operan sobre un registro. |
| `Nombre reservado como etiqueta: DX` | Registros, mnemónicas y `KBD`/`LCD` no pueden ser etiquetas. |
| `Etiqueta inválida: …` | La etiqueta tiene caracteres no permitidos. |
| `Etiqueta repetida: …` | Dos líneas usan el mismo nombre (sin distinguir mayúsculas). |
| `Etiqueta no definida: …` | Se usa una etiqueta que no existe. |
| `No cabe en 8 bits (máximo 255)` · `Negativo fuera de rango (mínimo -128)` | El número no cabe en un byte. |
| `Valor inválido: …` | El número no se entiende (por ejemplo `12x`). |
| `Una dirección no puede ser negativa: -…` | Un `[dir]` o un `ORG` negativo. |
| `Dirección fuera del espacio virtual (máxima 1FFh)` | Un `[dir]` pasa de `1FFh`. |
| `Dirección de ORG inválida (000h-1FFh)` | El `ORG` sale del espacio virtual. |
| `Se sale del espacio virtual (más allá de 1FFh)` | Un `DB` termina después de `1FFh`. |
| `Solapamiento: la dirección XXXh ya está ocupada` | Dos bloques `ORG` se pisan. |
| `El código debe ir en 000h-0FFh (páginas 0-7); …` | Hay una instrucción después de un `ORG 100h` o mayor: allí solo caben datos. |
| `El destino de un salto debe estar en el código (000h-0FFh)` | Un salto apunta más allá de `0FFh`. |

**Al ejecutar** (barra de estado):

| Mensaje | Qué pasó |
|---|---|
| `Opcode inválido XXh en YYh. ¿Se está ejecutando un dato?` | El byte no es una instrucción de la ISA (FAULT `OPCODE`). |
| `FAULT en XXh: opcode YYh de E/S sin dispositivo (solo KBD y LCD tienen puerto).` | Un byte `B8h`–`BFh` (FAULT `PUERTO`). |
| `FAULT: el PC pasó de FFh a 00h sin un salto. ¿Falta un HLT al final del código?` | El código siguió más allá de `0FFh` (FAULT `PC`). |
| `FAULT en XXh: el PC busca un dato (DB) como instrucción. ¿Falta un HLT o un salto antes de los datos?` | El PC llegó a un `DB` (FAULT `DATO`). |
| `FAULT: acceso de memoria a XXh (VA YYYh), en el marco 7 de E/S.` | Guarda del marco 7 (FAULT `RESERVADA`). |
| `Colisión de buses en XXh: … La CPU se detiene.` | Se incumplió una regla de los buses (apartado 7; FAULT `BUS`). |
| `CPU detenida por un FAULT (…). RESET, LOAD o Power lo apagan.` | STEP o RUN con la CPU detenida por un fallo. |
| `RUN detenido tras N ciclos: ¿el programa tiene un bucle infinito?` | RUN pasó de 20 000 ciclos sin `HLT`. |
| `Valor inválido '…': escribe un byte en hexadecimal…` | Lo escrito en la matriz no es un byte válido; la celda vuelve a su valor. |

**Lámpara FAULT.** Cada fallo de ejecución detiene la CPU y enciende en rojo
la lámpara de la Unidad de Control, bajo el reloj (se ve en las vistas CPU y
Demo), con la causa y la dirección. Un recuadro rojo rodea la celda de la
matriz, si su página está en la RAM, y la hoja Log añade una fila `FAULT`,
en rojo, detrás de la micro-operación que lo vio. RESET, LOAD y Power la
apagan.

| Causa | Lámpara | Cuándo |
|---|---|---|
| `OPCODE` | `Invalid opcode XXh` · `at YYh` | `D1` decodifica un byte que no es una instrucción de la ISA. |
| `PUERTO` | `No I/O port: XXh` · `at YYh` | `D1` decodifica `B8h`–`BFh`: el nibble `B` es el grupo de E/S, pero solo `B0h`–`B7h` tienen puerto (`KBD` = 00h para `IN`, `LCD` = 01h para `OUT`). |
| `PC` | `PC ran past FFh` · `FFh → 00h` | El PC de 8 bits pasó de `FFh` a `00h` al incrementarse y ningún salto lo cargó. La búsqueda siguiente (`F1`, o `D2` si en `FFh` había una instrucción de 2 bytes) no sale al bus. |
| `DATO` | `Fetched data` · `at XXh` | `F2` trae un byte que el cargador marcó como dato (`DB`, verde en la matriz). |
| `RESERVADA` | `Reserved area XXh` · `VA YYYh` | Un acceso de memoria (`E2` de `LOAD`, `S1` de `STORE`, también con `[BX]`) a una página que estuviera en el marco 7. `F0h`–`FFh` es la zona reservada, y `E0h`–`EFh`, la cola y el búfer del LCD, solo se usan con `IN` y `OUT`. La MMU nunca asigna el marco 7, así que un programa no llega aquí: es una guarda, que la sección 54 de `Verificar.ps1` prueba forzando la tabla. |
| `BUS` | `Bus collision` · `at XXh` | Se incumple una regla de los buses (apartado 7). |

Ningún programa del catálogo ni ejemplo del editor que termina en `HLT`
enciende la lámpara (sección 54).

Ejemplo: `MOV AX, 1` seguido de un `DB 7`, sin `HLT`. El PC llega al dato y
`F2` lo trae:

![Vista CPU tras el FAULT DATO: la lámpara roja con «Fetched data at 02h», la narración y la fila FAULT arriba del log](img/fault-lampara.png)

![La matriz de la RAM con la celda 02h rodeada en rojo: el dato que el PC intentó ejecutar](img/fault-celda.png)

---

## 14. Recetas rápidas

**Probar una operación suelta**

```asm
        MOV AX, 200
        ADD AX, 60      ; 260 no cabe: CF = 1 y AX queda en 04h
        HLT
```

**Repetir algo N veces**

```asm
        MOV BX, 5
bucle:  DEC BX
        JNZ bucle       ; repite mientras BX no sea 0
        HLT
```

**Decidir entre dos caminos**

```asm
        LOAD AX, [NUM1]
        CMP AX, 10
        JC menor        ; CF = 1 si AX < 10
        MOV BX, 1
        JMP fin
menor:  MOV BX, 0
fin:    HLT

        ORG 80h
NUM1:   DB 7
```

**Esperar una tecla y mostrarla**

```asm
espera: IN AX, [KBD]
        CMP AX, 0
        JZ espera       ; cola vacía: vuelve a leer
        OUT [LCD], AX
        HLT
```

**Comparar FIFO y LRU:** carga el programa 3, elige **FIFO** en *Policy*,
RUN y anota los contadores; vuelve a pulsar **Load** (no RESET), elige
**LRU** y repite. Compara con la tabla del apartado 6.

**Ver un fallo de página paso a paso:** LOAD, marca *Animar datos* y pulsa
**STEP** dos veces: la búsqueda `F2` falla en la página 0, que entra en el
marco 0.

---

## 15. Guion para la demostración

1. **Antes:** desbloquea el archivo, ábrelo, habilita el contenido y
   maximiza Excel. Pulsa **Todo** para orientar al público.
2. **Ciclo de instrucción:** carga el ejemplo 2, pulsa la vista **Demo** y
   avanza con **STEP** un par de instrucciones: reloj, fase, micro-palabra y
   log en el mismo micropaso. Después pulsa **Vista CPU** para enseñar los
   registros, los buses y los tri-estado.
3. **Memoria virtual:** carga el programa 3 con *Animar datos* y enseña el
   primer fallo con STEP; después desmarca *Animar datos*, elige la
   política y pulsa RUN. Compara FIFO y LRU con la tabla del apartado 6.
4. **Cachés:** durante el programa 3, la vista con los paneles L1I, L1D y L2
   (HIT/MISS, tasas y viaje de las líneas).
5. **E/S:** carga el programa 2, teclea en *Type* (o pulsa las teclas del
   teclado en pantalla) y pulsa RUN; enseña la cola en `E0h`–`E7h` y el LCD.
   Prueba la novena tecla rechazada.
6. **Matriz:** vista **Memoria** y los cuatro formatos; edita un byte y
   ejecútalo.
7. **Consola:** `AYUDA`, `PAGINAS`, `CACHE` y `TECLA` como resumen.

RUN sin animación es lo más rápido; las cuentas de tiempo del apartado 5
ayudan a no esperar con el público delante.
