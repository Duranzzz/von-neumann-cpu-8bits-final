# Simulador de CPU de 8 bits y Memoria Principal

Simulador interactivo y visual, en **Excel + VBA**, del ciclo completo de
instrucción de una CPU de arquitectura Von Neumann con un conjunto de
instrucciones tipo x86 simplificado y una memoria de 256 bytes.

Proyecto del **Segundo Parcial de Arquitectura de Computadoras (SIS-131)**,
Universidad Católica Boliviana «San Pablo». Parte del simulador construido
en el Primer Parcial y lo amplía con buses del sistema (buffers tri-estado y
micro-palabra de control), caché L1/L2, memoria virtual paginada y
periféricos de E/S (teclado y pantalla LCD 8×1).

> **Estado:** base heredada del Primer Parcial. Esta documentación describe
> el simulador tal como está hoy y crecerá con cada módulo nuevo.

![Simulador en plena ejecución de ADD AX, BX](imgs/09-SimuladorEjecucion.png)

El diagrama reproduce la lámina de clase (Control Unit, Arithmetic Logic
Unit y Main Memory, con los nombres técnicos en inglés) y le añade lo que
pedía el Primer Parcial:
registros `PC, IR, MAR, MDR, AX, BX`, flags `ZF, CF, SF` (más `OF`), un bus
interno de datos, un editor de ensamblador y la memoria completa como
matriz 16 × 16.

| Documento | Qué contiene |
|---|---|
| [Manual de uso](docs/MANUAL.md) | Dónde se escribe el código, botones, colores del editor, errores y recetas rápidas |
| [Tablero Kanban](https://github.com/users/Duranzzz/projects/7) | Las tareas del Segundo Parcial ([sección 11](#11-gestión-del-proyecto)) |

---

## Contenido

1. [Manual de usuario](#1-manual-de-usuario)
2. [Arquitectura](#2-arquitectura)
3. [Ciclo de instrucción](#3-ciclo-de-instrucción)
4. [Memoria](#4-memoria)
5. [Conjunto de instrucciones (ISA)](#5-conjunto-de-instrucciones-isa)
6. [Ensamblador](#6-ensamblador)
7. [Programa demostrativo y traza](#7-programa-demostrativo-y-traza)
8. [Estructura del repositorio](#8-estructura-del-repositorio)
9. [Construir y probar](#9-construir-y-probar)
10. [Decisiones de diseño](#10-decisiones-de-diseño)
11. [Gestión del proyecto](#11-gestión-del-proyecto)
12. [Identidad del equipo](#12-identidad-del-equipo)

---

## 1. Manual de usuario

1. Abre **`SimuladorCPU8bits.xlsm`** y pulsa **Habilitar contenido** en la
   barra amarilla. Sin macros la hoja se ve pero no se mueve.
   Si lo descargaste de GitHub, Excel bloquea las macros (barra roja *Riesgo
   de seguridad*): cierra el libro, clic derecho en el archivo →
   **Propiedades** → marca **Desbloquear** → **Aceptar**, y vuelve a abrirlo.
2. La hoja **Simulador** es un mapa plano del sistema: arriba a la
   izquierda están los mandos y, debajo, el **editor de ensamblador**.
   Elige un programa en *Ejemplo* (en el disco, junto al editor) y pulsa
   **Cargar**, o escribe el tuyo en la columna *Código*. Recorre el mapa
   desplazando y con el zoom, o con los botones **Todo**, **CPU**,
   **Memoria**, **Disco** y **E/S**; si marcas **Seguir la acción**, la
   vista va sola a la ruta que se ilumina.
3. Pulsa **LOAD**: el programa se ensambla y se carga en memoria. Las
   columnas *Dir* y *Bytes* muestran dónde quedó cada línea y su código
   máquina; si hay un error, la línea se marca en rojo y el mensaje aparece
   debajo del editor.
4. Ejecuta:

| Botón | Qué hace |
|---|---|
| **STEP** | Una micro-operación (un ciclo de reloj). |
| **STEP INSTR** | Termina la instrucción en curso. |
| **RUN ▶** | Ejecución continua hasta `HLT`. |
| **PAUSE ‖** | Detiene RUN al acabar la micro-operación en curso. |
| **↺ RESET** | Registros y PC a cero. La memoria se conserva (LOAD la recarga). |

5. **Velocidad**: el deslizador va de 1 (lento) a 10 (máximo). El dato viaja
   por los buses a velocidad constante. Desmarcando **Animar datos**, RUN se
   limita a iluminar buses y registros y va mucho más rápido.
6. Mientras corre:
   - la **línea amarilla del editor** es la instrucción en ejecución;
   - el **indicador de fases** y la lista **Microprogram** marcan la
     micro-operación actual;
   - los buses tienen el color de su tipo (**azul** direcciones, **verde**
     datos, **morado** control); el **bus activo** se ilumina en naranja por
     encima de los demás y un rótulo ámbar lleva el valor de un registro a
     otro;
   - cuando trabaja la ALU se ven las tres señales que le manda el
     Sequencer: los selectores **Op 1** y **Op 2** muestran qué operandos
     entran (TMP1 o PC; TMP2 o la constante 1) y el chip **Operation**, qué
     operación hace (`ADD`, `SUB`, `INC`…);
   - en la **matriz de memoria**, el borde azul es el PC, el amarillo la
     última celda leída y el salmón la última escrita;
   - el panel **Primitivas de memoria** muestra la última llamada
     `Read(address)` o `Write(address, value)`;
   - el **log** (arriba a la derecha, junto a la CPU, y completo en la hoja
     `Log`) lista cada
     micro-operación con el estado de los registros.
7. **Inspector**: selecciona cualquier celda de la matriz para ver su valor
   en hexadecimal, binario, decimal (con y sin signo) y como instrucción.
8. **Editar memoria en vivo**: escribe un byte en una celda de la matriz
   (`3F`, `#63` en decimal o `00111111b`). Sirve para cambiar un dato o una
   instrucción sin reensamblar.
9. **Cerrar**: el libro no pregunta si guardar y siempre abre en el estado
   inicial (registros a cero, log vacío y el programa del editor ensamblado).
   Para conservar un programa propio, guárdalo con **Ctrl+S** antes de
   cerrar.

---

## 2. Arquitectura

```mermaid
flowchart LR
    subgraph UC["Control Unit"]
        CLK["Clock"] --> SEC["Sequencer"]
        IR["IR"] --> DEC["Decoder"] --> SEC
        PC["PC"]
    end
    subgraph UAL["Arithmetic Logic Unit"]
        REN1["TMP1"] --> OP1[/"Operand 1"\]
        REN2["TMP2"] --> OP2[/"Operand 2"\]
        UNO["1"] --> OP2
        OP1 --> ALU{{"ALU"}}
        OP2 --> ALU
        ALU --> FLG["Flags: ZF CF SF OF"]
        AX["AX · Accumulator"]
        BX["BX"]
        CX["CX · Counter"]
        DX["DX · Data"]
    end
    subgraph MEM["Main Memory · 256 × 8 bits"]
        MAR["MAR"] --> SELR["Selector"] --> RAM[("RAM 00h–FFh")]
        RAM --> MDR["MDR"]
        MDR --> RAM
    end
    BUS(("Internal<br/>data bus"))
    PC -- "address bus" --> MAR
    IR -- "address bus" --> MAR
    PC <--> BUS
    IR <--> BUS
    AX <--> BUS
    BX <--> BUS
    CX <--> BUS
    DX <--> BUS
    MDR <--> BUS
    ALU --> BUS
    BUS --> REN1
    BUS --> REN2
    PC --> OP1
    SEC -. "Operation" .-> ALU
    FLG -. "jump condition" .-> SEC
```

| Lámina | Simulador | Función |
|---|---|---|
| C.P. | **PC** | Dirección de la siguiente instrucción (8 bits). |
| R.I. | **IR** | Opcode + operando de la instrucción en curso. |
| RDM | **MAR** | Dirección de la celda que se lee o escribe. |
| RIM | **MDR** | Dato leído de la RAM o por escribir en ella. |
| Acumulador | **AX** (Accumulator) | Registro de propósito general (8 bits). |
| — | **BX** | Registro de propósito general (8 bits). |
| — | **CX** (Counter) | Registro de propósito general (8 bits); en x86, el contador de los bucles. |
| — | **DX** (Data) | Registro de propósito general (8 bits); en x86, el de datos y E/S. |
| REN1, REN2 | **TMP1, TMP2** | Registros temporales de entrada de la ALU. |
| C.OP. | **ALU** + **Operation** | El circuito que opera; el Sequencer le dice qué hacer (`ADD`, `SUB`, `INC`, `DEC`, `AND`, `OR`, `XOR`, `NOT`). |
| — | **Op 1, Op 2** | Selectores de operando: Op 1 elige TMP1 o el PC; Op 2, TMP2 o la constante 1. |
| R. Estado | **Flags** (Status Register) | `ZF`, `CF`, `SF` y `OF`, actualizados por la ALU. |
| Decodificador, Secuenciador | **Decoder, Sequencer** | Forman la Control Unit: interpretan el opcode y emiten las control signals. |

**Flags** (semántica x86):

| Flag | Se activa cuando | Ejemplo |
|---|---|---|
| `ZF` cero | el resultado es 0 | `42 − 42 = 0` |
| `CF` acarreo | hay acarreo o préstamo sin signo | `200 + 60 = 260` → resultado `04h`, CF = 1 |
| `SF` signo | el bit 7 del resultado es 1 (negativo en complemento a 2) | `5 − 7 = FEh` |
| `OF` desbordamiento | el resultado con signo sale de −128..127 | `100 + 30 = 130` → se lee como −126 |

`INC` y `DEC` no tocan `CF`; `AND`, `OR` y `XOR` ponen `CF = OF = 0`; `NOT`,
`MOV`, `LOAD`, `STORE`, `IN` y `OUT` no alteran ningún flag.

**Bus interno y bus externo (#12).** El bus interno une la ALU con AX, BX,
CX, DX, PC, IR, MAR y MDR dentro de la CPU, y sus rutas se encienden en
naranja. El bus externo ocupa la franja central del mapa y une la CPU con la
MMU, las cachés, la RAM y la E/S:

| Bus | Carril | Sentido | Etiqueta |
|---|---|---|---|
| Dirección virtual | `BUSX_VA` | MAR → MMU (9 bits) | `VA 080h` |
| Direcciones | `BUSX_DIR` | sale de la CPU (dirección física) | `PA 80h`, o `Port 00h` con `IO_R`/`IO_W` |
| Datos | `BUSX_DATR`, `BUSX_DATW` | bidireccional: lectura hacia la CPU, escritura desde ella | `Read 07h`, `Write 0Fh` |
| Control | `BUSX_CTL` | `MEM_R`, `MEM_W`, `IO_R`, `IO_W` y `CLK` | `MEM_R=1  MEM_W=0  IO_R=0  IO_W=0` |

La etiqueta de cada bus, al final de su carril, muestra el valor en cada
micro-operación: en azul marino si el bus está en uso y en gris en reposo.
El carril es discontinuo cuando está libre y continuo cuando está en uso.
`CLK` es el pulso de cada ciclo; su cuenta está en el reloj (`T n`).

Solo `MEMREAD` (F2, D3 y el E2 de `LOAD`) y `MEMWRITE` (el S1 de `STORE`)
abren un ciclo de bus. Las demás micro-operaciones (la ALU, los `XFER` entre
registros, `DECODE`) dejan libre todo el bus externo. `ModBus` ofrece
`BusCiclo`, `BusDato`, `BusLinea` y `BusEstado` para los buffers tri-estado
(#13), la micro-palabra (#14) e `IN`/`OUT` (#27).

**Buffers tri-estado (#13).** Cada componente enganchado a un bus tiene un
indicador pequeño junto a su conexión. Muestra el valor en naranja si su
buffer está habilitado (*Enable* = 1: pone el dato en el bus), `Ld` en
verde si carga lo que lleva el bus (*Load* = 1; su salida sigue en alta
impedancia) y `Z` en gris si está desconectado.

| Bus | Emisores | Receptores |
|---|---|---|
| Interno de datos | PC, IR, AX, BX, CX, DX, ALU y MDR | PC, IR, AX, BX, CX, DX, MDR, TMP1 y TMP2 |
| Camino de direcciones | PC o IR | MAR |
| Dirección virtual | MAR | MMU |
| Direcciones | MMU (en `IN`/`OUT`, el MAR con el puerto) | caché y RAM |
| Datos | en lectura, quien atiende el acceso: la caché (`L1I`, `L1D` o `L2`), la RAM o el teclado; en escritura, el MDR | en lectura, el MDR; en escritura, la RAM, la caché si tiene la línea, o el LCD |
| Control | Control Unit | — |

Un bus activo tiene exactamente un emisor; uno en reposo, ninguno, y todos
sus componentes en `Z`. Una búsqueda no siempre lee la RAM: si la línea ya
está en L1I, el dato lo pone la caché. Si dos componentes emitieran a la vez,
sus indicadores se verían en rojo (la regla la hará cumplir #15).
`ModBus` ofrece a #14 y #15 `TriEmisor`, `TriCarga`, `TriEstado`,
`TriComp`, `TriEmisores` y `TriColisiones`.

---

## 3. Ciclo de instrucción

Cada instrucción se descompone en micro-operaciones, una por ciclo de reloj,
agrupadas en las cuatro fases del parcial. La Control Unit escribe el
**microprograma** de la instrucción en curso y lo ejecuta fila a fila.

| Fase | Micro-operaciones |
|---|---|
| **FETCH** | `F1 MAR ← PC` · `F2 MDR ← M[MAR]` · `F3 IR ← MDR` · el PC se incrementa **en la ALU**: `F4 ALU INC` con Operand 1 = PC y Operand 2 = 1 (sin flags) · `F5 PC ← ALU` |
| **DECODE** | `D1` el Decoder interpreta el opcode, identifica el modo y avisa al Sequencer. Si la instrucción ocupa 2 bytes, prepara el operando: `D2 MAR ← PC` · `D3 MDR ← M[MAR]` · `D4 IR.op ← MDR` · `D5`–`D6` PC + 1 en la ALU |
| **EXECUTE** | La ALU opera y actualiza los flags (`TMP1 ← reg`, `TMP2 ← operando`, `ALU` con su Operation; `INC` y `DEC` toman el 1 por el selector Op 2), se accede a memoria (`MAR ← IR.op`, `MDR ← M[MAR]`) o se evalúa el salto (`Sequencer consulta ZF`, `PC ← IR.op`). |
| **STORE** | Write-back: `reg ← ALU`, `reg ← MDR` o `M[MAR] ← MDR`. |

Ejemplo, `ADD AX, 05h` (2 bytes): F1–F5, D1–D6, `E1 TMP1 ← AX`,
`E2 TMP2 ← IR.op`, `E3 ALU ADD` (Op 1 = TMP1, Op 2 = TMP2), `S1 AX ← ALU`:
15 ciclos.

Como en la lámina de clase («el CP se autoincrementa en 1 utilizando la
UAL»), no hay un incrementador aparte. El Sequencer maneja la ALU con tres
señales: **Operand 1** (el selector elige TMP1 o el PC), **Operand 2** (TMP2
o la constante 1) y **Operation** (la operación). Para el PC + 1 pone
Operand 1 = PC, Operand 2 = 1 y Operation = `INC`, y en el ciclo siguiente
el resultado vuelve al PC. En esa operación el Sequencer **no habilita la
carga del registro de estado**: si el incremento cambiara ZF, un `CMP`
seguido de `JZ` perdería su resultado al buscar el `JZ`.

### Micro-palabra (#14)

En cada pulso de reloj el Sequencer emite la **micro-palabra** (*control
word*): un vector **horizontal** de 32 señales, una por bit, que habilitan
los caminos de esa micro-operación. `ModControl` la deriva de la acción de
la micro-operación y la pinta en el panel *Control word*, bajo el Sequencer:
naranja las `En` (el componente pone su dato), verde las `Ld` (lo carga),
morado las líneas de memoria y E/S, y azul la ALU. La hoja Log la guarda en
cada fila: en hex (columna T), en binario (U) y en vertical (V).

| Acción de la micro-operación | Señales activas |
|---|---|
| `XFER src dst` | `En_src` + `Ld_dst`; el operando, la dirección (A8, IR.op) y el puerto salen con `En_IR` |
| `MEMREAD` | `MEM_R` + `Ld_MDR` |
| `MEMWRITE` | `MEM_W` + `En_MDR` |
| `IOREAD` (`IN`) | `IO_R` + `En_KBD` + `Ld_MDR` |
| `IOWRITE` (`OUT`) | `IO_W` + `En_MDR` + `Ld_LCD` |
| `ALU op` | `Ld_ALU`, `ALU_OP`, `SEL_A`, `SEL_B` y `Ld_FLG`. PC + 1: `SEL_A` = `SEL_B` = 1 e `INC`, sin flags; `NOT`, sin flags; `CMP` = `SUB` |
| `JMPIF` | `En_IR` + `Ld_PC` si se cumple la condición; ninguna si no |
| `DECODE`, `CHK`, `HALT`, `NOTA` | Ninguna: las resuelve el propio Sequencer |

**Especificación**, del bit 31 al 0; todas las señales son activas en alto:

| Bit | Señal | Significado | Nivel activo |
|---:|---|---|---|
| 31 | `En_PC` | Pone su valor: al MAR por el camino de direcciones o al bus interno | 1 (alto) |
| 30 | `Ld_PC` | Carga el dato del bus interno | 1 (alto) |
| 29 | `Ld_MAR` | Carga la dirección (camino de direcciones o bus interno) | 1 (alto) |
| 28 | `MEM_R` | Línea de lectura de memoria del bus de control | 1 (alto) |
| 27 | `MEM_W` | Línea de escritura de memoria | 1 (alto) |
| 26 | `Ld_MDR` | Carga el dato: del bus interno o del bus de datos | 1 (alto) |
| 25 | `En_MDR` | Pone su dato: en el bus interno o en el bus de datos | 1 (alto) |
| 24 | `Ld_IR` | Carga el opcode | 1 (alto) |
| 23 | `Ld_IRop` | Carga el byte de operando | 1 (alto) |
| 22 | `En_IR` | Pone el operando, la dirección (A8, IR.op) o el puerto | 1 (alto) |
| 21 | `Ld_TMP1` | Carga el Operand 1 de la ALU | 1 (alto) |
| 20 | `Ld_TMP2` | Carga el Operand 2 de la ALU | 1 (alto) |
| 19 | `SEL_A` | Selector del Operand 1: 0 = TMP1, 1 = PC | 1 (alto) |
| 18 | `SEL_B` | Selector del Operand 2: 0 = TMP2, 1 = constante 1 | 1 (alto) |
| 17 | `ALU_OP2` | Operación de la ALU, bit 2 (ver la tabla) | 1 (alto) |
| 16 | `ALU_OP1` | Operación de la ALU, bit 1 | 1 (alto) |
| 15 | `ALU_OP0` | Operación de la ALU, bit 0 | 1 (alto) |
| 14 | `Ld_ALU` | La ALU calcula y retiene el resultado | 1 (alto) |
| 13 | `Ld_FLG` | El registro de estado carga los flags | 1 (alto) |
| 12 | `En_ALU` | La ALU pone el resultado en el bus interno | 1 (alto) |
| 11 | `Ld_AX` | AX carga | 1 (alto) |
| 10 | `En_AX` | AX pone su valor | 1 (alto) |
| 9 | `Ld_BX` | BX carga | 1 (alto) |
| 8 | `En_BX` | BX pone su valor | 1 (alto) |
| 7 | `Ld_CX` | CX carga | 1 (alto) |
| 6 | `En_CX` | CX pone su valor | 1 (alto) |
| 5 | `Ld_DX` | DX carga | 1 (alto) |
| 4 | `En_DX` | DX pone su valor | 1 (alto) |
| 3 | `IO_R` | Línea de lectura de E/S | 1 (alto) |
| 2 | `IO_W` | Línea de escritura de E/S | 1 (alto) |
| 1 | `En_KBD` | El teclado pone la cabeza de su cola en el bus de datos | 1 (alto) |
| 0 | `Ld_LCD` | El latch del LCD carga el dato del bus de datos | 1 (alto) |

`ALU_OP` (bits 17–15): `000` ADD · `001` SUB · `010` INC · `011` DEC ·
`100` AND · `101` OR · `110` XOR · `111` NOT.

**Palabra vertical** (lámina 17): los mismos pulsos en 16 bits, con los
campos `EMISOR` (4), `DESTINO` (4), `ALU` (4) y `MEM_R MEM_W IO_R IO_W`.
Cada micro-operación tiene como mucho un emisor y un destino, así que
basta con sus códigos:

| Campo | Códigos |
|---|---|
| EMISOR | 0 ninguno · 1 PC · 2 IR · 3 MDR · 4 ALU · 5 AX · 6 BX · 7 CX · 8 DX · 9 KBD |
| DESTINO | 0 ninguno · 1 MAR · 2 MDR · 3 IR · 4 IR.op · 5 PC · 6 TMP1 · 7 TMP2 · 8 AX · 9 BX · 10 CX · 11 DX · 12 LCD |
| ALU | 0 ninguna · 1 ADD · 2 SUB · 3 INC · 4 DEC · 5 AND · 6 OR · 7 XOR · 8 NOT · 9 PC + 1 |

Al decodificarla sale exactamente el vector horizontal. La sección 22 de
`Verificar.ps1` lo comprueba en cada micro-operación del ejemplo 1, y también
que los buffers tri-estado (#13) muestren los mismos emisores, destinos y
línea de control.

| Micro | Operación | Horizontal | Vertical | Señales |
|---|---|---|---|---|
| F1 | `MAR ← PC` | `0xA0000000` | `0x1100` | `En_PC`, `Ld_MAR` |
| F2 | `MDR ← M[MAR]` | `0x14000000` | `0x0208` | `MEM_R`, `Ld_MDR` |
| F3 | `IR ← MDR` | `0x03000000` | `0x3300` | `En_MDR`, `Ld_IR` |
| F4 | `ALU INC` (PC + 1) | `0x000D4000` | `0x0090` | `SEL_A`, `SEL_B`, `ALU_OP1`, `Ld_ALU` |
| F5 | `PC ← ALU` | `0x40001000` | `0x4500` | `Ld_PC`, `En_ALU` |

**Reglas de los buses (#15).** Después de emitir cada palabra, `ModControl`
comprueba las dos reglas de la lámina 17: cada bus (interno, camino de
direcciones, VA, PA, datos y control) tiene **como mucho un emisor**, según
los buffers tri-estado de #13, y **como mucho una** de las líneas `MEM_R`,
`MEM_W`, `IO_R` e `IO_W` está activa. Varios `Ld` a la vez son válidos (un
dato puede ir a varios registros). Si una se incumple, la CPU se detiene
como ante un opcode inválido, y la barra de estado, la narración y el panel
de la micro-palabra dicen qué señales chocan, por ejemplo
`bus INT: En_AX + En_BX` o `control: MEM_R + IO_R`. LOAD o RESET permiten
seguir. Ningún
microprograma de la ISA las incumple: la sección 27 de `Verificar.ps1` lo
comprueba con los ejemplos y con un programa de E/S, e inyecta pulsos
inválidos para ver que la CPU se detiene.

---

## 4. Memoria

- **RAM de 256 posiciones de 8 bits**, direcciones físicas `00h`–`FFh` (una
  dirección de 8 bits da 2⁸ = 256 celdas).
- **La CPU emite direcciones virtuales de 9 bits** (`000h`–`1FFh`): el MAR es
  de 9 bits, y `LOAD` y `STORE` llevan el bit A8 en su opcode. El código
  queda en `000h`–`0FFh`, porque el PC es de 8 bits. La MMU (#19) traduce
  cada acceso con la tabla de marcos (ver *Traducción*, más abajo). Cada
  dirección virtual tiene su propio byte en el swap, así que `0A0h` y `1A0h`
  son dos datos distintos.
- **Área de swap** (en el disco del mapa): guarda los 512 B del espacio
  virtual como 16 páginas de 32 B, dos filas de 16 bytes por página, y
  marca en qué marco de RAM está cada página. LOAD vacía el swap y RESET lo
  conserva (tabla de LOAD y RESET, más abajo). El cargador escribe el
  programa directamente en el swap (#21) y cada fallo de página trae una
  página del swap a un marco (#20).
- **Tabla de marcos** (zona de la MMU): una entrada por página, con
  VPN, P, PFN, D (modificada), R (referenciada), el orden de carga para
  FIFO y el último uso para LRU, en ciclos T. Se repinta en cuanto cambia y
  resalta la entrada en uso. P y PFN son la misma marca de residencia que
  usan el swap y la matriz. La MMU (#19) la actualiza en cada acceso y los
  fallos de página (#20) elegirán la víctima con ella.
- **8 marcos de 32 B** en la matriz, dos filas por marco y una línea entre
  marcos: `marco = PA \ 32` y `desplazamiento = PA mod 32`. Los marcos 0–6
  (`00h`–`DFh`) guardan páginas; al lado de cada uno se ve su página
  residente (`P9`) o `-`. El marco 7 (`E0h`–`FFh`) es el fijo de E/S, con su
  propio tinte: cola de teclado `E0h`–`E7h`, búfer del LCD `E8h`–`EFh` y
  `F0h`–`FFh` reservado. El inspector dice el marco y el desplazamiento de
  la celda elegida.
- Primitivas `MemRead(dir)` y `MemWrite(dir, valor)` en `ModMemoria` (las
  `Read(address)` / `Write(address, value)` del enunciado; `Write` es una
  palabra reservada de VBA). Cada llamada se ve en vivo en el panel
  **Primitivas de memoria** del diagrama —amarillo para `Read(11h) → 34h`,
  salmón para `Write(82h, 0Fh)`—, en la narración y en el log.
- Una celda vacía vale `00h`, que es el opcode de `HLT`: si un programa se
  sale de su código, la CPU se detiene en lugar de ejecutar basura.

![Matriz de memoria del Primer Parcial, todavía con segmentos de código y datos](imgs/10-MatrizMemoria.png)

![La instrucción STORE escribe en 82h y el panel muestra Write(82h, 00h)](imgs/13-PrimitivasMemoria.png)

### Mapa de memoria del Segundo Parcial

Lo anterior describe la memoria implementada hoy. El Segundo Parcial separa
la memoria que ve el programa (**virtual**, 512 B) de la RAM real
(**física**, 256 B), que la matriz muestra en 8 marcos de 32 B.

| Dirección | Bits | Campos |
|---|:---:|---|
| Virtual (VA) | 9 | `VPN` (bits 8–5, página 0–15) · `offset` (bits 4–0, 0–31) |
| Física (PA) | 8 | `PFN` (bits 7–5, marco 0–7) · `offset` (bits 4–0, 0–31) |

`VPN = VA \ 32` · `offset = VA mod 32` · `PA = PFN × 32 + offset`. El
desplazamiento pasa sin traducir: la MMU solo cambia el número de página por
el de marco (#19).

**Traducción (#19).** Cada acceso de la CPU (`F2`, `D3`, el `E2` de `LOAD` y
el `S1` de `STORE`) pasa por la MMU, que busca el marco en la tabla:
- **Panel MMU**, bajo la tabla de marcos: VA, VPN, offset, PFN y PA en
  hexadecimal y en binario, el cálculo `PA = PFN × 32 + offset` y la cuenta
  de accesos y de páginas ausentes. VPN y PFN se resaltan en ámbar, como la
  entrada en uso de la tabla; los dos offset, en azul, porque pasan sin
  traducir. Entre accesos el panel queda en gris con la última traducción.
- **Bits de la tabla:** cada acceso pone `R = 1` y el último uso (LRU) de su
  página; solo una escritura pone `D = 1`.
- **Consultas:** la matriz, el inspector, la ventana de memoria y el
  ensamblador piden la celda con `AccesoDireccionFisica`, que traduce igual
  pero no cuenta, no toca `R` ni `D` y no pinta el panel. Una página
  ausente no tiene celda: la ventana de memoria muestra su byte del swap.
- **Página ausente (P = 0):** provoca un fallo de página (ver *Fallos de
  página*, más abajo).

`ModVirtual` ofrece `MmuTraducir` (el acceso real), `MmuConsultar` (la
consulta), `MmuReposo`, `MmuReiniciar`, `MmuEstado` (`VA 13Ah VPN 9 off 26
PFN 2 PA 5Ah`) y `MmuContadores` (`T=6 F=2`: traducciones y páginas
ausentes).

**Espacio virtual** (16 páginas × 32 B, guardadas en el área de swap, #16):

| VA | Páginas | Uso |
|---|:---:|---|
| `000h`–`0FFh` | 0–7 | Código. El PC sigue siendo de 8 bits y los saltos tienen destinos de 8 bits. También admite datos. |
| `100h`–`1FFh` | 8–15 | Datos. Se alcanzan con el bit A8 que `LOAD` y `STORE` llevan en su opcode (ver *Diseño de la ISA del Segundo Parcial*). |

**RAM física** (8 marcos × 32 B):

| PA | Marco | Uso |
|---|:---:|---|
| `00h`–`DFh` | 0–6 | Paginables: alojan páginas virtuales bajo demanda. |
| `E0h`–`E7h` | 7 | Cola de teclado (8 B). |
| `E8h`–`EFh` | 7 | Búfer de video del LCD 8×1 (8 B). |
| `F0h`–`FFh` | 7 | Reservado. |

El **marco 7 está fijado**: ninguna página virtual se le asigna y nunca se
reemplaza. La paginación dispone de 7 marcos (224 B) para 16 páginas
(512 B). Los punteros de cabeza y cola del teclado y el cursor del LCD son
registros de cada dispositivo, no bytes de RAM.

**Acceso a la E/S.** El CPU llega a los búferes solo con `IN` y `OUT`, nunca
con `LOAD` o `STORE`. Durante esos ciclos, el bus de direcciones lleva el
número de puerto (`KBD` = `00h`, `LCD` = `01h`) y el bus de control activa
`IO_R` o `IO_W` en lugar de `MEM_R` o `MEM_W`, como en la lámina 17. Los
bytes viven en RAM (marco 7), así que se ven en la matriz de memoria. El
marco 7 no pasa por la caché.

**`IN` y `OUT` (#27).** Ocupan 1 byte, porque el puerto va implícito en el
opcode, y siguen a `F1`–`F5` y `D1` con tres micro-operaciones:

| Instrucción | `E1` | `E2` | `S1` |
|---|---|---|---|
| `IN reg, [KBD]` | `MAR ← puerto KBD (00h)` | `MDR ← KBD`: ciclo `IO_R`; el teclado pone la cabeza de su cola en el bus de datos (`En_KBD` = 1) | `reg ← MDR` |
| `OUT [LCD], reg` | `MAR ← puerto LCD (01h)` | `MDR ← reg` | `LCD ← MDR`: ciclo `IO_W`; el latch del LCD toma el dato (`Ld_LCD` = 1) |

- **Señales:** `En_KBD` y `Ld_LCD` vuelven a 0 al empezar la micro-operación
  siguiente. Para la micro-palabra (#14), `IOREAD` = `IO_R` + `En_KBD` +
  `Ld_MDR` e `IOWRITE` = `IO_W` + `En_MDR` + `Ld_LCD`.
- **Flags:** ninguna de las dos los toca.
- **Interfaz de memoria:** no la usan; los contadores de accesos solo ven su
  búsqueda.
- **Cola vacía:** `IN` devuelve `00h`, así que un programa espera una tecla
  con un bucle de sondeo:

```asm
espera: IN AX, [KBD]
        CMP AX, 0
        JZ espera       ; cola vacía: vuelve a leer
```

**Teclado (#25).** El panel *Keyboard* de la zona de E/S tiene una celda
para escribir: al pulsar Enter, cada carácter entra en la cola circular de
`E0h`–`E7h` como su código ASCII, como en el búfer de teclado de la BIOS.
- **Punteros:** la cabeza (*H*) señala el byte más antiguo, el próximo que
  leerá `IN`, y la cola (*T*), dónde entra la próxima tecla. Ambos dan la
  vuelta al llegar a `E7h`.
- **Registros:** los punteros y la cuenta son registros del dispositivo, en
  la hoja oculta `_ES`, no bytes de RAM.
- **Panel:** marca en verde los bytes que esperan en la cola. Los que ya
  salieron siguen en la RAM, en gris.
- **Rechazo:** solo entran los caracteres ASCII imprimibles (`20h`–`7Eh`).
  Una tecla que no lo es, o que llega con la cola llena (8 de 8), se rechaza
  con un destello, un pitido y el motivo en el panel.
- **Buffer tri-estado:** el panel muestra `En_KBD`. Está a 0 (alta
  impedancia, `Z`) salvo cuando `IN` (#27) pone la cabeza en el bus de
  datos.
- **LOAD y RESET:** vacían la cola y ponen `E0h`–`E7h` a `00h`.

`ModES` ofrece a `IN` (#27) y a la consola (#44) `TecladoEncolar`,
`TecladoEscribir`, `TecladoDesencolar` (`00h` con la cola vacía),
`TecladoCuenta`, `TecladoCabeza`, `TecladoCola`, `TecladoEstado`,
`TecladoEnKbd` y `TecladoVaciar`.

**LCD 8×1 (#26).** El panel *LCD*, bajo el teclado, es una pantalla de una
línea y 8 caracteres que muestra el búfer de video `E8h`–`EFh`, como la
memoria de datos de un HD44780.
- **Cursor:** cada byte que toma el latch queda en la posición del cursor,
  y el cursor avanza; tras `EFh` vuelve a `E8h`. Diez caracteres dejan en
  pantalla los dos últimos sobre los dos primeros: `ABCDEFGHIJ` se ve
  `IJCDEFGH`. El panel marca el cursor con `▲` bajo su posición.
- **Latch `Ld_LCD`:** está a 0 salvo cuando `OUT` (#27) carga el dato del
  bus. Con 0, la pantalla conserva lo que tiene aunque el bus lleve otros
  datos.
- **Pantalla:** un byte ASCII imprimible se ve como su carácter; `00h`, como
  una posición vacía, y cualquier otro, como un bloque `▒`. Escribir el
  búfer en la matriz de memoria también cambia la pantalla.
- **Registros:** el cursor y `Ld_LCD` son registros del dispositivo, en la
  hoja `_ES`, junto a los del teclado.
- **LOAD y RESET:** ponen `E8h`–`EFh` a `00h` y el cursor en `E8h`.

`ModES` ofrece a `OUT` (#27) y a la consola (#44) `LcdEscribir` (el latch
toma un byte), `LcdEscribirTexto`, `LcdLd`, `LcdTexto`, `LcdLeer`,
`LcdCursor`, `LcdEstado` (`C=2 Ld=0 | 49 4A … | IJCDEFGH`), `LcdVaciar` y
`LcdPintar`.

**Asignación de marcos.** Una página que falla ocupa el marco libre de
número más bajo. Si no queda ninguno, se elige una víctima con la política
seleccionada: FIFO (por defecto) o LRU (#20).

**Fallos de página (#20).** Un acceso a una página con P = 0 detiene la
micro-operación mientras la MMU la trae del swap; después el acceso sigue
donde estaba, así que la instrucción termina con normalidad:
1. El panel MMU marca el fallo en rojo y la narración lo explica.
2. La página ocupa el marco libre de número más bajo (0–6). Si no queda
   ninguno, sale la víctima que elige la política del panel (*Policy*):
   FIFO, la que entró antes, o LRU, la usada hace más tiempo. El marco 7 de
   E/S nunca se usa.
3. Si la víctima tiene D = 1, sus 32 bytes vuelven antes al swap
   (*write-back*); con D = 0 basta con olvidarla.
4. Los 32 bytes de la página pasan del swap al marco.
5. La tabla marca la página (P = 1) y la caché invalida las líneas del marco
   (`AccesoMarcoReemplazado`).

Con *Animar datos* cada paso se ve por separado: la página en el swap, el
marco en la matriz y la narración. El panel cuenta las expulsiones y los
write-back, y el de la MMU, los fallos. RESET devuelve al swap las páginas
con D = 1 antes de vaciar la tabla.

**Cargador virtual (#21).** LOAD escribe cada byte ensamblado en su
dirección virtual del swap, con su origen: la fila del editor y el tipo
(inicio de instrucción, operando o dato, `SwapMarcarOrigen`). La RAM queda
a `00h` y todas las páginas con P = 0, así que la primera búsqueda falla en
la página 0 y la trae a un marco. La matriz y el inspector toman el tipo de
cada celda de la página que guarda su marco (`MemTipo`), y el editor
resalta la línea por la dirección virtual del PC. Las pruebas que necesitan
otro contenido escriben el swap con `SwapEscribir` antes de provocar los
fallos.

`ModVirtual` ofrece además `MmuPolitica`, `MmuFijarPolitica`,
`MmuPaginacion` (`F=3 E=1 W=1`: fallos, expulsiones y write-back) y
`MmuLeerVirtual` (el byte de una dirección virtual, en su marco o en el
swap).

**LOAD y RESET**

| Acción | CPU | Swap | Tabla y marcos 0–6 | Cachés y contadores | Teclado y LCD |
|---|---|---|---|---|---|
| **LOAD** | Registros y PC a 0 | Se vacía y recibe el programa ensamblado | Todas las páginas con P = 0, D = 0, R = 0; marcos a `00h` | Inválidas y a 0 | Vacíos |
| **RESET** | Registros y PC a 0 | Se conserva; antes recibe las páginas residentes con D = 1 | Todas las páginas con P = 0, D = 0, R = 0; marcos a `00h` | Inválidas y a 0 | Vacíos |

Tras LOAD o RESET la ejecución arranca en frío: la tabla de páginas y las
cachés empiezan vacías. Como en el Primer Parcial, RESET conserva los datos
del programa, ahora en el swap, incluidos los que modificó la ejecución
anterior. Por eso **RESET no garantiza repetir los mismos conteos** de Page
Fault y de aciertos de caché: solo se repiten si los datos iniciales y las
entradas (por ejemplo, las teclas) son los mismos. Para repetir una ejecución
exactamente, se usa LOAD.

**Ejemplos de traducción**

| VA | VPN | offset |
|---|:---:|:---:|
| `000h` | 0 | 0 |
| `01Fh` | 0 | 31 |
| `020h` | 1 | 0 |
| `13Ah` | 9 | 26 |
| `1FFh` | 15 | 31 |

| PFN | offset | PA |
|:---:|:---:|---|
| 2 | 5 | `45h` |
| 6 | 31 | `DFh` |

**Cachés.** Entre la MMU y la RAM hay una L1 de instrucciones, una L1 de
datos y una L2 común, direccionadas con la dirección física. El diseño
(tamaños, campos, políticas, diagramas y una traza a mano) está en
[Jerarquía de caché](#jerarquía-de-caché-diseño-de-22). `ModCache` lo
implementa (#23) y lo muestra en tres paneles (#24).

**Paneles de caché (#24).** La zona *Cache hierarchy* tiene un panel por
nivel, L1I, L1D y L2, en forma de tabla TAG | DATA: el bit V, la etiqueta,
la dirección de la línea, sus 8 bytes y, en L2, el orden LRU (1 = la usada
más recientemente, 4 = la próxima víctima) y su último uso.
- **En cada acceso**, cada nivel muestra `HIT` en verde, `MISS` en rojo o
  `-` si no lo tocó, junto a sus aciertos, fallos y tasa de aciertos, y la
  nota del último acceso (`D 81h: L1D MISS, L2 HIT → L2`).
- **Líneas inválidas:** una línea con V = 0 conserva lo que tenía, en gris.
- **Tráfico con la RAM:** bajo L2 se ven las líneas leídas de la RAM, los
  bytes escritos en ella y los accesos al marco 7 de E/S, que no pasan por
  la caché.
- **Transferencias:** con *Animar datos*, una línea que se carga se ve
  viajar: sus 8 bytes en la matriz de la RAM, la guía del bus a la caché,
  su fila de L2 y, por la guía de L2 a L1I o L1D, su fila de L1.
- **Rendimiento:** sin animar, solo se repinta lo que cambia; un acierto en
  L1 toca únicamente los indicadores y los contadores.

---

## 5. Conjunto de instrucciones (ISA)

Cuatro registros de propósito general (`AX`, `BX`, `CX`, `DX`) con la
codificación diseñada en #4: el **nibble alto es la operación** y el **nibble
bajo, el modo**.

| Nibble alto | Operación | Nibble bajo | Bytes |
|:---:|---|---|:---:|
| `0` | `HLT` (`00h`), `NOP` (`01h`) | — | 1 |
| `1` `3` `4` `5` `7` `8` `9` | `MOV`, `ADD`, `SUB`, `CMP`, `AND`, `OR`, `XOR` | `0`–`3`: `reg, imm` (AX, BX, CX, DX) · `4`–`F`: `reg, reg` (tabla de pares) | 2 · 1 |
| `2` | `LOAD` / `STORE` | bit 3: 0 = `LOAD`, 1 = `STORE` · bit 2: bit A8 de la dirección · bits 1–0: registro | 2 |
| `6` | `INC`, `DEC`, `NOT` | `0`–`3` `INC` · `4`–`7` `DEC` · `8`–`B` `NOT` (AX, BX, CX, DX) | 1 |
| `A` | saltos | `0` `JMP` · `1` `JZ` · `2` `JNZ` · `3` `JC` · `4` `JNC` · `5` `JS` · `6` `JNS` | 2 |
| `B` | E/S | `0`–`3` `IN reg, [KBD]` · `4`–`7` `OUT [LCD], reg` | 1 |

Códigos de registro: `AX` = 00, `BX` = 01, `CX` = 10, `DX` = 11.

**Pares `reg, reg`** (destino, fuente). Son los 12 pares de registros
distintos:

| Nibble | `4` | `5` | `6` | `7` | `8` | `9` | `A` | `B` | `C` | `D` | `E` | `F` |
|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Destino, fuente | AX, BX | AX, CX | AX, DX | BX, AX | BX, CX | BX, DX | CX, AX | CX, BX | CX, DX | DX, AX | DX, BX | DX, CX |

Para decodificarlos: con `k = nibble − 4`, el destino es `k \ 3`; la fuente
es `k mod 3`, sumándole 1 si ese valor es mayor o igual que el destino.

**Direcciones de 9 bits.** `LOAD` y `STORE` con A8 = 0 (`20h`–`23h`,
`28h`–`2Bh`) llegan a `000h`–`0FFh`, y con A8 = 1 (`24h`–`27h`, `2Ch`–`2Fh`)
a `100h`–`1FFh`. En `EXECUTE`, `E1 MAR ← (A8, IR.op)` junta el bit A8 del
opcode con el byte de operando.

**Opcodes del diseño.** Son 157 y la CPU los ejecuta todos. Los 8 últimos
son la E/S (`B0h`–`B7h`, #27).

Tabla de las 149 instrucciones que ya ejecuta la CPU, generada desde el
código (`ModISA`):

<!-- ISA:INICIO -->
| Opcode | Instrucción | Bytes | Operación | Flags | Modo |
|:---:|---|:---:|---|:---:|---|
| `00h` | `HLT` | 1 | Detiene el reloj (fin del programa) | - | implícito |
| `01h` | `NOP` | 1 | No opera | - | implícito |
| `10h` | `MOV AX, imm8` | 2 | AX ← imm | - | inmediato |
| `11h` | `MOV BX, imm8` | 2 | BX ← imm | - | inmediato |
| `12h` | `MOV CX, imm8` | 2 | CX ← imm | - | inmediato |
| `13h` | `MOV DX, imm8` | 2 | DX ← imm | - | inmediato |
| `14h` | `MOV AX, BX` | 1 | AX ← BX | - | registro |
| `15h` | `MOV AX, CX` | 1 | AX ← CX | - | registro |
| `16h` | `MOV AX, DX` | 1 | AX ← DX | - | registro |
| `17h` | `MOV BX, AX` | 1 | BX ← AX | - | registro |
| `18h` | `MOV BX, CX` | 1 | BX ← CX | - | registro |
| `19h` | `MOV BX, DX` | 1 | BX ← DX | - | registro |
| `1Ah` | `MOV CX, AX` | 1 | CX ← AX | - | registro |
| `1Bh` | `MOV CX, BX` | 1 | CX ← BX | - | registro |
| `1Ch` | `MOV CX, DX` | 1 | CX ← DX | - | registro |
| `1Dh` | `MOV DX, AX` | 1 | DX ← AX | - | registro |
| `1Eh` | `MOV DX, BX` | 1 | DX ← BX | - | registro |
| `1Fh` | `MOV DX, CX` | 1 | DX ← CX | - | registro |
| `20h` | `LOAD AX, [0xxh]` | 2 | AX ← M[dir] | - | directo, A8 = 0 |
| `21h` | `LOAD BX, [0xxh]` | 2 | BX ← M[dir] | - | directo, A8 = 0 |
| `22h` | `LOAD CX, [0xxh]` | 2 | CX ← M[dir] | - | directo, A8 = 0 |
| `23h` | `LOAD DX, [0xxh]` | 2 | DX ← M[dir] | - | directo, A8 = 0 |
| `24h` | `LOAD AX, [1xxh]` | 2 | AX ← M[100h + dir] | - | directo, A8 = 1 |
| `25h` | `LOAD BX, [1xxh]` | 2 | BX ← M[100h + dir] | - | directo, A8 = 1 |
| `26h` | `LOAD CX, [1xxh]` | 2 | CX ← M[100h + dir] | - | directo, A8 = 1 |
| `27h` | `LOAD DX, [1xxh]` | 2 | DX ← M[100h + dir] | - | directo, A8 = 1 |
| `28h` | `STORE [0xxh], AX` | 2 | M[dir] ← AX | - | directo, A8 = 0 |
| `29h` | `STORE [0xxh], BX` | 2 | M[dir] ← BX | - | directo, A8 = 0 |
| `2Ah` | `STORE [0xxh], CX` | 2 | M[dir] ← CX | - | directo, A8 = 0 |
| `2Bh` | `STORE [0xxh], DX` | 2 | M[dir] ← DX | - | directo, A8 = 0 |
| `2Ch` | `STORE [1xxh], AX` | 2 | M[100h + dir] ← AX | - | directo, A8 = 1 |
| `2Dh` | `STORE [1xxh], BX` | 2 | M[100h + dir] ← BX | - | directo, A8 = 1 |
| `2Eh` | `STORE [1xxh], CX` | 2 | M[100h + dir] ← CX | - | directo, A8 = 1 |
| `2Fh` | `STORE [1xxh], DX` | 2 | M[100h + dir] ← DX | - | directo, A8 = 1 |
| `30h` | `ADD AX, imm8` | 2 | AX ← AX + imm | ZF CF SF OF | inmediato |
| `31h` | `ADD BX, imm8` | 2 | BX ← BX + imm | ZF CF SF OF | inmediato |
| `32h` | `ADD CX, imm8` | 2 | CX ← CX + imm | ZF CF SF OF | inmediato |
| `33h` | `ADD DX, imm8` | 2 | DX ← DX + imm | ZF CF SF OF | inmediato |
| `34h` | `ADD AX, BX` | 1 | AX ← AX + BX | ZF CF SF OF | registro |
| `35h` | `ADD AX, CX` | 1 | AX ← AX + CX | ZF CF SF OF | registro |
| `36h` | `ADD AX, DX` | 1 | AX ← AX + DX | ZF CF SF OF | registro |
| `37h` | `ADD BX, AX` | 1 | BX ← BX + AX | ZF CF SF OF | registro |
| `38h` | `ADD BX, CX` | 1 | BX ← BX + CX | ZF CF SF OF | registro |
| `39h` | `ADD BX, DX` | 1 | BX ← BX + DX | ZF CF SF OF | registro |
| `3Ah` | `ADD CX, AX` | 1 | CX ← CX + AX | ZF CF SF OF | registro |
| `3Bh` | `ADD CX, BX` | 1 | CX ← CX + BX | ZF CF SF OF | registro |
| `3Ch` | `ADD CX, DX` | 1 | CX ← CX + DX | ZF CF SF OF | registro |
| `3Dh` | `ADD DX, AX` | 1 | DX ← DX + AX | ZF CF SF OF | registro |
| `3Eh` | `ADD DX, BX` | 1 | DX ← DX + BX | ZF CF SF OF | registro |
| `3Fh` | `ADD DX, CX` | 1 | DX ← DX + CX | ZF CF SF OF | registro |
| `40h` | `SUB AX, imm8` | 2 | AX ← AX - imm | ZF CF SF OF | inmediato |
| `41h` | `SUB BX, imm8` | 2 | BX ← BX - imm | ZF CF SF OF | inmediato |
| `42h` | `SUB CX, imm8` | 2 | CX ← CX - imm | ZF CF SF OF | inmediato |
| `43h` | `SUB DX, imm8` | 2 | DX ← DX - imm | ZF CF SF OF | inmediato |
| `44h` | `SUB AX, BX` | 1 | AX ← AX - BX | ZF CF SF OF | registro |
| `45h` | `SUB AX, CX` | 1 | AX ← AX - CX | ZF CF SF OF | registro |
| `46h` | `SUB AX, DX` | 1 | AX ← AX - DX | ZF CF SF OF | registro |
| `47h` | `SUB BX, AX` | 1 | BX ← BX - AX | ZF CF SF OF | registro |
| `48h` | `SUB BX, CX` | 1 | BX ← BX - CX | ZF CF SF OF | registro |
| `49h` | `SUB BX, DX` | 1 | BX ← BX - DX | ZF CF SF OF | registro |
| `4Ah` | `SUB CX, AX` | 1 | CX ← CX - AX | ZF CF SF OF | registro |
| `4Bh` | `SUB CX, BX` | 1 | CX ← CX - BX | ZF CF SF OF | registro |
| `4Ch` | `SUB CX, DX` | 1 | CX ← CX - DX | ZF CF SF OF | registro |
| `4Dh` | `SUB DX, AX` | 1 | DX ← DX - AX | ZF CF SF OF | registro |
| `4Eh` | `SUB DX, BX` | 1 | DX ← DX - BX | ZF CF SF OF | registro |
| `4Fh` | `SUB DX, CX` | 1 | DX ← DX - CX | ZF CF SF OF | registro |
| `50h` | `CMP AX, imm8` | 2 | flags ← AX - imm | ZF CF SF OF | inmediato |
| `51h` | `CMP BX, imm8` | 2 | flags ← BX - imm | ZF CF SF OF | inmediato |
| `52h` | `CMP CX, imm8` | 2 | flags ← CX - imm | ZF CF SF OF | inmediato |
| `53h` | `CMP DX, imm8` | 2 | flags ← DX - imm | ZF CF SF OF | inmediato |
| `54h` | `CMP AX, BX` | 1 | flags ← AX - BX | ZF CF SF OF | registro |
| `55h` | `CMP AX, CX` | 1 | flags ← AX - CX | ZF CF SF OF | registro |
| `56h` | `CMP AX, DX` | 1 | flags ← AX - DX | ZF CF SF OF | registro |
| `57h` | `CMP BX, AX` | 1 | flags ← BX - AX | ZF CF SF OF | registro |
| `58h` | `CMP BX, CX` | 1 | flags ← BX - CX | ZF CF SF OF | registro |
| `59h` | `CMP BX, DX` | 1 | flags ← BX - DX | ZF CF SF OF | registro |
| `5Ah` | `CMP CX, AX` | 1 | flags ← CX - AX | ZF CF SF OF | registro |
| `5Bh` | `CMP CX, BX` | 1 | flags ← CX - BX | ZF CF SF OF | registro |
| `5Ch` | `CMP CX, DX` | 1 | flags ← CX - DX | ZF CF SF OF | registro |
| `5Dh` | `CMP DX, AX` | 1 | flags ← DX - AX | ZF CF SF OF | registro |
| `5Eh` | `CMP DX, BX` | 1 | flags ← DX - BX | ZF CF SF OF | registro |
| `5Fh` | `CMP DX, CX` | 1 | flags ← DX - CX | ZF CF SF OF | registro |
| `60h` | `INC AX` | 1 | AX ← AX + 1 | ZF SF OF | registro |
| `61h` | `INC BX` | 1 | BX ← BX + 1 | ZF SF OF | registro |
| `62h` | `INC CX` | 1 | CX ← CX + 1 | ZF SF OF | registro |
| `63h` | `INC DX` | 1 | DX ← DX + 1 | ZF SF OF | registro |
| `64h` | `DEC AX` | 1 | AX ← AX - 1 | ZF SF OF | registro |
| `65h` | `DEC BX` | 1 | BX ← BX - 1 | ZF SF OF | registro |
| `66h` | `DEC CX` | 1 | CX ← CX - 1 | ZF SF OF | registro |
| `67h` | `DEC DX` | 1 | DX ← DX - 1 | ZF SF OF | registro |
| `68h` | `NOT AX` | 1 | AX ← NOT AX | - | registro |
| `69h` | `NOT BX` | 1 | BX ← NOT BX | - | registro |
| `6Ah` | `NOT CX` | 1 | CX ← NOT CX | - | registro |
| `6Bh` | `NOT DX` | 1 | DX ← NOT DX | - | registro |
| `70h` | `AND AX, imm8` | 2 | AX ← AX AND imm | ZF CF SF OF | inmediato |
| `71h` | `AND BX, imm8` | 2 | BX ← BX AND imm | ZF CF SF OF | inmediato |
| `72h` | `AND CX, imm8` | 2 | CX ← CX AND imm | ZF CF SF OF | inmediato |
| `73h` | `AND DX, imm8` | 2 | DX ← DX AND imm | ZF CF SF OF | inmediato |
| `74h` | `AND AX, BX` | 1 | AX ← AX AND BX | ZF CF SF OF | registro |
| `75h` | `AND AX, CX` | 1 | AX ← AX AND CX | ZF CF SF OF | registro |
| `76h` | `AND AX, DX` | 1 | AX ← AX AND DX | ZF CF SF OF | registro |
| `77h` | `AND BX, AX` | 1 | BX ← BX AND AX | ZF CF SF OF | registro |
| `78h` | `AND BX, CX` | 1 | BX ← BX AND CX | ZF CF SF OF | registro |
| `79h` | `AND BX, DX` | 1 | BX ← BX AND DX | ZF CF SF OF | registro |
| `7Ah` | `AND CX, AX` | 1 | CX ← CX AND AX | ZF CF SF OF | registro |
| `7Bh` | `AND CX, BX` | 1 | CX ← CX AND BX | ZF CF SF OF | registro |
| `7Ch` | `AND CX, DX` | 1 | CX ← CX AND DX | ZF CF SF OF | registro |
| `7Dh` | `AND DX, AX` | 1 | DX ← DX AND AX | ZF CF SF OF | registro |
| `7Eh` | `AND DX, BX` | 1 | DX ← DX AND BX | ZF CF SF OF | registro |
| `7Fh` | `AND DX, CX` | 1 | DX ← DX AND CX | ZF CF SF OF | registro |
| `80h` | `OR AX, imm8` | 2 | AX ← AX OR imm | ZF CF SF OF | inmediato |
| `81h` | `OR BX, imm8` | 2 | BX ← BX OR imm | ZF CF SF OF | inmediato |
| `82h` | `OR CX, imm8` | 2 | CX ← CX OR imm | ZF CF SF OF | inmediato |
| `83h` | `OR DX, imm8` | 2 | DX ← DX OR imm | ZF CF SF OF | inmediato |
| `84h` | `OR AX, BX` | 1 | AX ← AX OR BX | ZF CF SF OF | registro |
| `85h` | `OR AX, CX` | 1 | AX ← AX OR CX | ZF CF SF OF | registro |
| `86h` | `OR AX, DX` | 1 | AX ← AX OR DX | ZF CF SF OF | registro |
| `87h` | `OR BX, AX` | 1 | BX ← BX OR AX | ZF CF SF OF | registro |
| `88h` | `OR BX, CX` | 1 | BX ← BX OR CX | ZF CF SF OF | registro |
| `89h` | `OR BX, DX` | 1 | BX ← BX OR DX | ZF CF SF OF | registro |
| `8Ah` | `OR CX, AX` | 1 | CX ← CX OR AX | ZF CF SF OF | registro |
| `8Bh` | `OR CX, BX` | 1 | CX ← CX OR BX | ZF CF SF OF | registro |
| `8Ch` | `OR CX, DX` | 1 | CX ← CX OR DX | ZF CF SF OF | registro |
| `8Dh` | `OR DX, AX` | 1 | DX ← DX OR AX | ZF CF SF OF | registro |
| `8Eh` | `OR DX, BX` | 1 | DX ← DX OR BX | ZF CF SF OF | registro |
| `8Fh` | `OR DX, CX` | 1 | DX ← DX OR CX | ZF CF SF OF | registro |
| `90h` | `XOR AX, imm8` | 2 | AX ← AX XOR imm | ZF CF SF OF | inmediato |
| `91h` | `XOR BX, imm8` | 2 | BX ← BX XOR imm | ZF CF SF OF | inmediato |
| `92h` | `XOR CX, imm8` | 2 | CX ← CX XOR imm | ZF CF SF OF | inmediato |
| `93h` | `XOR DX, imm8` | 2 | DX ← DX XOR imm | ZF CF SF OF | inmediato |
| `94h` | `XOR AX, BX` | 1 | AX ← AX XOR BX | ZF CF SF OF | registro |
| `95h` | `XOR AX, CX` | 1 | AX ← AX XOR CX | ZF CF SF OF | registro |
| `96h` | `XOR AX, DX` | 1 | AX ← AX XOR DX | ZF CF SF OF | registro |
| `97h` | `XOR BX, AX` | 1 | BX ← BX XOR AX | ZF CF SF OF | registro |
| `98h` | `XOR BX, CX` | 1 | BX ← BX XOR CX | ZF CF SF OF | registro |
| `99h` | `XOR BX, DX` | 1 | BX ← BX XOR DX | ZF CF SF OF | registro |
| `9Ah` | `XOR CX, AX` | 1 | CX ← CX XOR AX | ZF CF SF OF | registro |
| `9Bh` | `XOR CX, BX` | 1 | CX ← CX XOR BX | ZF CF SF OF | registro |
| `9Ch` | `XOR CX, DX` | 1 | CX ← CX XOR DX | ZF CF SF OF | registro |
| `9Dh` | `XOR DX, AX` | 1 | DX ← DX XOR AX | ZF CF SF OF | registro |
| `9Eh` | `XOR DX, BX` | 1 | DX ← DX XOR BX | ZF CF SF OF | registro |
| `9Fh` | `XOR DX, CX` | 1 | DX ← DX XOR CX | ZF CF SF OF | registro |
| `A0h` | `JMP dir` | 2 | PC ← dir | - | salto directo |
| `A1h` | `JZ dir` | 2 | si ZF=1: PC ← dir | - | salto directo |
| `A2h` | `JNZ dir` | 2 | si ZF=0: PC ← dir | - | salto directo |
| `A3h` | `JC dir` | 2 | si CF=1: PC ← dir | - | salto directo |
| `A4h` | `JNC dir` | 2 | si CF=0: PC ← dir | - | salto directo |
| `A5h` | `JS dir` | 2 | si SF=1: PC ← dir | - | salto directo |
| `A6h` | `JNS dir` | 2 | si SF=0: PC ← dir | - | salto directo |
| `B0h` | `IN AX, [KBD]` | 1 | AX ← cola de teclado | - | E/S (puerto KBD) |
| `B1h` | `IN BX, [KBD]` | 1 | BX ← cola de teclado | - | E/S (puerto KBD) |
| `B2h` | `IN CX, [KBD]` | 1 | CX ← cola de teclado | - | E/S (puerto KBD) |
| `B3h` | `IN DX, [KBD]` | 1 | DX ← cola de teclado | - | E/S (puerto KBD) |
| `B4h` | `OUT [LCD], AX` | 1 | LCD ← AX | - | E/S (puerto LCD) |
| `B5h` | `OUT [LCD], BX` | 1 | LCD ← BX | - | E/S (puerto LCD) |
| `B6h` | `OUT [LCD], CX` | 1 | LCD ← CX | - | E/S (puerto LCD) |
| `B7h` | `OUT [LCD], DX` | 1 | LCD ← DX | - | E/S (puerto LCD) |
<!-- ISA:FIN -->

### Diseño completo de la ISA (#4)

Lo que sigue es el diseño entero. Todos los ejemplos se ensamblan y
ejecutan.

**Direcciones de datos de 9 bits.** `LOAD` y `STORE` siguen ocupando 2 bytes:
el byte de operando lleva los 8 bits bajos de la dirección y el bit A8 viaja
en el opcode. Así se alcanza todo el espacio virtual `000h`–`1FFh` (ver
*Mapa de memoria del Segundo Parcial*). Los saltos conservan destinos de 8
bits porque el código vive en las páginas virtuales 0–7.

| Ejemplo | Bytes |
|---|---|
| `LOAD AX, [080h]` | `20 80` |
| `LOAD CX, [1A0h]` | `26 A0` |
| `STORE [1FFh], DX` | `2F FF` |
| `MOV DX, CX` | `1F` |
| `ADD BX, 05h` | `31 05` |
| `IN AX, [KBD]` | `B0` |
| `OUT [LCD], AX` | `B4` |

**Flags.** Se mantiene la semántica x86 del Primer Parcial:
- `ADD`, `SUB` y `CMP` actualizan ZF, CF, SF y OF.
- `AND`, `OR` y `XOR` ponen CF = OF = 0.
- `INC` y `DEC` no tocan CF.
- `NOT`, `MOV`, `LOAD`, `STORE`, `IN` y `OUT` no alteran ningún flag.

Con la cola de teclado vacía, `IN` devuelve `00h`, y el programa la consulta
con `CMP reg, 0` y `JZ`.

**Opcodes inválidos.** `02h`–`0Fh`, `6Ch`–`6Fh`, `A7h`–`AFh` y `B8h`–`FFh`
detienen la CPU como instrucción inválida. En total hay 157 opcodes definidos
y 99 inválidos. `HLT` sigue valiendo `00h`, así que una zona vacía detiene la
CPU.

**Cambios respecto al Primer Parcial.** Cambian las codificaciones
`reg, reg` (por ejemplo, `ADD AX, BX` pasa de `32h` a `34h`) y las de
`LOAD`/`STORE` (`STORE [dir], AX` pasa de `22h` a `28h`), y `DEC` y `NOT`
se desplazan (`DEC BX` pasa de `63h` a `65h`). Los programas de ejemplo se
reensamblan desde su código fuente, así que no se ven afectados: los cinco
terminan con los mismos resultados.

<details>
<summary>Tabla completa de la ISA del Segundo Parcial (157 opcodes)</summary>

| Opcode | Instrucción | Bytes | Operación (RTL) | Flags | Modo |
|:---:|---|:---:|---|:---:|---|
| `00h` | `HLT` | 1 | Detiene el reloj | - | implícito |
| `01h` | `NOP` | 1 | No opera | - | implícito |
| `10h` | `MOV AX, imm8` | 2 | AX ← imm | - | inmediato |
| `11h` | `MOV BX, imm8` | 2 | BX ← imm | - | inmediato |
| `12h` | `MOV CX, imm8` | 2 | CX ← imm | - | inmediato |
| `13h` | `MOV DX, imm8` | 2 | DX ← imm | - | inmediato |
| `14h` | `MOV AX, BX` | 1 | AX ← BX | - | registro |
| `15h` | `MOV AX, CX` | 1 | AX ← CX | - | registro |
| `16h` | `MOV AX, DX` | 1 | AX ← DX | - | registro |
| `17h` | `MOV BX, AX` | 1 | BX ← AX | - | registro |
| `18h` | `MOV BX, CX` | 1 | BX ← CX | - | registro |
| `19h` | `MOV BX, DX` | 1 | BX ← DX | - | registro |
| `1Ah` | `MOV CX, AX` | 1 | CX ← AX | - | registro |
| `1Bh` | `MOV CX, BX` | 1 | CX ← BX | - | registro |
| `1Ch` | `MOV CX, DX` | 1 | CX ← DX | - | registro |
| `1Dh` | `MOV DX, AX` | 1 | DX ← AX | - | registro |
| `1Eh` | `MOV DX, BX` | 1 | DX ← BX | - | registro |
| `1Fh` | `MOV DX, CX` | 1 | DX ← CX | - | registro |
| `20h` | `LOAD AX, [0xxh]` | 2 | AX ← M[0·dir] | - | directo, A8=0 |
| `21h` | `LOAD BX, [0xxh]` | 2 | BX ← M[0·dir] | - | directo, A8=0 |
| `22h` | `LOAD CX, [0xxh]` | 2 | CX ← M[0·dir] | - | directo, A8=0 |
| `23h` | `LOAD DX, [0xxh]` | 2 | DX ← M[0·dir] | - | directo, A8=0 |
| `24h` | `LOAD AX, [1xxh]` | 2 | AX ← M[1·dir] | - | directo, A8=1 |
| `25h` | `LOAD BX, [1xxh]` | 2 | BX ← M[1·dir] | - | directo, A8=1 |
| `26h` | `LOAD CX, [1xxh]` | 2 | CX ← M[1·dir] | - | directo, A8=1 |
| `27h` | `LOAD DX, [1xxh]` | 2 | DX ← M[1·dir] | - | directo, A8=1 |
| `28h` | `STORE [0xxh], AX` | 2 | M[0·dir] ← AX | - | directo, A8=0 |
| `29h` | `STORE [0xxh], BX` | 2 | M[0·dir] ← BX | - | directo, A8=0 |
| `2Ah` | `STORE [0xxh], CX` | 2 | M[0·dir] ← CX | - | directo, A8=0 |
| `2Bh` | `STORE [0xxh], DX` | 2 | M[0·dir] ← DX | - | directo, A8=0 |
| `2Ch` | `STORE [1xxh], AX` | 2 | M[1·dir] ← AX | - | directo, A8=1 |
| `2Dh` | `STORE [1xxh], BX` | 2 | M[1·dir] ← BX | - | directo, A8=1 |
| `2Eh` | `STORE [1xxh], CX` | 2 | M[1·dir] ← CX | - | directo, A8=1 |
| `2Fh` | `STORE [1xxh], DX` | 2 | M[1·dir] ← DX | - | directo, A8=1 |
| `30h` | `ADD AX, imm8` | 2 | AX ← AX + imm | ZF CF SF OF | inmediato |
| `31h` | `ADD BX, imm8` | 2 | BX ← BX + imm | ZF CF SF OF | inmediato |
| `32h` | `ADD CX, imm8` | 2 | CX ← CX + imm | ZF CF SF OF | inmediato |
| `33h` | `ADD DX, imm8` | 2 | DX ← DX + imm | ZF CF SF OF | inmediato |
| `34h` | `ADD AX, BX` | 1 | AX ← AX + BX | ZF CF SF OF | registro |
| `35h` | `ADD AX, CX` | 1 | AX ← AX + CX | ZF CF SF OF | registro |
| `36h` | `ADD AX, DX` | 1 | AX ← AX + DX | ZF CF SF OF | registro |
| `37h` | `ADD BX, AX` | 1 | BX ← BX + AX | ZF CF SF OF | registro |
| `38h` | `ADD BX, CX` | 1 | BX ← BX + CX | ZF CF SF OF | registro |
| `39h` | `ADD BX, DX` | 1 | BX ← BX + DX | ZF CF SF OF | registro |
| `3Ah` | `ADD CX, AX` | 1 | CX ← CX + AX | ZF CF SF OF | registro |
| `3Bh` | `ADD CX, BX` | 1 | CX ← CX + BX | ZF CF SF OF | registro |
| `3Ch` | `ADD CX, DX` | 1 | CX ← CX + DX | ZF CF SF OF | registro |
| `3Dh` | `ADD DX, AX` | 1 | DX ← DX + AX | ZF CF SF OF | registro |
| `3Eh` | `ADD DX, BX` | 1 | DX ← DX + BX | ZF CF SF OF | registro |
| `3Fh` | `ADD DX, CX` | 1 | DX ← DX + CX | ZF CF SF OF | registro |
| `40h` | `SUB AX, imm8` | 2 | AX ← AX - imm | ZF CF SF OF | inmediato |
| `41h` | `SUB BX, imm8` | 2 | BX ← BX - imm | ZF CF SF OF | inmediato |
| `42h` | `SUB CX, imm8` | 2 | CX ← CX - imm | ZF CF SF OF | inmediato |
| `43h` | `SUB DX, imm8` | 2 | DX ← DX - imm | ZF CF SF OF | inmediato |
| `44h` | `SUB AX, BX` | 1 | AX ← AX - BX | ZF CF SF OF | registro |
| `45h` | `SUB AX, CX` | 1 | AX ← AX - CX | ZF CF SF OF | registro |
| `46h` | `SUB AX, DX` | 1 | AX ← AX - DX | ZF CF SF OF | registro |
| `47h` | `SUB BX, AX` | 1 | BX ← BX - AX | ZF CF SF OF | registro |
| `48h` | `SUB BX, CX` | 1 | BX ← BX - CX | ZF CF SF OF | registro |
| `49h` | `SUB BX, DX` | 1 | BX ← BX - DX | ZF CF SF OF | registro |
| `4Ah` | `SUB CX, AX` | 1 | CX ← CX - AX | ZF CF SF OF | registro |
| `4Bh` | `SUB CX, BX` | 1 | CX ← CX - BX | ZF CF SF OF | registro |
| `4Ch` | `SUB CX, DX` | 1 | CX ← CX - DX | ZF CF SF OF | registro |
| `4Dh` | `SUB DX, AX` | 1 | DX ← DX - AX | ZF CF SF OF | registro |
| `4Eh` | `SUB DX, BX` | 1 | DX ← DX - BX | ZF CF SF OF | registro |
| `4Fh` | `SUB DX, CX` | 1 | DX ← DX - CX | ZF CF SF OF | registro |
| `50h` | `CMP AX, imm8` | 2 | flags ← AX - imm | ZF CF SF OF | inmediato |
| `51h` | `CMP BX, imm8` | 2 | flags ← BX - imm | ZF CF SF OF | inmediato |
| `52h` | `CMP CX, imm8` | 2 | flags ← CX - imm | ZF CF SF OF | inmediato |
| `53h` | `CMP DX, imm8` | 2 | flags ← DX - imm | ZF CF SF OF | inmediato |
| `54h` | `CMP AX, BX` | 1 | flags ← AX - BX | ZF CF SF OF | registro |
| `55h` | `CMP AX, CX` | 1 | flags ← AX - CX | ZF CF SF OF | registro |
| `56h` | `CMP AX, DX` | 1 | flags ← AX - DX | ZF CF SF OF | registro |
| `57h` | `CMP BX, AX` | 1 | flags ← BX - AX | ZF CF SF OF | registro |
| `58h` | `CMP BX, CX` | 1 | flags ← BX - CX | ZF CF SF OF | registro |
| `59h` | `CMP BX, DX` | 1 | flags ← BX - DX | ZF CF SF OF | registro |
| `5Ah` | `CMP CX, AX` | 1 | flags ← CX - AX | ZF CF SF OF | registro |
| `5Bh` | `CMP CX, BX` | 1 | flags ← CX - BX | ZF CF SF OF | registro |
| `5Ch` | `CMP CX, DX` | 1 | flags ← CX - DX | ZF CF SF OF | registro |
| `5Dh` | `CMP DX, AX` | 1 | flags ← DX - AX | ZF CF SF OF | registro |
| `5Eh` | `CMP DX, BX` | 1 | flags ← DX - BX | ZF CF SF OF | registro |
| `5Fh` | `CMP DX, CX` | 1 | flags ← DX - CX | ZF CF SF OF | registro |
| `60h` | `INC AX` | 1 | AX ← AX + 1 | ZF SF OF | registro |
| `61h` | `INC BX` | 1 | BX ← BX + 1 | ZF SF OF | registro |
| `62h` | `INC CX` | 1 | CX ← CX + 1 | ZF SF OF | registro |
| `63h` | `INC DX` | 1 | DX ← DX + 1 | ZF SF OF | registro |
| `64h` | `DEC AX` | 1 | AX ← AX - 1 | ZF SF OF | registro |
| `65h` | `DEC BX` | 1 | BX ← BX - 1 | ZF SF OF | registro |
| `66h` | `DEC CX` | 1 | CX ← CX - 1 | ZF SF OF | registro |
| `67h` | `DEC DX` | 1 | DX ← DX - 1 | ZF SF OF | registro |
| `68h` | `NOT AX` | 1 | AX ← NOT AX | - | registro |
| `69h` | `NOT BX` | 1 | BX ← NOT BX | - | registro |
| `6Ah` | `NOT CX` | 1 | CX ← NOT CX | - | registro |
| `6Bh` | `NOT DX` | 1 | DX ← NOT DX | - | registro |
| `70h` | `AND AX, imm8` | 2 | AX ← AX AND imm | ZF CF SF OF | inmediato |
| `71h` | `AND BX, imm8` | 2 | BX ← BX AND imm | ZF CF SF OF | inmediato |
| `72h` | `AND CX, imm8` | 2 | CX ← CX AND imm | ZF CF SF OF | inmediato |
| `73h` | `AND DX, imm8` | 2 | DX ← DX AND imm | ZF CF SF OF | inmediato |
| `74h` | `AND AX, BX` | 1 | AX ← AX AND BX | ZF CF SF OF | registro |
| `75h` | `AND AX, CX` | 1 | AX ← AX AND CX | ZF CF SF OF | registro |
| `76h` | `AND AX, DX` | 1 | AX ← AX AND DX | ZF CF SF OF | registro |
| `77h` | `AND BX, AX` | 1 | BX ← BX AND AX | ZF CF SF OF | registro |
| `78h` | `AND BX, CX` | 1 | BX ← BX AND CX | ZF CF SF OF | registro |
| `79h` | `AND BX, DX` | 1 | BX ← BX AND DX | ZF CF SF OF | registro |
| `7Ah` | `AND CX, AX` | 1 | CX ← CX AND AX | ZF CF SF OF | registro |
| `7Bh` | `AND CX, BX` | 1 | CX ← CX AND BX | ZF CF SF OF | registro |
| `7Ch` | `AND CX, DX` | 1 | CX ← CX AND DX | ZF CF SF OF | registro |
| `7Dh` | `AND DX, AX` | 1 | DX ← DX AND AX | ZF CF SF OF | registro |
| `7Eh` | `AND DX, BX` | 1 | DX ← DX AND BX | ZF CF SF OF | registro |
| `7Fh` | `AND DX, CX` | 1 | DX ← DX AND CX | ZF CF SF OF | registro |
| `80h` | `OR AX, imm8` | 2 | AX ← AX OR imm | ZF CF SF OF | inmediato |
| `81h` | `OR BX, imm8` | 2 | BX ← BX OR imm | ZF CF SF OF | inmediato |
| `82h` | `OR CX, imm8` | 2 | CX ← CX OR imm | ZF CF SF OF | inmediato |
| `83h` | `OR DX, imm8` | 2 | DX ← DX OR imm | ZF CF SF OF | inmediato |
| `84h` | `OR AX, BX` | 1 | AX ← AX OR BX | ZF CF SF OF | registro |
| `85h` | `OR AX, CX` | 1 | AX ← AX OR CX | ZF CF SF OF | registro |
| `86h` | `OR AX, DX` | 1 | AX ← AX OR DX | ZF CF SF OF | registro |
| `87h` | `OR BX, AX` | 1 | BX ← BX OR AX | ZF CF SF OF | registro |
| `88h` | `OR BX, CX` | 1 | BX ← BX OR CX | ZF CF SF OF | registro |
| `89h` | `OR BX, DX` | 1 | BX ← BX OR DX | ZF CF SF OF | registro |
| `8Ah` | `OR CX, AX` | 1 | CX ← CX OR AX | ZF CF SF OF | registro |
| `8Bh` | `OR CX, BX` | 1 | CX ← CX OR BX | ZF CF SF OF | registro |
| `8Ch` | `OR CX, DX` | 1 | CX ← CX OR DX | ZF CF SF OF | registro |
| `8Dh` | `OR DX, AX` | 1 | DX ← DX OR AX | ZF CF SF OF | registro |
| `8Eh` | `OR DX, BX` | 1 | DX ← DX OR BX | ZF CF SF OF | registro |
| `8Fh` | `OR DX, CX` | 1 | DX ← DX OR CX | ZF CF SF OF | registro |
| `90h` | `XOR AX, imm8` | 2 | AX ← AX XOR imm | ZF CF SF OF | inmediato |
| `91h` | `XOR BX, imm8` | 2 | BX ← BX XOR imm | ZF CF SF OF | inmediato |
| `92h` | `XOR CX, imm8` | 2 | CX ← CX XOR imm | ZF CF SF OF | inmediato |
| `93h` | `XOR DX, imm8` | 2 | DX ← DX XOR imm | ZF CF SF OF | inmediato |
| `94h` | `XOR AX, BX` | 1 | AX ← AX XOR BX | ZF CF SF OF | registro |
| `95h` | `XOR AX, CX` | 1 | AX ← AX XOR CX | ZF CF SF OF | registro |
| `96h` | `XOR AX, DX` | 1 | AX ← AX XOR DX | ZF CF SF OF | registro |
| `97h` | `XOR BX, AX` | 1 | BX ← BX XOR AX | ZF CF SF OF | registro |
| `98h` | `XOR BX, CX` | 1 | BX ← BX XOR CX | ZF CF SF OF | registro |
| `99h` | `XOR BX, DX` | 1 | BX ← BX XOR DX | ZF CF SF OF | registro |
| `9Ah` | `XOR CX, AX` | 1 | CX ← CX XOR AX | ZF CF SF OF | registro |
| `9Bh` | `XOR CX, BX` | 1 | CX ← CX XOR BX | ZF CF SF OF | registro |
| `9Ch` | `XOR CX, DX` | 1 | CX ← CX XOR DX | ZF CF SF OF | registro |
| `9Dh` | `XOR DX, AX` | 1 | DX ← DX XOR AX | ZF CF SF OF | registro |
| `9Eh` | `XOR DX, BX` | 1 | DX ← DX XOR BX | ZF CF SF OF | registro |
| `9Fh` | `XOR DX, CX` | 1 | DX ← DX XOR CX | ZF CF SF OF | registro |
| `A0h` | `JMP dir` | 2 | PC ← dir | - | salto directo |
| `A1h` | `JZ dir` | 2 | si ZF=1: PC ← dir | - | salto directo |
| `A2h` | `JNZ dir` | 2 | si ZF=0: PC ← dir | - | salto directo |
| `A3h` | `JC dir` | 2 | si CF=1: PC ← dir | - | salto directo |
| `A4h` | `JNC dir` | 2 | si CF=0: PC ← dir | - | salto directo |
| `A5h` | `JS dir` | 2 | si SF=1: PC ← dir | - | salto directo |
| `A6h` | `JNS dir` | 2 | si SF=0: PC ← dir | - | salto directo |
| `B0h` | `IN AX, [KBD]` | 1 | AX ← cola de teclado | - | E/S (puerto KBD) |
| `B1h` | `IN BX, [KBD]` | 1 | BX ← cola de teclado | - | E/S (puerto KBD) |
| `B2h` | `IN CX, [KBD]` | 1 | CX ← cola de teclado | - | E/S (puerto KBD) |
| `B3h` | `IN DX, [KBD]` | 1 | DX ← cola de teclado | - | E/S (puerto KBD) |
| `B4h` | `OUT [LCD], AX` | 1 | LCD ← AX | - | E/S (puerto LCD) |
| `B5h` | `OUT [LCD], BX` | 1 | LCD ← BX | - | E/S (puerto LCD) |
| `B6h` | `OUT [LCD], CX` | 1 | LCD ← CX | - | E/S (puerto LCD) |
| `B7h` | `OUT [LCD], DX` | 1 | LCD ← DX | - | E/S (puerto LCD) |

</details>

---

## 6. Ensamblador

Ensamblador de **dos pasadas** (la primera calcula direcciones y etiquetas,
la segunda resuelve operandos y escribe los bytes).

```
[etiqueta:] instrucción [operando[, operando]] [; comentario]
```

- Registros: `AX`, `BX`, `CX` y `DX`. Son nombres reservados: no pueden
  usarse como etiqueta.
- Números: `12` (decimal), `0Ch` o `0x0C` (hexadecimal), `1010b` (binario),
  `-1` (complemento a 2).
- Memoria: `[80h]`, `[1A0h]` o `[etiqueta]`, en todo el espacio virtual
  `000h`–`1FFh`; desde `100h` el ensamblador pone el bit A8 en el opcode.
- Destinos de salto: `etiqueta` o dirección, en `000h`–`0FFh`. Las instrucciones
  también van ahí, porque el PC es de 8 bits.
- Directivas: `ORG n` (seguir en la dirección `n`, hasta `1FFh`) y `DB a, b, …`
  (bytes de datos).
- Alias x86: `MOV reg, [dir]` = `LOAD`, `MOV [dir], reg` = `STORE`,
  `JE` = `JZ`, `JNE` = `JNZ`.
- E/S: `IN reg, [KBD]` y `OUT [LCD], reg`. `KBD` y `LCD` son los puertos y,
  como los registros, nombres reservados.

Errores detectados: instrucción desconocida, combinación de operandos no
soportada (por ejemplo `MOV CX, CX`), `INC`, `DEC` o `NOT` sin registro,
nombre reservado como etiqueta, valor que no cabe en 8 bits, etiqueta
repetida o no definida, solapamiento de bytes, dirección fuera de
`000h`–`1FFh` y código o salto fuera de `000h`–`0FFh`.

---

## 7. Programa demostrativo y traza

**Multiplicación por sumas sucesivas** (`PROD = NUM1 × NUM2`, con
`NUM1 = 5`, `NUM2 = 3`): un bucle que resta 1 a `NUM2` y suma `NUM1` al
producto hasta que `NUM2` llega a cero (`CMP` + `JZ`).

```asm
        MOV AX, 0          ; 00: 10 00   producto parcial = 0
        STORE [PROD], AX   ; 02: 28 82
bucle:  LOAD BX, [NUM2]    ; 04: 21 81   BX = veces que faltan
        CMP BX, 0          ; 06: 51 00   ZF = 1 cuando llega a 0
        JZ fin             ; 08: A1 16
        DEC BX             ; 0A: 65
        STORE [NUM2], BX   ; 0B: 29 81
        LOAD AX, [PROD]    ; 0D: 20 82
        LOAD BX, [NUM1]    ; 0F: 21 80
        ADD AX, BX         ; 11: 34      PROD = PROD + NUM1
        STORE [PROD], AX   ; 12: 28 82
        JMP bucle          ; 14: A0 04
fin:    HLT                ; 16: 00

        ORG 80h            ; segmento de datos
NUM1:   DB 5               ; 80: 05
NUM2:   DB 3               ; 81: 03
PROD:   DB 0               ; 82: 00  -> termina en 0Fh (15)
```

Traza de registros al final de cada instrucción (generada ejecutando el
programa en el simulador):

<!-- TRAZA:INICIO -->
| # | Dir | Instrucción | Ciclos | PC | AX | BX | ZF | CF | SF | OF | Efecto |
|---:|:---:|---|:---:|:---:|:---:|:---:|:---:|:---:|:---:|:---:|---|
| 1 | `00h` | `MOV AX, 00h` | 13 | 02h | 0 | 0 | 0 | 0 | 0 | 0 | - |
| 2 | `02h` | `STORE [082h], AX` | 14 | 04h | 0 | 0 | 0 | 0 | 0 | 0 | M[082h] = 00h |
| 3 | `04h` | `LOAD BX, [081h]` | 14 | 06h | 0 | 3 | 0 | 0 | 0 | 0 | BX = M[081h] |
| 4 | `06h` | `CMP BX, 00h` | 15 | 08h | 0 | 3 | 0 | 0 | 0 | 0 | solo flags |
| 5 | `08h` | `JZ 16h` | 14 | 0Ah | 0 | 3 | 0 | 0 | 0 | 0 | no salta |
| 6 | `0Ah` | `DEC BX` | 9 | 0Bh | 0 | 2 | 0 | 0 | 0 | 0 | - |
| 7 | `0Bh` | `STORE [081h], BX` | 14 | 0Dh | 0 | 2 | 0 | 0 | 0 | 0 | M[081h] = 02h |
| 8 | `0Dh` | `LOAD AX, [082h]` | 14 | 0Fh | 0 | 2 | 0 | 0 | 0 | 0 | AX = M[082h] |
| 9 | `0Fh` | `LOAD BX, [080h]` | 14 | 11h | 0 | 5 | 0 | 0 | 0 | 0 | BX = M[080h] |
| 10 | `11h` | `ADD AX, BX` | 10 | 12h | 5 | 5 | 0 | 0 | 0 | 0 | - |
| 11 | `12h` | `STORE [082h], AX` | 14 | 14h | 5 | 5 | 0 | 0 | 0 | 0 | M[082h] = 05h |
| 12 | `14h` | `JMP 04h` | 13 | 04h | 5 | 5 | 0 | 0 | 0 | 0 | salta a 04h |
| 13 | `04h` | `LOAD BX, [081h]` | 14 | 06h | 5 | 2 | 0 | 0 | 0 | 0 | BX = M[081h] |
| 14 | `06h` | `CMP BX, 00h` | 15 | 08h | 5 | 2 | 0 | 0 | 0 | 0 | solo flags |
| 15 | `08h` | `JZ 16h` | 14 | 0Ah | 5 | 2 | 0 | 0 | 0 | 0 | no salta |
| 16 | `0Ah` | `DEC BX` | 9 | 0Bh | 5 | 1 | 0 | 0 | 0 | 0 | - |
| 17 | `0Bh` | `STORE [081h], BX` | 14 | 0Dh | 5 | 1 | 0 | 0 | 0 | 0 | M[081h] = 01h |
| 18 | `0Dh` | `LOAD AX, [082h]` | 14 | 0Fh | 5 | 1 | 0 | 0 | 0 | 0 | AX = M[082h] |
| 19 | `0Fh` | `LOAD BX, [080h]` | 14 | 11h | 5 | 5 | 0 | 0 | 0 | 0 | BX = M[080h] |
| 20 | `11h` | `ADD AX, BX` | 10 | 12h | 10 | 5 | 0 | 0 | 0 | 0 | - |
| 21 | `12h` | `STORE [082h], AX` | 14 | 14h | 10 | 5 | 0 | 0 | 0 | 0 | M[082h] = 0Ah |
| 22 | `14h` | `JMP 04h` | 13 | 04h | 10 | 5 | 0 | 0 | 0 | 0 | salta a 04h |
| 23 | `04h` | `LOAD BX, [081h]` | 14 | 06h | 10 | 1 | 0 | 0 | 0 | 0 | BX = M[081h] |
| 24 | `06h` | `CMP BX, 00h` | 15 | 08h | 10 | 1 | 0 | 0 | 0 | 0 | solo flags |
| 25 | `08h` | `JZ 16h` | 14 | 0Ah | 10 | 1 | 0 | 0 | 0 | 0 | no salta |
| 26 | `0Ah` | `DEC BX` | 9 | 0Bh | 10 | 0 | 1 | 0 | 0 | 0 | - |
| 27 | `0Bh` | `STORE [081h], BX` | 14 | 0Dh | 10 | 0 | 1 | 0 | 0 | 0 | M[081h] = 00h |
| 28 | `0Dh` | `LOAD AX, [082h]` | 14 | 0Fh | 10 | 0 | 1 | 0 | 0 | 0 | AX = M[082h] |
| 29 | `0Fh` | `LOAD BX, [080h]` | 14 | 11h | 10 | 5 | 1 | 0 | 0 | 0 | BX = M[080h] |
| 30 | `11h` | `ADD AX, BX` | 10 | 12h | 15 | 5 | 0 | 0 | 0 | 0 | - |
| 31 | `12h` | `STORE [082h], AX` | 14 | 14h | 15 | 5 | 0 | 0 | 0 | 0 | M[082h] = 0Fh |
| 32 | `14h` | `JMP 04h` | 13 | 04h | 15 | 5 | 0 | 0 | 0 | 0 | salta a 04h |
| 33 | `04h` | `LOAD BX, [081h]` | 14 | 06h | 15 | 0 | 0 | 0 | 0 | 0 | BX = M[081h] |
| 34 | `06h` | `CMP BX, 00h` | 15 | 08h | 15 | 0 | 1 | 0 | 0 | 0 | solo flags |
| 35 | `08h` | `JZ 16h` | 14 | 16h | 15 | 0 | 1 | 0 | 0 | 0 | ZF=1: salta a 16h |
| 36 | `16h` | `HLT` | 7 | 17h | 15 | 0 | 1 | 0 | 0 | 0 | fin |

Total: 36 instrucciones, 470 ciclos de reloj.
<!-- TRAZA:FIN -->

Otros ejemplos incluidos: `c = a + b` (el de la diapositiva *Conexión con
C++ y ASM*), mayor de dos números (`CMP` + `JC`), cuenta regresiva (`JNZ`) y
Fibonacci hasta desbordar 8 bits (`JC`; termina en 233).

### Programa 3 · Fallos de página y caché (#30)

Del catálogo: *Programa 3 · Fallos de página y caché (FIFO/LRU)*. Recorre
dos veces 8 páginas virtuales (el código en la 0 y datos en las páginas
1–6 y 8) con solo 7 marcos paginables, así que hay sustituciones. La página
4 se escribe (`STORE`), así que una de ellas vuelve al swap. Con FIFO, la
página del código, que entró la primera, también sale y hay que volver a
traerla. LRU la conserva porque se usa en cada búsqueda.

```asm
        MOV CX, 2          ; 00   dos vueltas
vuelta: LOAD AX, [020h]    ; 02   página 1
        LOAD BX, [021h]    ; 04   misma línea: L1D acierta
        LOAD AX, [040h]    ; 06   página 2
        LOAD AX, [060h]    ; 08   página 3
        STORE [080h], BX   ; 0A   página 4 (D = 1)
        LOAD AX, [0A0h]    ; 0C   página 5
        LOAD AX, [0C0h]    ; 0E   página 6: los 7 marcos llenos
        LOAD AX, [100h]    ; 10   página 8: hay que sustituir
        DEC CX             ; 12
        JNZ vuelta         ; 13
        HLT                ; 15
```

Datos: `020h` = 11h, `021h` = 22h, `040h` = 33h, `060h` = 44h,
`0A0h` = 55h, `0C0h` = 66h y `100h` = 77h. Al final, AX = 77h, BX = 22h,
CX = 0 y `M[080h]` = 22h.

**Accesos.** Cada `LOAD` o `STORE` hace 3 (opcode, operando y dato), `DEC`
1 y `JNZ` 2, así que una vuelta suma 27 accesos. Con `MOV CX, 2` (2) y `HLT`
(1) son 57 accesos, 57 traducciones: 41 búsquedas de instrucción, 14
lecturas de dato y 2 escrituras.

**Fallos de página** (marco libre de número más bajo; si no queda, la
víctima de la política):

| Vuelta | FIFO | LRU |
|---|---|---|
| 1 | P0–P6 entran en M0–M6 (7 fallos sin expulsión). P8 → M0, expulsa P0 (la más antigua). La búsqueda de `DEC` (`012h`) falla: P0 → M1, expulsa P1 | P0–P6 entran en M0–M6. P8 → M1, expulsa P1 (P0 se acaba de usar en la búsqueda) |
| 2 | P1 → M2 (sale P2), P2 → M3 (sale P3), P3 → M4 (sale P4, sucia: write-back), P4 → M5 (sale P5), P5 → M6 (sale P6), P6 → M0 (sale P8), P8 → M1 (sale P0) y otra vez P0 → M2 en `012h` (sale P1) | P1 → M2 (sale P2), P2 → M3 (sale P3), P3 → M4 (sale P4, sucia: write-back), P4 → M5 (sale P5), P5 → M6 (sale P6), P6 → M1 (sale P8), P8 → M2 (sale P1) |
| **Total** | **17 fallos, 10 expulsiones, 1 write-back** | **15 fallos, 8 expulsiones, 1 write-back** |

**Cachés** (aciertos/fallos; reglas de #22 y de la sección 4). Cada página
que entra en un marco invalida las líneas de ese marco, así que ningún
dato vuelve a encontrarse en L2:
- **L1I:** el código ocupa las líneas `00h`, `08h` y `10h`, y cada vuelta
  entra en las tres: 3 fallos por vuelta. Con FIFO, además, P8 entra en el
  marco del código, la línea `10h` se invalida y la búsqueda de `012h`
  falla de nuevo: 1 fallo más por vuelta. FIFO da **33/8** y LRU **35/6**
  sobre 41 búsquedas.
- **L1D:** 16 accesos (14 lecturas y 2 escrituras). Solo acierta `021h`,
  que va justo después de `020h` en la misma línea, una vez por vuelta:
  **2/14** con las dos políticas.
- **L2:** recibe cada fallo de L1 en lectura y cada escritura. Con FIFO,
  8 + 12 + 2 = 22; con LRU, 6 + 12 + 2 = 20. Ningún acceso acierta: las
  líneas de datos se invalidan al cambiar de marco, y la línea `00h` del
  código ya salió de L2 por LRU cuando el bucle vuelve. **0/22** y
  **0/20**.
- **RAM:** una línea leída por cada fallo de L2 en lectura (20 con FIFO y
  18 con LRU) y 2 bytes escritos (write-through).

| Tras LOAD | Fallos | Expulsiones | Write-back | L1I | L1D | L2 | RAM (líneas / bytes) |
|---|:---:|:---:|:---:|:---:|:---:|:---:|:---:|
| FIFO | 17 | 10 | 1 | 33/8 | 2/14 | 0/22 | 20 / 2 |
| LRU | 15 | 8 | 1 | 35/6 | 2/14 | 0/20 | 18 / 2 |

Cada medida empieza con LOAD: RESET conserva en el swap lo que escribió la
vuelta anterior y no repite los mismos datos de partida. La sección 30 de
`Verificar.ps1` carga el programa, lo ejecuta con cada política y compara
estos contadores, además de comprobar las reglas de los buses de #15 (0
infracciones).

---

## 8. Estructura del repositorio

| Carpeta o archivo | Contenido |
|---|---|
| [`SimuladorCPU8bits.xlsm`](SimuladorCPU8bits.xlsm) | El simulador (libro generado) |
| [`vba/`](vba) | El código VBA del libro |
| [`build/`](build) | Scripts que generan el libro a partir del código y lo prueban |
| [`docs/`](docs) | Manual de uso |
| [`imgs/`](imgs) | Logo del equipo y capturas usadas en la documentación |

El `.xlsm` se **genera** con scripts: así el diseño es reproducible y el
historial de Git muestra cambios legibles en texto.

```
build/
├── Layout.ps1             Mapa del sistema: zonas, regiones reservadas y cableado
├── Comprobar-Layout.ps1   Comprueba la geometría del mapa sin abrir Excel
├── Comprobar-Paleta.ps1   Compara la paleta con el logo y mide su contraste
├── Generar-Simulador.ps1  Construye el libro completo
├── Verificar.ps1          Batería de pruebas (ALU, ensamblador, programas)
├── Exportar-Doc.ps1       Regenera la tabla ISA y la traza de este README
├── Captura.ps1            Imagen PNG de una hoja o de un rango (para documentar)
├── Probar-Vba.ps1         Recarga solo el VBA sobre el libro ya generado
├── Diagnosticar-Vba.ps1   Localiza el módulo que rompe la compilación
├── Emitir-Svg.ps1         Vista previa SVG del mapa
├── Pdf-A-Png.ps1          Rasteriza un PDF (lo usa Captura.ps1)
└── Comun.ps1              Instancia de Excel propia y utilidades

vba/
├── ModISA.bas             ROM de decodificación: tabla de instrucciones
├── ModCPU.bas             Registros, flags y ALU
├── ModMemoria.bas         RAM de 256 B en 8 marcos: matriz e inspector
├── ModAcceso.bas          Interfaz de acceso de la CPU: MMU, caché y RAM
├── ModVirtual.bas         Memoria virtual de 512 B: swap, tabla de marcos, MMU, fallos de página y sus paneles
├── ModEnsamblador.bas     Ensamblador de dos pasadas y ejemplos
├── ModSecuenciador.bas    Control Unit: microprogramas y log
├── ModControl.bas         Micro-palabra: vector horizontal, palabra vertical, panel y Log
├── ModAnimacion.bas       Buses, dato viajero, paneles y velocidad
├── ModBus.bas             Bus externo y buffers tri-estado: ciclos, carriles, etiquetas e indicadores
├── ModCache.bas           Cachés L1I, L1D y L2: aciertos, fallos, contadores y sus paneles
├── ModVista.bas           Vistas del mapa y seguimiento de la acción
├── ModInterfaz.bas        Botones y API de pruebas
├── ModUtil.bas            Formatos, tiempos y textos
├── ModES.bas              E/S: teclado con su cola de 8 B (E0h–E7h), LCD 8×1 (E8h–EFh) y sus paneles
├── HojaSimulador.cls.txt  Eventos de la hoja (edición, inspector y teclado)
└── ThisWorkbook.cls.txt   Eventos del libro (estado inicial al abrir, cerrar sin guardar)
```

Cada módulo tiene una responsabilidad: lo nuevo del Segundo Parcial (buses
del sistema, caché, memoria virtual, E/S) se añade como módulos nuevos sin
rehacer los existentes. El cableado del diagrama es un grafo de datos
(`Layout.ps1`): un bus nuevo es una arista más, y las rutas entre
componentes se calculan solas.

---

## 9. Construir y probar

Requisitos: Excel para Windows y la opción *Confiar en el acceso al modelo de
objetos de proyectos de VBA* (Opciones → Centro de confianza → Configuración
de macros). Cierra el `.xlsm` antes de regenerarlo.

```powershell
powershell -ExecutionPolicy Bypass -File build\Generar-Simulador.ps1
powershell -ExecutionPolicy Bypass -File build\Verificar.ps1
powershell -ExecutionPolicy Bypass -File build\Exportar-Doc.ps1
```

`Verificar.ps1` comprueba 42 casos: flags de la ALU en los casos límite,
codificación y mensajes de error del ensamblador, y que los cinco ejemplos
lleguen a `HLT` con el resultado correcto en memoria. Si alguno falla,
termina con código de salida 1.

### Regla de integración del libro

`SimuladorCPU8bits.xlsm` es un archivo **generado y binario**: se construye
desde `vba/` y `build/`, y Git no puede combinar dos versiones distintas. Para
que el trabajo en paralelo no produzca conflictos, el equipo sigue esta
regla:

1. **Las ramas `feature/` y `bugfix/` solo llevan fuentes de texto**: `vba/`,
   `build/`, `docs/`, `imgs/` y este README. Nunca incluyen
   `SimuladorCPU8bits.xlsm`, así cada aporte se revisa como un diff legible.
2. **Para ver o probar una rama se genera una vista previa fuera del
   repositorio.** No se versiona:

   ```powershell
   powershell -ExecutionPolicy Bypass -File build\Generar-Simulador.ps1 -Salida "$env:TEMP\SimuladorCPU8bits-preview.xlsm"
   powershell -ExecutionPolicy Bypass -File build\Verificar.ps1 -Libro "$env:TEMP\SimuladorCPU8bits-preview.xlsm"
   ```

3. **Solo el integrador regenera el libro del repositorio.** Es Leonardo
   ([@Duranzzz](https://github.com/Duranzzz)) y lo hace al preparar cada
   versión. Abre `release/<versión>` desde `develop`, ejecuta
   `Generar-Simulador.ps1` y después `Verificar.ps1`. El libro entra en el
   commit solo si `Verificar.ps1` termina sin fallos. La rama `release` se
   integra en `main` y vuelve a `develop` mediante PR, así el libro de ambas
   ramas corresponde a sus fuentes en cada versión.
4. **Un conflicto en el `.xlsm` nunca se resuelve eligiendo una de las dos
   copias**: se regenera el libro desde las fuentes ya integradas.

Entre una versión y la siguiente, el `.xlsm` de `develop` corresponde a la
última versión publicada. Para probar lo último integrado, se genera una
vista previa (paso 2) desde `develop`.

---

## 10. Decisiones de diseño

- **La lámina como base, los nombres en inglés.** El diagrama respeta la
  disposición de la lámina de clase, pero los componentes y registros usan su
  nombre técnico en inglés (`MAR`, `MDR`, `Decoder`, `Sequencer`…); la tabla
  de arriba y la hoja Teoria dan la equivalencia con la lámina.
  En la lámina RDM es el registro de **direcciones** y RIM el de **datos**;
  el audio del vídeo los intercambia en algún momento, y aquí se sigue la
  diapositiva, coherente con `RDM ← C.P.` y `RIM ← M(RDM)`.
- **Bus interno de datos.** Con cuatro registros de propósito general, la ALU y
  el MDR, los buses punto a punto se volvían una maraña; el bus compartido es
  además el modelo de los diagramas del 8085/8086 de las diapositivas.
- **El PC se incrementa en la ALU**, como en la lámina, en dos ciclos: la
  ALU hace `INC` con Operand 1 = PC y Operand 2 = 1, y luego el resultado
  vuelve al PC desde la salida de la ALU (no desde `AX`, que es un registro
  del programador y se perdería). La operación no toca los flags: si no, un
  salto condicional leería el flag del incremento y no el de la instrucción
  anterior. El programa demostrativo tarda 470 ciclos (408 con un
  incrementador propio).
- **El operando se busca en DECODE** («preparar los operandos»), como los
  ciclos de lectura de operando del 8085 tras el ciclo de búsqueda del opcode.
- **`HLT = 00h`**: memoria vacía detiene la CPU.
- **Flags con semántica x86** (ver sección 2), porque el parcial pide una
  «x86 de 8 bits».
- **Estado en hojas ocultas**, no en variables de VBA: sobrevive a un
  reinicio del proyecto y permite enlazar el deslizador y la casilla.

### Jerarquía de caché (diseño de #22)

Diseño que implementan #23 (lógica) y #24 (paneles). Ocupa la etapa de
caché de la interfaz de acceso de #7: `AccesoTraducir` (MMU) →
`AccesoCacheLeer` / `AccesoCacheEscribir` → RAM.

**Tamaños.** Todas trabajan con líneas de 8 B:

| Caché | Líneas | Bytes | Organización | Recibe |
|---|:---:|:---:|---|---|
| L1I | 1 | 8 | una línea (totalmente asociativa trivial) | búsquedas de instrucción (`ACC_INSTR`: F2, D3) |
| L1D | 1 | 8 | una línea | lecturas de datos (`ACC_DATO`: E2 de `LOAD`) y escrituras (S1 de `STORE`) |
| L2 | 4 | 32 | totalmente asociativa, reemplazo LRU | los fallos de L1I y L1D |

**Direcciones físicas.** Las cachés están detrás de la MMU: usan la PA de
8 bits, así que dos páginas virtuales nunca comparten línea por error y el
contenido no depende de la página activa.

| Bits de la PA | 7–3 | 2–0 |
|---|---|---|
| Campo | etiqueta, 5 bits: el número de línea, `PA \ 8` | desplazamiento en la línea, 3 bits: `PA mod 8` |
| Bits 7–5 | el marco, `PA \ 32` (los 3 bits altos de la etiqueta) | |

Cada línea guarda **V** (válida), la **etiqueta** y sus **8 bytes**; las de
L2, además, su último uso para LRU. Hay acierto si `V = 1` y la etiqueta
coincide. Un marco de 32 B contiene 4 líneas: las de etiqueta
`marco × 4` a `marco × 4 + 3`.

**L2 totalmente asociativa con LRU.** Con solo 4 líneas, la alternativa de
4 conjuntos de correspondencia directa (índice = bits 4–3, etiqueta =
bits 7–5) choca en el caso más común: el código en `00h` y los datos en
`80h` caen en el mismo conjunto 0 y se expulsan uno a otro en cada
iteración. Totalmente asociativa, ese programa cabe entero en L2. LRU se
actualiza en cada acceso a L2 (lectura o escritura que acierta, o línea
cargada); los aciertos en L1 no pasan por L2, así que no la cambian.

**Escritura: write-through sin write-allocate.** Cada `STORE` escribe en la
RAM. Si la línea está en L1D, L1I o L2, se actualiza el byte en esa copia
(L1I incluida, por si el programa escribe sobre su código); si no está,
**no se carga** (no-write-allocate). Así ninguna línea queda «sucia»: la
RAM siempre tiene el valor vigente y descartar una línea nunca pierde datos.

**Inclusión e invalidación.**
- **Inclusiva:** toda línea de L1I o L1D está también en L2. Se mantiene
  porque los rellenos van RAM → L2 → L1, y cuando L2 expulsa una línea,
  la invalida también en L1I y L1D (*back-invalidation*).
- **Marco reutilizado:** cuando la paginación (#20) carga otra página en un
  marco, llama a `AccesoMarcoReemplazado(pfn)` (#7). La caché invalida en
  las tres las 4 líneas de ese marco (etiquetas `pfn × 4` a `pfn × 4 + 3`).
- **Escrituras que no pasan por la CPU:** la edición en vivo de la matriz
  escribe la RAM directamente, así que debe invalidar la línea de esa
  dirección en las tres cachés.
- **LOAD y RESET:** las tres quedan inválidas y los contadores a 0 (tabla de
  LOAD y RESET de la sección 4), desde `AccesoReiniciar`.

**E/S sin caché.** El marco 7 (`E0h`–`FFh`: cola de teclado, búfer del
LCD) no se cachea: un acceso con `PA ≥ E0h` va directo a la RAM, sin
buscar ni cargar líneas. Una cola que cambia sola (el teclado escribe en
ella) nunca puede quedar obsoleta en una caché. `IN` y `OUT` (#27) usan
además las líneas `IO_R` e `IO_W`, no la interfaz de memoria.

**Lectura (búsqueda de instrucción o `LOAD`):**

```mermaid
flowchart TD
    A["Lectura de PA<br/>(ACC_INSTR o ACC_DATO)"] --> B{"PA ≥ E0h?<br/>marco 7 de E/S"}
    B -- sí --> R["RAM directa<br/>(sin caché)"]
    B -- no --> C{"¿Acierto en L1?<br/>L1I si es instrucción, L1D si es dato"}
    C -- sí --> H1["Dato desde L1"]
    C -- no --> D{"¿Acierto en L2?"}
    D -- sí --> F1["Copiar la línea L2 → L1<br/>LRU de L2 al día"] --> H2["Dato desde L1"]
    D -- no --> V["Víctima de L2: una inválida<br/>o la LRU"]
    V --> BI["Si la víctima está en L1I o L1D,<br/>invalidarla allí (inclusión)"]
    BI --> F2["Cargar 8 B de la RAM en L2,<br/>después L2 → L1"] --> H3["Dato desde L1"]
```

**Escritura (`STORE`):**

```mermaid
flowchart TD
    A["Escritura de v en PA"] --> B{"PA ≥ E0h?"}
    B -- sí --> R["RAM directa<br/>(sin caché)"]
    B -- no --> C["En L1D, L1I y L2: si la línea está,<br/>escribir el byte (L2: LRU al día)"]
    C --> M["Escribir siempre en la RAM<br/>(write-through)"]
    M --> N["Si no estaba en ninguna,<br/>no se carga (no-write-allocate)"]
```

**Contadores** (los muestra #24): aciertos y fallos de L1I, L1D y L2, tasa
de aciertos de cada una, líneas cargadas desde la RAM y escrituras en la
RAM.

**Traza a mano para #23.** Empieza en frío, con las tres cachés inválidas.
`I` = búsqueda de instrucción, `D` = lectura de dato y `W` = escritura.
Cada línea se nombra por su dirección inicial, y entre paréntesis va su
etiqueta. El número tras `@` es el paso de su último uso en L2.

| # | Acceso | L1I | L1D | L2 | RAM | Estado de L2 después | L1I / L1D después |
|---:|---|---|---|---|---|---|---|
| 1 | `I 00h` | fallo | — | fallo | lee línea `00h` | `00h`@1 | `00h` / — |
| 2 | `D 80h` | — | fallo | fallo | lee línea `80h` | `00h`@1, `80h`@2 | `00h` / `80h` |
| 3 | `W 81h` | — | acierto: escribe | acierto: escribe | escribe `81h` | `00h`@1, `80h`@3 | `00h` / `80h` |
| 4 | `I 01h` | acierto | — | — | — | igual | `00h` / `80h` |
| 5 | `D 88h` | — | fallo | fallo | lee línea `88h` | `00h`@1, `80h`@3, `88h`@5 | `00h` / `88h` |
| 6 | `W 90h` | — | fallo | fallo, no se carga | escribe `90h` | igual | `00h` / `88h` |
| 7 | `D 81h` | — | fallo | acierto: el valor escrito en el paso 3 | — | `00h`@1, `80h`@7, `88h`@5 | `00h` / `80h` |
| 8 | `D 98h` | — | fallo | fallo | lee línea `98h` | `00h`@1, `80h`@7, `88h`@5, `98h`@8 (llena) | `00h` / `98h` |
| 9 | `D A0h` | — | fallo | fallo; víctima LRU `00h`, que se invalida también en L1I | lee línea `A0h` | `A0h`@9, `80h`@7, `88h`@5, `98h`@8 | — / `A0h` |
| 10 | `I 02h` | fallo (invalidada en el paso 9) | — | fallo; víctima LRU `88h` | lee línea `00h` | `A0h`@9, `80h`@7, `00h`@10, `98h`@8 | `00h` / `A0h` |

Etiquetas: `00h` → `00h`, `80h` → `10h`, `88h` → `11h`, `90h` → `12h`,
`98h` → `13h`, `A0h` → `14h`.

Después del paso 10, la paginación reutiliza el **marco 4** (`80h`–`9Fh`,
etiquetas `10h`–`13h`) y llama a `AccesoMarcoReemplazado(4)`. Se invalidan
las líneas `80h` y `98h` de L2, y L2 queda con `A0h` y `00h`. L1I (`00h`,
marco 0) y L1D (`A0h`, marco 5) siguen válidas.

| Totales de la traza | Aciertos | Fallos |
|---|:---:|:---:|
| L1I (3 accesos) | 1 | 2 |
| L1D (7 accesos: 5 lecturas y 2 escrituras) | 1 | 6 |
| L2 (9 accesos) | 2 | 7 |
| RAM | 6 líneas leídas (48 B) y 2 bytes escritos | |

**Implementación (#23).** `ModCache` es la etapa de caché de la interfaz de
acceso: `AccesoCacheLeer` y `AccesoCacheEscribir` llaman a `CacheLeer` y
`CacheEscribir` con la PA, y el gancho `AccesoMarcoReemplazado` a
`CacheInvalidarMarco`. La traza de arriba se reproduce tal cual en la
sección 16 de `Verificar.ps1`.
- **Estado:** en la hoja oculta `_Cache`, una fila por línea (V, etiqueta,
  último uso y 8 bytes) y los contadores. El último uso de L2 se mide en
  accesos desde LOAD o RESET, como los pasos de la traza.
- **El dato sale siempre de L1** tras un acierto o un relleno, y la RAM
  siempre tiene el valor vigente (write-through).
- **Edición en vivo:** escribir un byte en la matriz invalida su línea en
  las tres cachés (`CacheInvalidarDireccion`), porque esa escritura no pasa
  por la CPU.
- **Para #24 y #13:** `CacheFuente` dice quién atendió el último acceso
  (`L1I`, `L1D`, `L2`, `RAM` o `E/S`), `CacheUltimo` lo resume
  (`D 81h: L1D MISS, L2 HIT → L2`) y hay consultas por nivel y por línea:
  `CacheAciertos`, `CacheFallos`, `CacheLineasLeidas`, `CacheBytesEscritos`,
  `CacheContadores`, `CacheValida`, `CacheEtiqueta`, `CacheByte`,
  `CacheUltimoUso`, `CacheLinea` y `CacheEstado`.

Notas técnicas para quien toque el código:

- En VBA toda declaración de nivel de módulo (`Const`, `Type`, `Dim`) va
  **antes del primer procedimiento**; si no, VBA da *Variable not defined* y
  no compila nada.
- VBA no distingue mayúsculas: un parámetro llamado `t` tapa la función `T()`
  de `ModUtil`.
- Los `.bas` se mantienen en ASCII (la importación los pasa a la página de
  códigos ANSI); los textos con tilde usan `T("direcci~on")`.
- Los `.ps1` con tildes se guardan en UTF-8 **con BOM** (PowerShell 5.1).
- En PowerShell, `[Math]::Min(255, 0.7)` devuelve `1` (elige la sobrecarga
  entera) y dentro de `@(...)` la coma liga más fuerte que la suma.

---

## 11. Gestión del proyecto

Las tareas están en el [tablero Kanban](https://github.com/users/Duranzzz/projects/7)
de GitHub Projects, con cinco columnas: *Backlog*, *To Do*, *In Progress*,
*In Review / Testing* y *Done*. Cada tarea es un issue con descripción,
objetivo, criterios de aceptación, responsable y fecha.

El desarrollo sigue Gitflow: `main` guarda las entregas, `develop` integra el
trabajo y cada tarea se desarrolla en su propia rama `feature/…`, que vuelve
a `develop` mediante un Pull Request revisado. Los commits siguen el formato
`tipo(ámbito): descripción`.

---

## 12. Identidad del equipo

<p align="center"><img src="imgs/logo.jpeg" alt="Logo de «En mi compu sí le daba»: un chip de 8 × 8 celdas con una marca de verificación verde" width="260"></p>

**«En mi compu sí le daba»**: Leonardo (`Duranzzz`), Luna (`Luugallego17`)
y Belén (`belenmejia07`).

- **Nombre:** se escribe siempre así, con tilde en «sí»; dentro de una frase
  va entre comillas latinas.
- **Logo:** [`imgs/logo.jpeg`](imgs/logo.jpeg), un chip con una matriz de
  8 × 8 bits, una marca de verificación en verde y el cursor de memoria en
  ámbar. Se usa entero y sobre su propio fondo oscuro, sin recortarlo,
  deformarlo ni cambiarle los colores. Lleva alrededor un margen libre de al
  menos el 10 % de su ancho, y se coloca a 2,5 cm (unos 100 px) de ancho o
  más para que el nombre se lea.

### Paleta

Colores tomados del logo. `build/Comprobar-Paleta.ps1` los compara con sus
píxeles y mide su contraste.

| Color | Hex | En el logo | Papel |
|---|---|---|---|
| Fondo | `#0E1B14` | Fondo | Banda de cabecera, portadas y áreas de título oscuras; texto sobre fondos claros |
| Verde | `#2DA865` | Marca de verificación y «SÍ LE DABA» | Acento: palabras clave, estado correcto, botones |
| Ámbar | `#E1A744` | Cursor de memoria | Resaltado puntual: lo seleccionado o lo que acaba de cambiar |
| Crema | `#EDEBDE` | «EN MI COMPU» | Texto principal sobre oscuro; fondo claro alternativo |
| Gris | `#BCBEB1` | Patillas del chip | Texto secundario sobre oscuro |
| Rejilla | `#233029` | — | Líneas, separadores y paneles sobre oscuro; nunca texto |

Fondo, verde, crema y gris coinciden con los píxeles del logo con una
diferencia de 1 o menos por canal. El cursor ámbar es un trazo de 4 px que el
JPEG suaviza: mide `#E9AB44`, a 8 del valor acordado, una diferencia que no
se aprecia. La rejilla no es un trazo del logo: es el fondo aclarado `15h`
en cada canal, para trazar líneas que se ven sin competir con el texto.

### Dónde se aplica

| Pieza | Cómo | Tarea |
|---|---|---|
| Hoja *Simulador* | Banda de cabecera en fondo, con el logo y el nombre en crema. El mapa, la matriz, el editor y el log siguen claros | #31 |
| README | Esta sección: nombre, logo y paleta | #37 |
| Documento | Portada oscura con el logo. Cuerpo claro: texto en fondo sobre blanco y acentos en verde de 18 pt o más | #39 |
| Diapositivas | Tema claro. Portada y separadores de sección con la banda oscura | #40 |

### Reglas de uso

1. **Legibilidad en el proyector:** la zona de simulación queda clara. La
   paleta oscura se limita a la banda de cabecera y a las áreas de título.
2. **Sobre fondo oscuro** (fondo o rejilla): el texto va en crema, el
   secundario en gris, y el verde y el ámbar sirven para destacar.
3. **Sobre fondo claro** (blanco o crema): el texto va en `#0E1B14`. El
   verde solo vale en texto grande (18 pt, o 14 pt en negrita) y sobre
   blanco. El ámbar y el gris nunca se usan como texto sobre claro.
4. **Sobre un relleno** verde, ámbar o gris, el texto va en `#0E1B14`, nunca
   en crema ni en blanco.
5. **El verde y el ámbar contrastan poco entre sí** (1,42:1) y se confunden
   con algunos tipos de daltonismo. Un estado nunca se distingue solo por
   ese par de colores: lleva también texto o un símbolo.
6. **La paleta no sustituye los colores funcionales del simulador:** los
   buses (azul, verde y morado), el naranja de la ruta activa y el ámbar del
   registro que cambia tienen significado y siguen la leyenda del mapa.

### Contraste medido (WCAG 2.x)

Mínimos: 4,5:1 para texto normal y 3:1 para texto grande.

| Texto | Fondo | Contraste | Nivel | Uso permitido |
|---|---|:---:|:---:|---|
| Crema | Fondo | 14,79:1 | AAA | Texto normal |
| Gris | Fondo | 9,40:1 | AAA | Texto normal |
| Verde | Fondo | 5,82:1 | AA | Texto normal |
| Ámbar | Fondo | 8,28:1 | AAA | Texto normal |
| Crema | Rejilla | 11,49:1 | AAA | Texto normal |
| Gris | Rejilla | 7,30:1 | AAA | Texto normal |
| Verde | Rejilla | 4,52:1 | AA | Texto normal |
| Ámbar | Rejilla | 6,43:1 | AA | Texto normal |
| Fondo | Blanco | 17,71:1 | AAA | Texto normal |
| Fondo | Crema | 14,79:1 | AAA | Texto normal |
| Fondo | Verde | 5,82:1 | AA | Texto normal |
| Fondo | Ámbar | 8,28:1 | AAA | Texto normal |
| Fondo | Gris | 9,40:1 | AAA | Texto normal |
| Verde | Blanco | 3,04:1 | AA grande | Solo texto grande |

No se usan como texto: verde sobre crema (2,54:1), ámbar sobre blanco
(2,14:1), ámbar sobre crema (1,79:1), gris sobre blanco (1,89:1), gris sobre
crema (1,57:1), crema sobre verde (2,54:1), blanco sobre verde (3,04:1),
crema sobre ámbar (1,79:1) y rejilla sobre fondo (1,29:1).

```powershell
powershell -ExecutionPolicy Bypass -File build\Comprobar-Paleta.ps1
```

---

**Bibliografía**

- Alcalde Lancharro, E., y García López, M. *Informática básica*. McGraw-Hill.
- Filippi, J. (2020, 15 de junio). *2 Estructura de un computador Ciclo de
  Instrucción Ej1* [Video]. YouTube. https://www.youtube.com/watch?v=q4MAxVeNny4
- Diapositivas de la materia: *Ciclos del CPU*, *Hitos y Registros* y
  *Componentes*.
