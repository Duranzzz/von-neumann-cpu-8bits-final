# Simulador de CPU de 8 bits y Memoria Principal

**Español** · [English](README_EN.md)

Simulador interactivo y visual, en **Excel + VBA**, de una computadora Von
Neumann de 8 bits: una CPU con un conjunto de instrucciones tipo x86
simplificado, buses del sistema con buffers tri-estado y micro-palabra de
control, memoria virtual paginada, caché de dos niveles y periféricos de
entrada/salida (teclado y pantalla LCD 8×1).

Proyecto integrador del **Examen Final de Arquitectura de Computadoras
(SIS-131)**, Universidad Católica Boliviana «San Pablo», Sede Santa Cruz,
semestre II-2026, cátedra del Ing. Paulo César Loayza Carrasco. El Final
consolida en un solo libro el simulador de los dos parciales, sin la deuda
técnica que arrastraban, y le añade un editor CRUD de programas, el
direccionamiento indirecto por BX, la política de reemplazo Reloj y la
lámpara FAULT. Alrededor del libro están el portal bilingüe en GitHub Pages,
la biblioteca de cápsulas de video con subtítulos en español e inglés, que se
publica por tandas, y un módulo de computación cuántica en Python con Qiskit.

**Historia.** El Primer Parcial construyó la CPU, el ensamblador y una RAM de
256 bytes. El Segundo Parcial añadió los buses con buffers tri-estado, la
micro-palabra de control, la memoria virtual paginada, las cachés y la E/S, y
se entregó como v2.2.0. La v2.3.0 cerró sus pendientes antes del Final.

| | |
|---|---|
| **Portal** | [duranzzz.github.io/von-neumann-cpu-8bits-final](https://duranzzz.github.io/von-neumann-cpu-8bits-final/), en español e inglés |
| **Descarga directa** | [`SimuladorCPU8bits.xlsm`](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/releases/latest/download/SimuladorCPU8bits.xlsm), de la última versión (ver [Descargar y abrir](#2-descargar-y-abrir)) |
| **Manual de uso** | [`docs/MANUAL.md`](docs/MANUAL.md) |
| **Tablero Kanban** | [Project 9 en GitHub Projects](https://github.com/users/Duranzzz/projects/9) |
| **Módulo cuántico** | [`cuantica/`](cuantica/README.md): el estado de Bell con Qiskit, con su [teoría](docs/cuantica/TEORIA.md) y su [hardware](docs/cuantica/HARDWARE.md) |
| **Diapositivas de la defensa** | [Abrir en el portal](https://duranzzz.github.io/von-neumann-cpu-8bits-final/docs/Defensa-Final.html), en español e inglés. [`docs/Defensa-Final.html`](docs/Defensa-Final.html) también se abre sin conexión desde una copia del repositorio |
| **Licencia** | [MIT](LICENSE) para el código y la documentación; las marcas, el logo y las fotos, en [`NOTICE.md`](NOTICE.md) |
| **Equipo** | «En mi compu sí le daba» |

---

## Contenido

1. [Equipo y responsabilidades](#1-equipo-y-responsabilidades)
2. [Descargar y abrir](#2-descargar-y-abrir)
3. [Uso](#3-uso)
4. [Arquitectura](#4-arquitectura)
5. [Ciclo de instrucción y micro-palabra](#5-ciclo-de-instrucción-y-micro-palabra)
6. [Memoria virtual](#6-memoria-virtual)
7. [Jerarquía de caché](#7-jerarquía-de-caché)
8. [Entrada/salida](#8-entradasalida)
9. [Conjunto de instrucciones (ISA)](#9-conjunto-de-instrucciones-isa)
10. [Ensamblador](#10-ensamblador)
11. [Programas del catálogo y trazas](#11-programas-del-catálogo-y-trazas)
12. [Consola del sistema](#12-consola-del-sistema)
13. [Construir y probar](#13-construir-y-probar)
14. [Gestión del proyecto](#14-gestión-del-proyecto)
15. [Decisiones de diseño](#15-decisiones-de-diseño)
16. [Identidad del equipo](#16-identidad-del-equipo)
17. [Bibliografía](#17-bibliografía)

---

## 1. Equipo y responsabilidades

<p align="center"><img src="assets/branding/team-logo.jpeg" alt="Logo de «En mi compu sí le daba»: un chip de 8 × 8 celdas con una marca de verificación verde" width="200"></p>

<p align="center"><a href="https://www.ucb.edu.bo/"><picture><source media="(prefers-color-scheme: dark)" srcset="assets/branding/ucb-horizontal-oscuro.png"><img src="assets/branding/ucb-horizontal-claro.png" alt="Universidad Católica Boliviana San Pablo" width="239"></picture></a></p>

Identidad institucional UCB: variante oficial del 60 aniversario sobre claro y logo blanco sobre oscuro. [Fuentes y normas de uso](assets/branding/README.md).

**En el Segundo Parcial:**

| Integrante | GitHub | Responsabilidades (tareas asignadas en el tablero) |
|---|---|---|
| Leonardo Durán | [@Duranzzz](https://github.com/Duranzzz) | Ramas y reglas del repositorio, integración y versiones del libro; diseño y recodificación de la ISA de cuatro registros; registros CX y DX; interfaz de acceso a memoria y direcciones de 9 bits; bus externo, buffers tri-estado, micro-palabra y reglas de los buses; batería de pruebas, defensa y publicación final |
| Luna Gallego | [@Luugallego17](https://github.com/Luugallego17) | Paleta e identidad; formato de direcciones virtuales y mapa de memoria; mapa del sistema en la hoja; swap, marcos, tabla de marcos, MMU, fallos de página con FIFO/LRU y cargador virtual; RESET con write-back; programa 3; botones de formato y pulido de la matriz; legibilidad de las vistas; este README |
| Belén Mejía | [@belenmejia07](https://github.com/belenmejia07) | Diseño e implementación de las cachés L1I, L1D y L2 y sus paneles; teclado, LCD e instrucciones IN/OUT; catálogo de programas, programas 1 y 2 y consola del sistema; hoja Log y hoja Teoria; limpieza de nombres VBA y orden de las pruebas; manual de uso y documento del proyecto |

**En el Examen Final** (tarjetas del [Project 9](https://github.com/users/Duranzzz/projects/9)):

| Integrante | Tarjetas de las que es responsable |
|---|---|
| Leonardo Durán | Verificación del dato viajero, CLK y RESET en el bus de control y la versión base v2.3.0; editor CRUD del catálogo; direccionamiento indirecto por BX; política Reloj; repositorio público y licencia; capítulo de teoría cuántica; cápsulas de los pares 2 y 6 y práctica de GitHub Projects y Git; versión final del libro |
| Luna Gallego | Tabla de marcos interactiva, distinción de código y datos en la matriz y casillas de aceptación del Segundo Parcial; banda del libro para el Final; capturas de los manuales; README y manuales del Final; portal; galería de cápsulas; cápsulas de los pares 1 y 4 y teoría de Kanban y Gitflow; capítulo de hardware cuántico |
| Belén Mejía | Tablas generadas en inglés, coherencia de la documentación y CI con selección de secciones; programa 1 con `DEC CX` y `JNZ`; lámpara FAULT; ecuaciones de la micro-palabra; perfiles del equipo y página cuántica del portal; formato de las cápsulas; cápsulas de los pares 3, 5 y 8; módulo Qiskit del estado de Bell; diapositivas de la defensa |

El equipo está formado por Leonardo, Luna y Belén. Cada tarea tiene un
integrante responsable y cada pull request se asigna a otro integrante para
su revisión ([Gestión del proyecto](#14-gestión-del-proyecto)).

---

## 2. Descargar y abrir

1. Descarga **`SimuladorCPU8bits.xlsm`** con el
   [enlace directo](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/releases/latest/download/SimuladorCPU8bits.xlsm),
   que siempre lleva al libro de la última versión. Las anteriores, con sus
   notas, están en [Releases](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/releases).
2. **Desbloquéalo antes de abrirlo.** Haz clic derecho en el archivo descargado
   del enlace anterior, abre **Propiedades**, marca **Desbloquear** y pulsa
   **Aceptar**.

   ![Propiedades de Windows con la casilla Desbloquear marcada](docs/img/instalacion-1-desbloquear.png)

   Si Excel muestra la barra roja *Riesgo de seguridad*, cierra el libro y
   repite el desbloqueo.

   ![Aviso rojo Riesgo de seguridad de Excel que indica que las macros están bloqueadas](docs/img/instalacion-2-riesgo.png)
3. Ábrelo con **Excel de escritorio para Windows**. Si aparece *Vista
   protegida*, pulsa **Habilitar edición**.

   ![Barra Vista protegida de Excel con el botón Habilitar edición](docs/img/instalacion-3-vista-protegida.png)

   Pulsa **Habilitar contenido** en la barra amarilla. Sin macros, el mapa
   se ve y los botones quedan inactivos. Excel para la web no ejecuta VBA.

   ![Barra amarilla de Excel con el botón Habilitar contenido](docs/img/instalacion-4-habilitar-contenido.png)
4. El libro siempre abre en su estado inicial: registros a cero, log vacío y
   el programa elegido ya cargado. Al cerrarlo no pregunta si guardar; para
   conservar un programa propio, ponle nombre en **Save as** y pulsa **Save**
   en el catálogo (guarda el libro), o usa **Ctrl+S**.

---

## 3. Uso

La hoja **Simulador** es un mapa plano del sistema. Arriba a la izquierda
están los mandos y, debajo, el **editor de ensamblador**; a la derecha, el
mapa: el disco (catálogo y swap), la MMU, la CPU, la traza, el bus externo y,
abajo, la RAM, las cachés y la E/S. Las hojas **Log** y **Teoria** son de
consulta. El [manual de uso](docs/MANUAL.md) explica cada control con más
detalle.

![El mapa completo de la hoja Simulador con el ejemplo 1 a mitad de camino: arriba la banda del equipo, los mandos con el editor, el disco, la MMU, la CPU y la traza; en medio el bus externo; abajo la RAM, las cachés y la entrada/salida](docs/img/vista-todo.png)

### Programa y ejecución

1. Elige un programa en el **catálogo** del disco (un clic en su fila o el
   desplegable **Program**) y pulsa **Load**, o escribe el tuyo en la
   columna *Código* del editor y pulsa **LOAD**. **Assemble & Run**, en el
   catálogo, ensambla el editor, lo carga y arranca RUN con un solo clic.
2. El programa se ensambla y se escribe en las **páginas virtuales** del
   swap. La RAM empieza vacía: la primera búsqueda provoca un fallo de página
   que trae la página 0 a un marco. Si hay un error, la línea se marca en rojo
   y el mensaje aparece bajo el editor.
3. Ejecuta:

| Botón | Qué hace |
|---|---|
| **STEP** | Una micro-operación (un ciclo de reloj). |
| **STEP INSTR** | Termina la instrucción en curso. |
| **RUN ▶** | Ejecución continua hasta `HLT` (o hasta PAUSE). |
| **PAUSE ‖** | Detiene RUN al acabar la micro-operación en curso. |
| **↺ RESET** | Registros y PC a cero; las páginas modificadas vuelven al swap y los marcos 0–6 quedan a `00h` (ver [LOAD y RESET](#load-y-reset)). |
| **Power** | Junto al título: enciende o apaga el simulador (verde *ON*, gris *OFF*). Apagado, los mandos que cambian la CPU no hacen nada (ver [LOAD y RESET](#load-y-reset)). |

4. **Velocidad y animación:** el deslizador va de 1 (lento) a 10 (máximo).
   Con **Animar datos** el dato viaja por los buses; sin animar, RUN solo
   ilumina rutas y registros y va mucho más rápido.

![Los mandos (Power, LOAD, STEP, STEP INSTR, RUN, PAUSE, RESET, la velocidad, Animar datos y los botones de vista), el editor con el ejemplo 1 y, a la derecha, el catálogo de programas](docs/img/crud-catalogo.png)

### Qué se ve mientras corre

- La **línea amarilla del editor** es la instrucción en ejecución; el
  **indicador de fases** y la lista **Microprogram** marcan la
  micro-operación actual, y el panel **Control word** su micro-palabra.
- La lámpara **FAULT**, bajo el reloj de la Unidad de Control, se enciende
  en rojo si un fallo detiene la CPU: opcode inválido, E/S sin dispositivo,
  el PC más allá de `FFh`, un dato ejecutado, un acceso al marco 7 o una
  colisión de buses. Dice la causa y la dirección, rodea la celda en la
  matriz y añade una fila `FAULT` al log; RESET, LOAD y Power la apagan
  ([manual, apartado 13](docs/MANUAL.md#13-mensajes-de-error)).
- Los buses tienen el color de su tipo (**azul** direcciones, **celeste**
  dirección virtual, **verde** datos, **morado** control). La ruta activa se
  ilumina en **naranja** y cada carril del bus externo muestra su valor.
- Junto a cada componente, su **buffer tri-estado**: el valor si pone el dato
  en el bus, `Ld` si lo carga y `Z` si está desconectado.
- El panel de la **MMU** muestra cada traducción; la **tabla de marcos** y el
  **swap**, qué página está en qué marco.
- El panel **Byte trace**, bajo el disco, sigue la tecla que lee `IN` hasta
  el swap: registro, `STORE`, RAM, página sucia y write-back (programa 5,
  [sección 11](#11-programas-del-catálogo-y-trazas)).
- Los paneles **L1I**, **L1D** y **L2** muestran `HIT` o `MISS`, sus líneas y
  la tasa de aciertos; debajo, **Cache path** da el camino real de cada
  acceso (programa 6, [sección 11](#11-programas-del-catálogo-y-trazas)).
- La **matriz de la RAM** (8 marcos de 32 bytes) separa el código de los
  datos: azul = opcode, azul claro = operando, verde = dato; lo libre
  conserva el tinte de su marco. Borde azul grueso = PC, amarillo = última
  celda leída, salmón = última escrita.
- El **log** (junto a la CPU, y completo en la hoja `Log`) lista cada
  micro-operación con los registros, la micro-palabra en hex, binario y
  vertical.

![Vista CPU con el ejemplo 1 en la micro-operación D5: la lista Microprogram, la Unidad de Control con la lámpara FAULT apagada, la ALU, los registros, el bus interno y, a la derecha, el log y la narración](docs/img/vista-cpu.png)

![Vista CPU tras el FAULT DATO de un programa sin HLT: la lámpara roja con «Fetched data at 02h», la narración y la fila FAULT arriba del log](docs/img/fault-lampara.png)

### Matriz, inspector y edición en vivo

- Selecciona una celda de la matriz para verla en el **inspector**: dirección
  física y virtual, marco y desplazamiento, y el byte en hexadecimal,
  binario, decimal y como instrucción.
- Los rótulos **Hexadecimal**, **Binario**, **Decimal** y **Mnemónico** del
  inspector son botones: pasan **toda la matriz** a ese formato. LOAD y
  RESET la devuelven a hexadecimal.
- Escribe un byte en una celda (`3F`, `#63` en decimal, `00111111b` en
  binario, `0x3F`) para cambiar un dato o una instrucción sin reensamblar;
  la línea de caché de esa dirección se invalida.

![Vista Memoria: la matriz de la RAM en hexadecimal con el ejemplo 1, el código en azul, los datos en verde y el borde del PC](docs/img/memoria-hex.png)

### Navegación y lectura

- Los botones **Todo**, **CPU**, **Memoria**, **Disco**, **E/S** y **Demo**
  ajustan el zoom y el desplazamiento a cada zona; **Todo** es una vista general para
  orientarse. El zoom se calcula con el tamaño de la ventana de Excel.
- **Memoria** encuadra solo la matriz de la RAM (la de 16 × 16 bytes) y la
  acerca todo lo que quepa, hasta el 400 % de Excel. En un monitor de
  1360×768 con Excel maximizado y la cinta visible abrió al 130 %: el
  hexadecimal y el decimal se leen a unos 12 pt, y el binario y el
  mnemónico, en dos líneas por casilla, a unos 6 pt, pequeños pero
  legibles. Las vistas generales quedan por debajo del 100 % (en ese monitor,
  Todo 35 %, CPU 65 %, Disco 51 % y E/S 65 %, que llega hasta el teclado en
  pantalla); en otras pantallas los zooms serán otros.
- **Demo** es la vista recomendada para seguir STEP a STEP. Divide la ventana
  en dos paneles: a la izquierda, la Unidad de Control (reloj, Sequencer y
  palabra de control); a la derecha, las 18 últimas líneas del log. Encima
  van STEP, STEP INSTR y Vista CPU. En ese monitor abrió al 121 %, con el log
  a unos 10 pt y la palabra en hexadecimal a unos 8 pt. **Vista CPU** quita
  la división para enseñar registros y buses. Detalle en el
  [manual](docs/MANUAL.md#vista-recomendada-para-la-demostración-demo).
- Con **Seguir la acción** marcado, el mapa se desplaza solo a la ruta que se
  ilumina, sin cambiar el zoom.
- Para leer los textos pequeños de un panel, acerca el zoom de Excel en esa
  zona; la hoja no tiene paneles inmovilizados.

![Vista Demo: a la izquierda la Unidad de Control con el reloj en T 23, el Decoder, el IR, el PC y la palabra de control; a la derecha el log, con la micro-operación más reciente arriba](docs/img/vista-demo.png)

### Catálogo, teclado, LCD y consola

- **Catálogo** (disco), un editor CRUD completo:
  - **New** vacía el editor y el nombre.
  - **Open** copia el programa elegido al editor y pone su nombre en
    *Save as*.
  - **Save** guarda el editor con ese nombre, también encima de un ejemplo
    del libro.
  - **Delete** quita el programa elegido.
  - **Restore examples** devuelve los 11 ejemplos originales.
  - **Verify** ensambla sin cargar, **Load** carga el elegido y
    **Assemble & Run** carga el editor y lo ejecuta.

  Reemplazar y borrar preguntan antes en la propia hoja, con **Confirm** y
  **Cancel** ([sección 11](#editor-crud-del-catálogo)).
- **Teclado:** escribe en la celda *Type* y pulsa Enter, o haz clic en el
  **teclado en pantalla** (bajo el LCD y la consola: letras, cifras, `,` `.`
  `-` y **Space**, con **Caps**, **Shift** y **Backspace**); cada carácter
  entra en la cola de 8 bytes (`E0h`–`E7h`) que lee `IN`.
- **LCD 8×1:** muestra el búfer de video `E8h`–`EFh` que escribe `OUT`.
- **Consola del sistema** (junto al teclado): órdenes en español con alias en
  inglés para cargar, ejecutar y consultar el estado
  ([sección 12](#12-consola-del-sistema)).

![Vista E/S tras el programa 2 con «HOLA CPU» en la cola: el teclado, el LCD mostrando HOLA CPU, la consola con unas órdenes y el teclado en pantalla](docs/img/vista-es.png)

---

## 4. Arquitectura

La CPU tiene **un solo núcleo** y una arquitectura Von Neumann pura: el
código y los datos comparten la memoria y los buses. Ejecuta **un programa,
un proceso y un hilo**: LOAD sustituye al programa cargado y RUN lo ejecuta
en un único bucle, micro-operación a micro-operación.

```mermaid
flowchart TB
    subgraph CPU["CPU"]
        direction LR
        subgraph UC["Control Unit"]
            CLK["Clock"] --> SEC["Sequencer"]
            IR["IR"] --> DEC["Decoder"] --> SEC
            SEC --> CW["Control word"]
            PC["PC"]
        end
        subgraph UAL["Arithmetic Logic Unit"]
            TMP["TMP1 · TMP2"] --> ALU{{"ALU"}}
            ALU --> FLG["Flags ZF CF SF OF"]
            REG["AX · BX · CX · DX"]
        end
        BUSI(("Bus interno<br/>de datos"))
        MAR["MAR"]
        MDR["MDR"]
        PC <--> BUSI
        IR <--> BUSI
        REG <--> BUSI
        ALU --> BUSI
        BUSI --> TMP
        MDR <--> BUSI
        PC -- "camino de direcciones" --> MAR
        IR -- "camino de direcciones" --> MAR
        REG -- "BX con [BX]: camino de direcciones" --> MAR
    end
    subgraph BUSX["Bus externo"]
        VA["Dirección virtual · 9 bits"]
        PA["Direcciones · física o puerto"]
        DAT["Datos · lectura y escritura"]
        CTL["Control · MEM_R MEM_W IO_R IO_W CLK RST"]
    end
    MAR --> VA --> MMU["MMU<br/>tabla de marcos"]
    MMU --> PA
    CW --> CTL
    MDR <--> DAT
    PA --> CACHE["Cachés L1I · L1D · L2"]
    CACHE <--> RAM[("RAM 256 B<br/>8 marcos de 32 B")]
    DAT <--> CACHE
    MMU <-->|"fallo de página"| SWAP[("Disco: swap 512 B<br/>catálogo de programas")]
    PA --> ES["E/S: teclado E0h–E7h<br/>LCD E8h–EFh"]
    DAT <--> ES
    CONS["Consola del sistema"] -. "TECLA" .-> ES
```

| Lámina | Simulador | Función |
|---|---|---|
| C.P. | **PC** | Dirección de la siguiente instrucción (8 bits). |
| R.I. | **IR** | Opcode + operando de la instrucción en curso. |
| RDM | **MAR** | Dirección (virtual, 9 bits) de la celda que se lee o escribe. |
| RIM | **MDR** | Dato leído de la memoria o por escribir en ella. |
| Acumulador | **AX** (Accumulator) | Registro de propósito general (8 bits). |
| — | **BX**, **CX** (Counter), **DX** (Data) | Registros de propósito general; en x86, CX cuenta los bucles y DX lleva los datos de E/S. |
| REN1, REN2 | **TMP1, TMP2** | Registros temporales de entrada de la ALU. |
| C.OP. | **ALU** + **Operation** | El circuito que opera; el Sequencer le dice qué hacer (`ADD`, `SUB`, `INC`, `DEC`, `AND`, `OR`, `XOR`, `NOT`). |
| — | **Op 1, Op 2** | Selectores de operando: Op 1 elige TMP1 o el PC; Op 2, TMP2 o la constante 1. |
| R. Estado | **Flags** (Status Register) | `ZF`, `CF`, `SF` y `OF`, actualizados por la ALU. |
| Decodificador, Secuenciador | **Decoder, Sequencer** | Forman la Control Unit: interpretan el opcode y emiten la micro-palabra. |

**Flags** (semántica x86):

| Flag | Se activa cuando | Ejemplo |
|---|---|---|
| `ZF` cero | el resultado es 0 | `42 − 42 = 0` |
| `CF` acarreo | hay acarreo o préstamo sin signo | `200 + 60 = 260` → resultado `04h`, CF = 1 |
| `SF` signo | el bit 7 del resultado es 1 (negativo en complemento a 2) | `5 − 7 = FEh` |
| `OF` desbordamiento | el resultado con signo sale de −128..127 | `100 + 30 = 130` → se lee como −126 |

`INC` y `DEC` no tocan `CF`; `AND`, `OR` y `XOR` ponen `CF = OF = 0`; `NOT`,
`MOV`, `LOAD`, `STORE`, `IN` y `OUT` no alteran ningún flag.

### Bus interno y bus externo

El **bus interno de datos** une la ALU con AX, BX, CX, DX, PC, IR, MAR y MDR
dentro de la CPU; sus rutas se encienden en naranja. El **bus externo** ocupa
la franja central del mapa y une la CPU con la MMU, las cachés, la RAM y la
E/S:

| Bus | Carril | Sentido | Etiqueta |
|---|---|---|---|
| Dirección virtual | `BUSX_VA` | MAR → MMU (9 bits) | `VA 080h` |
| Direcciones | `BUSX_DIR` | sale de la MMU: dirección física, o el puerto en `IN`/`OUT` | `PA 80h`, `Port 00h` |
| Datos | `BUSX_DATR`, `BUSX_DATW` | lectura hacia la CPU, escritura desde ella | `Read 07h`, `Write 0Fh` |
| Control | `BUSX_CTL` | `MEM_R`, `MEM_W`, `IO_R`, `IO_W`, `CLK` y `RST` | `MEM_R=1  MEM_W=0  IO_R=0  IO_W=0` |

Solo `MEMREAD` (F2, D3 y el E2 de `LOAD`), `MEMWRITE` (el S1 de `STORE`),
`IN` y `OUT` abren un ciclo de bus externo; las demás micro-operaciones lo
dejan libre (carril discontinuo y etiqueta en gris).

**Líneas del bus de control.** Sobre el carril de control, junto a su
etiqueta, cada línea tiene su indicador: en morado y con `1` cuando está
activa, en gris y con `0` en reposo.

| Indicador | Línea | Se activa |
|---|---|---|
| `RD` | `MEM_R` (Read) | En un ciclo de lectura de memoria: F2, D3 y el E2 de `LOAD`. |
| `WR` | `MEM_W` (Write) | En un ciclo de escritura de memoria: el S1 de `STORE`. |
| `IOR` · `IOW` | `IO_R` · `IO_W` (Enable I/O) | En `IN` y en `OUT`: habilitan el teclado o el LCD en lugar de la memoria. |
| `CLK` | Clock | Cambia de nivel en cada micro-operación (es la paridad del contador T): un pulso por paso; en reposo, en HLT o apagado se queda quieto. |
| `RST` | Reset | Mientras dura un RESET o un encendido o apagado (*Power*); al terminar se suelta. |

Como mucho una de `RD`, `WR`, `IOR` e `IOW` está activa en cada pulso
(reglas de los buses). `CLK` y `RST` no son bits de la micro-palabra: las
generan el reloj y la lógica de reinicio, no el Sequencer.

### Buffers tri-estado

Cada componente enganchado a un bus tiene un indicador junto a su conexión:
el valor en naranja si su buffer está habilitado (*Enable* = 1: pone el dato
en el bus), `Ld` en verde si carga lo que lleva el bus (*Load* = 1) y `Z` en
gris si está desconectado (alta impedancia).

En cada pulso, como mucho un buffer conduce hacia cada bus; los demás quedan
en `Z`. Por ejemplo, en `E1 TMP1 ← AX` de `ADD AX, DX`, solo AX pone su valor
en el bus interno y solo TMP1 lo carga:

```mermaid
flowchart LR
    AX["AX"] --> bAX{{"En_AX = 1<br/>conduce"}}
    DX["DX"] --> bDX{{"En_DX = 0<br/>Z"}}
    MDR["MDR"] --> bMDR{{"En_MDR = 0<br/>Z"}}
    ALU["ALU"] --> bALU{{"En_ALU = 0<br/>Z"}}
    bAX ==> BUS(("Bus interno<br/>de datos"))
    bDX -.- BUS
    bMDR -.- BUS
    bALU -.- BUS
    BUS ==>|"Ld_TMP1 = 1"| TMP1["TMP1"]
    BUS -.->|"Ld_TMP2 = 0"| TMP2["TMP2"]
```

| Bus | Emisores | Receptores |
|---|---|---|
| Interno de datos | PC, IR, AX, BX, CX, DX, ALU y MDR | PC, IR, AX, BX, CX, DX, MDR, TMP1 y TMP2 |
| Camino de direcciones | PC, IR o, con `[BX]`, BX | MAR |
| Dirección virtual | MAR | MMU |
| Direcciones | MMU (en `IN`/`OUT`, el MAR con el puerto) | caché y RAM |
| Datos | en lectura, quien atiende el acceso: `L1I`, `L1D`, `L2`, la RAM o el teclado; en escritura, el MDR | en lectura, el MDR; en escritura, la RAM, la caché si tiene la línea, o el LCD |
| Control | Control Unit | — |

**Reglas de los buses** (lámina 17). Después de emitir cada micro-palabra se
comprueba que cada bus tenga **como mucho un emisor** y que **como mucho
una** de `MEM_R`, `MEM_W`, `IO_R` e `IO_W` esté activa; varios `Ld` a la vez
son válidos. Si una regla se incumple, la CPU se detiene como ante un opcode
inválido y dice qué señales chocan (por ejemplo `bus INT: En_AX + En_BX`).
Ningún microprograma de la ISA las incumple; las pruebas inyectan pulsos
inválidos para comprobar que la CPU se detiene.

---

## 5. Ciclo de instrucción y micro-palabra

```mermaid
stateDiagram-v2
    [*] --> FETCH: LOAD o RESET
    FETCH --> DECODE: F1 MAR ← PC · F2 MDR ← M[MAR] · F3 IR ← MDR · F4–F5 PC + 1 en la ALU
    DECODE --> EXECUTE: D1 decodifica · D2–D6 operando si la instrucción ocupa 2 bytes
    EXECUTE --> STORE: ALU, acceso a memoria, E/S o salto
    STORE --> FETCH: write-back al registro o a la memoria
    EXECUTE --> FETCH: salto o instrucción sin write-back
    FETCH --> HALT: HLT o FAULT (opcode inválido, PC más allá de FFh, dato ejecutado, colisión...)
    HALT --> [*]
```

Cada instrucción se descompone en micro-operaciones, **una por ciclo de
reloj**, agrupadas en las cuatro fases del enunciado. La Control Unit escribe
el **microprograma** de la instrucción en curso y lo ejecuta fila a fila.

| Fase | Micro-operaciones |
|---|---|
| **FETCH** | `F1 MAR ← PC` · `F2 MDR ← M[MAR]` · `F3 IR ← MDR` · el PC se incrementa **en la ALU**: `F4 ALU INC` con Operand 1 = PC y Operand 2 = 1 (sin flags) · `F5 PC ← ALU` |
| **DECODE** | `D1` el Decoder interpreta el opcode y avisa al Sequencer. Si la instrucción ocupa 2 bytes, prepara el operando: `D2 MAR ← PC` · `D3 MDR ← M[MAR]` · `D4 IR.op ← MDR` · `D5`–`D6` PC + 1 en la ALU |
| **EXECUTE** | La ALU opera y actualiza los flags, se accede a memoria (`MAR ← IR.op`, `MDR ← M[MAR]`), se hace la E/S o se evalúa el salto. |
| **STORE** | Write-back: `reg ← ALU`, `reg ← MDR` o `M[MAR] ← MDR`. |

Ejemplo, `ADD AX, 05h` (2 bytes): F1–F5, D1–D6, `E1 TMP1 ← AX`,
`E2 TMP2 ← IR.op`, `E3 ALU ADD` (Op 1 = TMP1, Op 2 = TMP2), `S1 AX ← ALU`:
15 ciclos.

Como en la lámina de clase («el CP se autoincrementa en 1 utilizando la
UAL»), no hay un incrementador aparte: el Sequencer pone Operand 1 = PC,
Operand 2 = 1 y Operation = `INC`, y en el ciclo siguiente el resultado
vuelve al PC. En esa operación **no se cargan los flags**: si el incremento
cambiara ZF, un `CMP` seguido de `JZ` perdería su resultado.

### Unidad de Control

La Control Unit no ejecuta nada por sí misma: en cada pulso decide qué
caminos se abren. El **Decoder** busca el opcode del IR en la tabla de la ISA
(la ROM de decodificación de `ModISA`) y le dice al **Sequencer** el grupo,
el modo y los bytes de la instrucción. El Sequencer arma el microprograma,
emite una fila por pulso como **micro-palabra** y, en los saltos
condicionales, consulta los flags. Cada micro-palabra se comprueba al
emitirse: un bus con dos emisores, igual que un opcode inválido o un acceso
imposible detienen la CPU y encienden la **lámpara FAULT** con su causa.

```mermaid
flowchart LR
    CLK["Clock<br/>un pulso por micro-operación"] --> SEC
    IR["IR<br/>opcode"] --> DEC["Decoder<br/>ROM de la ISA"]
    DEC -->|"grupo, modo y bytes"| SEC["Sequencer<br/>microprograma de la instrucción"]
    FLG["Flags<br/>ZF CF SF OF"] -->|"condición de salto"| SEC
    SEC -->|"una fila por pulso"| CW["Micro-palabra<br/>32 bits"]
    CW -->|"En_* y Ld_*"| BUF["Buffers tri-estado<br/>de registros, ALU, MDR y E/S"]
    CW -->|"ALU_OP, SEL_A, SEL_B, Ld_FLG"| ALU["ALU"]
    CW -->|"MEM_R, MEM_W, IO_R, IO_W"| CTL["Bus de control"]
    CW -.->|"reglas de los buses"| CHK["Comprobación<br/>un emisor por bus"]
    CHK -.->|"colisión"| FAULT["Lámpara FAULT"]
    DEC -.->|"opcode inválido"| FAULT
```

### Micro-palabra

En cada pulso de reloj el Sequencer emite la **micro-palabra** (*control
word*): un vector **horizontal** de 32 señales, una por bit, que habilitan
los caminos de esa micro-operación. El panel *Control word*, bajo el
Sequencer, la pinta (naranja las `En`, verde las `Ld`, morado las líneas de
memoria y E/S, azul la ALU) y la hoja Log la guarda en cada fila: en hex
(columna T), en binario (U) y en vertical (V).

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

**Especificación**, del bit 31 al 0, generada desde el código del libro
(`ModControl`) por `build\Exportar-Doc.ps1`:

<!-- MICROPALABRA:INICIO -->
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
<!-- MICROPALABRA:FIN -->

`ALU_OP` (bits 17–15): `000` ADD · `001` SUB · `010` INC · `011` DEC ·
`100` AND · `101` OR · `110` XOR · `111` NOT.

**Palabra vertical** (lámina 17): los mismos pulsos en 16 bits, con los
campos `EMISOR` (4), `DESTINO` (4), `ALU` (4) y `MEM_R MEM_W IO_R IO_W`.
Cada micro-operación tiene como mucho un emisor y un destino, así que basta
con sus códigos; al decodificarla sale exactamente el vector horizontal.

| Campo | Códigos |
|---|---|
| EMISOR | 0 ninguno · 1 PC · 2 IR · 3 MDR · 4 ALU · 5 AX · 6 BX · 7 CX · 8 DX · 9 KBD |
| DESTINO | 0 ninguno · 1 MAR · 2 MDR · 3 IR · 4 IR.op · 5 PC · 6 TMP1 · 7 TMP2 · 8 AX · 9 BX · 10 CX · 11 DX · 12 LCD |
| ALU | 0 ninguna · 1 ADD · 2 SUB · 3 INC · 4 DEC · 5 AND · 6 OR · 7 XOR · 8 NOT · 9 PC + 1 |

| Micro | Operación | Horizontal | Vertical | Señales |
|---|---|---|---|---|
| F1 | `MAR ← PC` | `0xA0000000` | `0x1100` | `En_PC`, `Ld_MAR` |
| F2 | `MDR ← M[MAR]` | `0x14000000` | `0x0208` | `MEM_R`, `Ld_MDR` |
| F3 | `IR ← MDR` | `0x03000000` | `0x3300` | `En_MDR`, `Ld_IR` |
| F4 | `ALU INC` (PC + 1) | `0x000D4000` | `0x0090` | `SEL_A`, `SEL_B`, `ALU_OP1`, `Ld_ALU` |
| F5 | `PC ← ALU` | `0x40001000` | `0x4500` | `Ld_PC`, `En_ALU` |

### Ecuaciones de activación

Cada bit de la micro-palabra es una **función booleana** del micro-paso en
curso y de las líneas que el Decoder saca del opcode: una suma de productos,
donde `+` es O y `·` es Y. Por ejemplo, `MEM_R` vale 1 en `F2` y `D3` (las
búsquedas) y en el `E2` de un `LOAD`. Las ecuaciones salen de los
microprogramas del libro (`ModControl.Doc_EcuacionesMarkdown`) con
`build\Exportar-Doc.ps1`, así que no pueden desincronizarse del código. La
sección 55 de `Verificar.ps1` evalúa este mismo texto en cada micro-paso de
los 256 opcodes, con la condición de salto a 0 y a 1, y comprueba que da
exactamente la palabra de control, también con `[BX]`.

<!-- ECUACIONES:INICIO -->
| Bit | Señal | Ecuación de activación |
|---:|---|---|
| 31 | `En_PC` | `F1 + D2` |
| 30 | `Ld_PC` | `F5 + D6 + E1·JMP + E2·JCC·COND` |
| 29 | `Ld_MAR` | `F1 + D2 + E1·(LOAD + STORE + IN + OUT)` |
| 28 | `MEM_R` | `F2 + D3 + E2·LOAD` |
| 27 | `MEM_W` | `S1·STORE` |
| 26 | `Ld_MDR` | `F2 + D3 + E2·(LOAD + STORE + IN + OUT)` |
| 25 | `En_MDR` | `F3 + D4 + S1·(LOAD + STORE + IN + OUT)` |
| 24 | `Ld_IR` | `F3` |
| 23 | `Ld_IRop` | `D4` |
| 22 | `En_IR` | `E1·(JMP + IN + OUT + MEM) + E2·(IMM + JCC·COND) + S1·MOV·IMM` |
| 21 | `Ld_TMP1` | `E1·(ALU + CMP + UNARY)` |
| 20 | `Ld_TMP2` | `E2·(ALU + CMP)` |
| 19 | `SEL_A` | `F4 + D5` |
| 18 | `SEL_B` | `F4 + D5 + E2·(INC + DEC)` |
| 17 | `ALU_OP2` | `E2·NOT + E3·(AND + OR + XOR)` |
| 16 | `ALU_OP1` | `F4 + D5 + E2·UNARY + E3·XOR` |
| 15 | `ALU_OP0` | `E2·(DEC + NOT) + E3·(CMP + SUB + OR)` |
| 14 | `Ld_ALU` | `F4 + D5 + E2·UNARY + E3` |
| 13 | `Ld_FLG` | `E2·(INC + DEC) + E3` |
| 12 | `En_ALU` | `F5 + D6 + S1·(ALU + UNARY)` |
| 11 | `Ld_AX` | `S1·dAX·(MOV + LOAD + ALU + UNARY + IN)` |
| 10 | `En_AX` | `E1·dAX·(ALU + CMP + UNARY) + E2·sAX + S1·MOV·sAX` |
| 9 | `Ld_BX` | `S1·dBX·(MOV + LOAD + ALU + UNARY + IN)` |
| 8 | `En_BX` | `E1·(BXI + dBX·(ALU + CMP + UNARY)) + E2·sBX + S1·MOV·sBX` |
| 7 | `Ld_CX` | `S1·dCX·(MOV + LOAD + ALU + UNARY + IN)` |
| 6 | `En_CX` | `E1·dCX·(ALU + CMP + UNARY) + E2·sCX + S1·MOV·sCX` |
| 5 | `Ld_DX` | `S1·dDX·(MOV + LOAD + ALU + UNARY + IN)` |
| 4 | `En_DX` | `E1·dDX·(ALU + CMP + UNARY) + E2·sDX + S1·MOV·sDX` |
| 3 | `IO_R` | `E2·IN` |
| 2 | `IO_W` | `S1·OUT` |
| 1 | `En_KBD` | `E2·IN` |
| 0 | `Ld_LCD` | `S1·OUT` |
| — | `En_MAR` | `MEM_R + MEM_W + IO_R + IO_W` |

| Término | Vale 1 cuando |
|---|---|
| `F1`–`F5`, `D1`–`D6`, `E1`–`E3`, `S1` | Es el micro-paso en curso (la tabla de fases de arriba). `D2`–`D6` solo existen en las instrucciones de 2 bytes, y `E3`, en `ALU` y `CMP`. |
| `HLT`, `NOP`, `MOV`, `LOAD`, `STORE`, `CMP`, `JMP`, `IN`, `OUT` | El Decoder reconoce esa instrucción (`LOAD` y `STORE`, con `[dir]` o con `[BX]`). |
| `ALU` | Una operación de dos operandos que guarda el resultado: `ADD`, `SUB`, `AND`, `OR` o `XOR`. |
| `UNARY` | `INC`, `DEC` o `NOT`. |
| `JCC` | Un salto condicional: `JZ`, `JNZ`, `JC`, `JNC`, `JS` o `JNS`. |
| `ADD`, `SUB`, `AND`, `OR`, `XOR`, `INC`, `DEC`, `NOT` | Esa operación de la ALU (`CMP` resta como `SUB`). |
| `IMM` · `MEM` · `BXI` | El segundo operando es inmediato · un operando es una dirección directa `[dir]` · un operando es `[BX]`. |
| `dAX`–`dDX` · `sAX`–`sDX` | El destino (primer operando) · la fuente (segundo operando) es ese registro. |
| `COND` | Se cumple la condición que evaluó `CHK` en `E1`; solo cuenta en el `E2` de `JCC`. |
| `·` · `+` | Y · O lógicos. |
| `En_MAR` | No ocupa un bit: es el buffer del MAR hacia el bus externo, activo en cada ciclo de memoria o de E/S. |
<!-- ECUACIONES:FIN -->

---

## 6. Memoria virtual

La memoria que ve el programa (**virtual**, 512 B) está separada de la RAM
real (**física**, 256 B). La MMU traduce cada acceso con la tabla de marcos y
trae del swap las páginas que faltan.

| Dirección | Bits | Campos |
|---|:---:|---|
| Virtual (VA) | 9 | `VPN` (bits 8–5, página 0–15) · `offset` (bits 4–0, 0–31) |
| Física (PA) | 8 | `PFN` (bits 7–5, marco 0–7) · `offset` (bits 4–0, 0–31) |

`VPN = VA \ 32` · `offset = VA mod 32` · `PA = PFN × 32 + offset`. El
desplazamiento pasa sin traducir: la MMU solo cambia el número de página por
el de marco.

**Espacio virtual** (16 páginas × 32 B, guardadas en el área de swap del
disco):

| VA | Páginas | Uso |
|---|:---:|---|
| `000h`–`0FFh` | 0–7 | Código y datos. El PC es de 8 bits, así que el código y los destinos de salto quedan aquí. |
| `100h`–`1FFh` | 8–15 | Datos. Se alcanzan con el bit A8 que `LOAD` y `STORE` llevan en su opcode. |

**RAM física** (8 marcos × 32 B; la matriz muestra dos filas por marco):

| PA | Marco | Uso |
|---|:---:|---|
| `00h`–`DFh` | 0–6 | Paginables: alojan páginas virtuales bajo demanda. |
| `E0h`–`E7h` | 7 | Cola de teclado (8 B). |
| `E8h`–`EFh` | 7 | Búfer de video del LCD 8×1 (8 B). |
| `F0h`–`FFh` | 7 | Reservado. |

El **marco 7 está fijado** a la E/S: ninguna página se le asigna, nunca se
reemplaza y no pasa por la caché. La paginación dispone de 7 marcos (224 B)
para 16 páginas (512 B).

**Traducción.** Cada acceso de la CPU (`F2`, `D3`, el `E2` de `LOAD` y el
`S1` de `STORE`) pasa por la MMU. El panel MMU muestra VA, VPN, offset, PFN y
PA en hexadecimal y en binario, el cálculo `PA = PFN × 32 + offset` y la
cuenta de traducciones y fallos.

**Tabla de marcos** (zona de la MMU): por página, `P` (presente), `PFN`,
`D` (modificada: solo la pone una escritura), `R` (referenciada), el orden de
carga (para FIFO) y el último uso en ciclos T (para LRU). Al hacer clic en una
fila, la página se resalta en el swap y, si está presente, también su marco en
la RAM; es solo una consulta y no cambia el estado.

Ejemplos: `13Ah` → VPN 9, offset 26; `1FFh` → VPN 15, offset 31. Con
PFN 2 y offset 5, `PA = 45h`; con PFN 6 y offset 31, `PA = DFh`.

### Fallos de página

```mermaid
sequenceDiagram
    participant CPU
    participant MMU
    participant Tabla as Tabla de marcos
    participant Swap
    participant RAM
    participant Cache as Cachés
    CPU->>MMU: acceso a VA (F2, D3, E2 de LOAD o S1 de STORE)
    MMU->>Tabla: busca la página VPN
    alt P = 1
        Tabla-->>MMU: PFN
    else P = 0: fallo de página
        MMU->>Tabla: marco libre de número más bajo (0–6) o víctima FIFO / LRU / Reloj
        opt la víctima tiene D = 1
            RAM->>Swap: write-back de sus 32 bytes
        end
        Swap->>RAM: los 32 bytes de la página entran en el marco
        MMU->>Tabla: P = 1, PFN, orden de carga
        MMU->>Cache: invalida las 4 líneas del marco
    end
    MMU-->>CPU: PA = PFN × 32 + offset, la micro-operación sigue
```

Un acceso a una página con `P = 0` detiene la micro-operación mientras la
MMU trae la página; después el acceso sigue donde estaba y la instrucción
termina con normalidad:

1. El panel MMU marca el fallo en rojo y la narración lo explica.
2. La página ocupa el **marco libre de número más bajo** (0–6). Si no queda
   ninguno, sale la víctima que elige la política del panel (*Policy*):
   **FIFO**, la que entró antes; **LRU**, la usada hace más tiempo; o
   **Reloj** (*Clock*), la primera que la manecilla encuentra con `R = 0`.
3. Si la víctima tiene `D = 1`, sus 32 bytes vuelven antes al swap
   (*write-back*); con `D = 0` basta con olvidarla.
4. Los 32 bytes de la página pasan del swap al marco.
5. La tabla marca la página (`P = 1`) y las cachés invalidan las líneas del
   marco.

**Reloj (*Clock*, segunda oportunidad).** Una manecilla apunta a uno de los
marcos 0–6 y los recorre en círculo; el marco 7, el de E/S, nunca entra en la
rotación.
- **Con un marco libre,** la página ocupa el de número más bajo y la
  manecilla no se mueve.
- **Sin marco libre,** la manecilla mira la página de su marco. Si tiene
  `R = 1`, se usó desde la última pasada: recibe una **segunda oportunidad**,
  pasa a `R = 0` y la manecilla avanza al marco siguiente. La primera página
  con `R = 0` es la víctima, y la manecilla queda en el marco siguiente.
- **R lo pone cada acceso,** así que una página que se sigue usando,
  como la del código, vuelve a `R = 1` antes de que la manecilla la alcance.
- **LOAD, RESET y Power** vuelven la manecilla al marco 0. Con *Clock*, el
  panel *Policy* dice a qué marco apunta (`hand → frame 3`).

Ejemplo con el programa 4. Cuando escribe en la página 8, los siete marcos
están llenos y todas sus páginas tienen `R = 1`. La manecilla da una vuelta
entera, dejando `R = 0` en los marcos 0–6, y vuelve al marco 0. Su página, la
0 del código, ya tiene `R = 0`: es la víctima. La 8 entra en el marco 0 y la
manecilla pasa al 1. Más adelante, `LOAD BX, [040h]` encuentra en el marco 3
la página 1 del código con `R = 1`, porque se acaba de usar. Esa página se
salva, y sale la 10 del marco 4. La tabla completa está en el
[programa 4](#programa-4--presión-del-swap-16-páginas-112).

Con *Animar datos* cada paso se ve por separado. El panel *Policy* cuenta las
expulsiones y los write-back; el de la MMU, las traducciones y los fallos.

**Cargador virtual.** LOAD escribe cada byte ensamblado en su dirección
virtual del swap, con su origen (fila del editor y tipo: inicio de
instrucción, operando o dato). La RAM queda a `00h` y todas las páginas con
`P = 0`, así que la primera búsqueda falla en la página 0.

### Las tres políticas sobre la misma cadena

El [programa 3](#programa-3--fallos-de-página-y-caché-30) sirve para
comparar las políticas. Su código vive en la página 0 y cada una de sus dos
vueltas lee las páginas 1, 2, 3, 5, 6 y 8 y escribe en la 4. Cada búsqueda
de instrucción referencia la página 0, y cada `LOAD` o `STORE`, además, su
página de datos. Sin repetir las referencias seguidas a la misma página, la
**cadena de referencias** es esta (`*` marca una escritura, que pone
`D = 1`; `‖` separa las dos vueltas):

```text
0 1 0 1 0 2 0 3 0 4* 0 5 0 6 0 8 0 ‖ 1 0 1 0 2 0 3 0 4* 0 5 0 6 0 8 0
```

Son 57 accesos para 7 marcos paginables (M0–M6). Los siete primeros fallos
llenan los marcos libres y son iguales con las tres políticas. Desde ahí, en
cada referencia que falla con alguna política:

| Acceso | Referencia | FIFO | LRU | Reloj (*Clock*) |
|:---:|---|---|---|---|
| 1–23 | 0, 1, 2, 3, 4*, 5 y 6 | P0–P6 → M0–M6, sin víctima | igual | igual |
| 26 | 8 (`LOAD AX, [100h]`) | P8 → M0; sale P0, la que entró primero | P8 → M1; sale P1, porque P0 se acaba de usar | La manecilla da una vuelta poniendo `R = 0` en M0–M6; P8 → M0 y sale P0 |
| 27 | 0 (búsqueda de `DEC`) | P0 → M1, sale P1 | acierto | P0 → M1, sale P1 |
| 32 | 1 | P1 → M2, sale P2 | P1 → M2, sale P2 | P1 → M2, sale P2 |
| 38 | 2 | P2 → M3, sale P3 | P2 → M3, sale P3 | P2 → M3, sale P3 |
| 41 | 3 | P3 → M4; sale P4 con `D = 1`: **write-back** | igual que FIFO | igual que FIFO |
| 44 | 4* | P4 → M5, sale P5 | P4 → M5, sale P5 | P4 → M5, sale P5 |
| 47 | 5 | P5 → M6, sale P6 | P5 → M6, sale P6 | P5 → M6, sale P6 |
| 50 | 6 | P6 → M0, sale P8 | P6 → M1, sale P8 | Otra vuelta con `R = 0`; P6 → M0 y sale P8 |
| 53 | 8 | P8 → M1, sale P0 | P8 → M2, sale P1 | En M1, P0 tiene `R = 1`: segunda oportunidad. P8 → M2 y sale P1 |
| 54 | 0 (búsqueda de `DEC`) | P0 → M2, sale P1 | acierto | acierto |
| **Total** | | **17 fallos, 10 expulsiones, 1 write-back** | **15 fallos, 8 expulsiones, 1 write-back** | **16 fallos, 9 expulsiones, 1 write-back** |

FIFO saca dos veces la página del código, que entró la primera, y la vuelve
a traer en la búsqueda siguiente. LRU nunca la saca, porque se usa en cada
búsqueda. Reloj empieza como FIFO, porque su primera vuelta borra todos los
`R`, pero en el acceso 53 salva la página del código, que se acaba de usar.

**Al llegar a `HLT`:**

| Marco | FIFO | LRU | Reloj |
|:---:|---|---|---|
| M0 | P6 | P0 | P6 |
| M1 | P8 | P6 | P0 |
| M2 | P0 | P8 | P8 |
| M3 | P2 | P2 | P2, `R = 0` |
| M4 | P3 | P3 | P3, `R = 0` |
| M5 | P4, `D = 1` | P4, `D = 1` | P4, `D = 1` y `R = 0` |
| M6 | P5 | P5 | P5, `R = 0` |

Con FIFO y LRU todas las páginas residentes tienen `R = 1`, porque solo
Reloj lo borra; con Reloj la manecilla queda en M3. La página 4 se escribió
otra vez en la segunda vuelta y sigue en la RAM con `D = 1`: un RESET la
devolvería al swap antes de vaciar los marcos. Las cachés y los contadores de
esta ejecución están en el [programa 3](#programa-3--fallos-de-página-y-caché-30).
La sección 30 de `Verificar.ps1` comprueba los contadores con FIFO y LRU, y
la 53 la traza de Reloj fallo a fallo.

### LOAD y RESET

| Acción | CPU | Swap | Tabla y marcos 0–6 | Cachés y contadores | Teclado y LCD |
|---|---|---|---|---|---|
| **LOAD** | Registros y PC a 0 | Se vacía y recibe el programa ensamblado | Todas las páginas con P = 0, D = 0, R = 0; marcos a `00h` | Inválidas y a 0 | Vacíos |
| **RESET** | Registros y PC a 0 | Se conserva; antes recibe las páginas residentes con D = 1 | Todas las páginas con P = 0, D = 0, R = 0; marcos a `00h` | Inválidas y a 0 | Vacíos |
| **Power: apagar** | Registros y PC a 0; un RUN en marcha se detiene antes, al acabar la micro-operación | Se conserva; antes recibe las páginas residentes con D = 1 | Todas las páginas con P = 0, D = 0, R = 0; marcos a `00h` | Inválidas y a 0 | Vacíos; no aceptan teclas |
| **Power: encender** | Registros y PC a 0 | Se conserva | Todas las páginas con P = 0, D = 0, R = 0; marcos a `00h` | Inválidas y a 0 | Vacíos |

Tras LOAD o RESET la ejecución arranca en frío. RESET conserva en el swap los
datos que modificó la ejecución anterior, así que **no garantiza repetir los
mismos conteos** de fallos y aciertos; para repetir una ejecución
exactamente, se usa LOAD.

**Power.** El libro se abre encendido.

- **Apagar** es un apagado ordenado. Si RUN o STEP INSTR están en marcha, la
  CPU se detiene al acabar la micro-operación en curso y entonces se apaga.
  El apagado sustituye a un botón que estuviera pendiente, y ningún otro
  botón lo sustituye a él.
- **Encender** es un arranque en frío, como RESET: el programa sigue en el
  swap, y STEP o RUN lo ejecutan desde el PC 0.
- **Apagado no funcionan** LOAD, STEP, STEP INSTR, RUN, RESET, los **Load**
  del catálogo, **Assemble & Run**, el teclado, la edición de la matriz ni
  sus órdenes de consola: avisan de que hay que encender.
- **Apagado sí funcionan** Power, las vistas, el editor, New, Open, Verify,
  Save, Delete, Restore examples, los formatos y las órdenes de consulta.
- El catálogo y el swap están en el disco, así que apagar no los cambia.

---

## 7. Jerarquía de caché

```mermaid
flowchart LR
    CPU["CPU<br/>MAR / MDR"] -- "VA" --> MMU["MMU"]
    MMU -- "PA" --> SEL{"¿PA ≥ E0h?<br/>marco 7"}
    SEL -- "no: búsqueda F2, D3" --> L1I["L1I<br/>1 línea × 8 B"]
    SEL -- "no: datos E2, S1" --> L1D["L1D<br/>1 línea × 8 B"]
    L1I -- "fallo" --> L2["L2 común<br/>4 líneas × 8 B, LRU"]
    L1D -- "fallo" --> L2
    L2 -- "fallo: 8 B" --> RAM[("RAM<br/>marcos 0–6")]
    L1D -. "STORE: write-through" .-> RAM
    SEL -- "sí: E/S, sin caché" --> ES[("Marco 7<br/>teclado y LCD")]
```

| Caché | Líneas | Bytes | Organización | Recibe |
|---|:---:|:---:|---|---|
| L1I | 1 | 8 | una línea | búsquedas de instrucción (F2, D3) |
| L1D | 1 | 8 | una línea | lecturas de datos (E2 de `LOAD`) y escrituras (S1 de `STORE`) |
| L2 | 4 | 32 | totalmente asociativa, reemplazo LRU | los fallos de L1I y L1D |

**Direcciones físicas.** Las cachés están detrás de la MMU y usan la PA de
8 bits: etiqueta = `PA \ 8` (bits 7–3, 5 bits) y desplazamiento en la línea =
`PA mod 8` (bits 2–0). Cada línea guarda **V** (válida), la **etiqueta** y sus
**8 bytes**; las de L2, además, su último uso. Hay acierto si `V = 1` y la
etiqueta coincide. Un marco de 32 B son 4 líneas.

**Políticas:**

- **L2 totalmente asociativa con LRU.** Con 4 conjuntos de correspondencia
  directa, el código en `00h` y los datos en `80h` caerían en el mismo
  conjunto y se expulsarían uno a otro en cada iteración. LRU se actualiza en
  cada acceso a L2; los aciertos en L1 no pasan por L2.
- **Escritura: write-through sin write-allocate.** Cada `STORE` escribe en
  la RAM. Si la línea está en L1D, L1I o L2, se actualiza esa copia; si no
  está, **no se carga**. Ninguna línea queda «sucia».
- **Inclusiva:** toda línea de L1 está también en L2; cuando L2 expulsa una
  línea, la invalida en L1I y L1D.
- **Invalidación:** un marco que recibe otra página invalida sus 4 líneas en
  las tres cachés; editar un byte en la matriz invalida su línea.
- **E/S sin caché:** un acceso con `PA ≥ E0h` va directo a la RAM; una cola
  que cambia sola nunca queda obsoleta en una caché.
- **LOAD y RESET:** las tres quedan inválidas y los contadores a 0.

**Lectura** (búsqueda o `LOAD`): acierto en L1 → el dato sale de L1. Fallo
en L1 y acierto en L2 → la línea pasa de L2 a L1. Fallo en las dos → víctima
de L2 (una inválida o la LRU, que se invalida también en L1), 8 B de la RAM
a L2 y de L2 a L1.

**Paneles.** L1I, L1D y L2 se muestran como tablas TAG | DATA (V, etiqueta,
dirección de la línea, 8 bytes y, en L2, el orden LRU y el último uso). En
cada acceso muestran `HIT`, `MISS` o `-`, aciertos, fallos, tasa de aciertos
y la nota del último acceso (`D 81h: L1D MISS, L2 HIT → L2`); bajo L2, el
tráfico con la RAM.

**Recorridos reales (#114).** Bajo L2, el panel **Cache path** lista los
cuatro últimos sucesos, el más reciente arriba. Son los accesos con su
camino y las invalidaciones, por ejemplo
`I 18h: L1I MISS → L2 MISS → RAM 18h–1Fh → L2 line 2 → L1I → MDR` o
`Frame 0 reused by a page fault: 4 line(s) invalidated in L1I, L2`. Debajo,
el detalle del último acceso: la víctima de L2 y el L1 que la pierde por
inclusión, el write-through o la escritura sin write-allocate. La narración
de cada lectura y escritura dice qué nivel la atendió. En una lectura que
atiende una caché, la RAM no se lee: no se encienden las rutas del Selector
a la memoria y de la memoria al MDR, y el byte sale de la caché por su guía
de datos. Con *Animar datos*, cada acceso se ve por el camino que hizo:

- un acierto sale de L1;
- un fallo trae la línea de L2, o de la RAM a L2 y a L1, y antes se ve en
  salmón la víctima de L2 y el L1 que la pierde;
- una escritura entra en los niveles que tienen la línea;
- una invalidación marca las líneas que salen.

El panel y el viaje van después de la dirección en el bus. Sin animar se
anota lo mismo, sin pausas: las cachés, la memoria, los contadores y las
reglas de los buses quedan iguales.

**Traza a mano** (empieza en frío; `I` = búsqueda, `D` = lectura de dato,
`W` = escritura; el número tras `@` es el paso de último uso en L2):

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

| Totales de la traza | Aciertos | Fallos |
|---|:---:|:---:|
| L1I (3 accesos) | 1 | 2 |
| L1D (7 accesos: 5 lecturas y 2 escrituras) | 1 | 6 |
| L2 (9 accesos) | 2 | 7 |
| RAM | 6 líneas leídas (48 B) y 2 bytes escritos | |

Las pruebas reproducen esta traza tal cual.

---

## 8. Entrada/salida

La CPU llega a la E/S solo con `IN` y `OUT`, nunca con `LOAD` o `STORE`.
Durante esos ciclos el bus de direcciones lleva el **número de puerto**
(`KBD` = `00h`, `LCD` = `01h`) y el bus de control activa `IO_R` o `IO_W` en
lugar de `MEM_R` o `MEM_W`. Los búferes viven en el marco 7, así que se ven en
la matriz.

| Instrucción | `E1` | `E2` | `S1` |
|---|---|---|---|
| `IN reg, [KBD]` | `MAR ← puerto KBD (00h)` | `MDR ← KBD`: ciclo `IO_R`; el teclado pone la cabeza de su cola en el bus de datos (`En_KBD` = 1) | `reg ← MDR` |
| `OUT [LCD], reg` | `MAR ← puerto LCD (01h)` | `MDR ← reg` | `LCD ← MDR`: ciclo `IO_W`; el latch del LCD toma el dato (`Ld_LCD` = 1) |

Ocupan 1 byte (el puerto va implícito en el opcode) y no tocan los flags.

**Teclado.** Cola circular de 8 bytes en `E0h`–`E7h`: cada carácter escrito
en el panel entra como su código ASCII. La **cabeza** (H) es el próximo byte
que leerá `IN` y la **cola** (T), dónde entra la próxima tecla. Solo entran
caracteres ASCII imprimibles (`20h`–`7Eh`); con la cola llena (8 de 8) la
tecla se rechaza a la vista. Con la cola vacía, `IN` devuelve `00h`.

**Teclado en pantalla.** Bajo el LCD y la consola, 43 teclas con la
distribución de un teclado latinoamericano, sin las que no son ASCII: `1`–`0`
y **Backspace**, `Q`–`P`, **Caps** y `A`–`L`, **Shift**, `Z`–`M` y `,` `.`
`-`, y **Space** centrado. Cada clic mete en la cola un byte, el de su tecla (`A` = `41h`,
`a` = `61h`, `0` = `30h`, espacio = `20h`).

- **Caps** cambia entre mayúsculas, como viene el libro, y minúsculas.
- **Shift** vale para la tecla siguiente y se suelta solo: da
  `! " # $ % & / ( ) =` sobre `1`–`0`, `; : _` sobre `, . -` y la letra en el
  otro caso.
- **Backspace** borra la última tecla que sigue en la cola, la que `IN` aún
  no leyó: la cola retrocede y ese byte vuelve a `00h`. Con la cola vacía
  avisa y no borra nada.
- Los rótulos muestran lo que dará cada tecla, y Caps y Shift se ven en verde
  mientras están activas. LOAD y RESET no las cambian.

Entra por la misma rutina que la celda *Type* y la orden `TECLA`
(`TecladoEncolar`), así que con la cola llena la tecla se rechaza igual.

**LCD 8×1.** Muestra el búfer de video `E8h`–`EFh`, como la memoria de datos
de un HD44780. Cada byte que toma el latch va a la posición del cursor, que
avanza y tras `EFh` vuelve a `E8h`: diez caracteres `ABCDEFGHIJ` se ven
`IJCDEFGH`. Es la única salida de los programas.

**Sondeo del teclado:**

```asm
espera: IN AX, [KBD]
        CMP AX, 0
        JZ espera       ; cola vacía: vuelve a leer
```

LOAD y RESET vacían la cola y el búfer de video (`00h`) y ponen el cursor en
`E8h`.

---

## 9. Conjunto de instrucciones (ISA)

Cuatro registros de propósito general (`AX`, `BX`, `CX`, `DX`). El **nibble
alto del opcode es la operación** y el **nibble bajo, el modo**:

| Nibble alto | Operación | Nibble bajo | Bytes |
|:---:|---|---|:---:|
| `0` | `HLT` (`00h`), `NOP` (`01h`) | — | 1 |
| `1` `3` `4` `5` `7` `8` `9` | `MOV`, `ADD`, `SUB`, `CMP`, `AND`, `OR`, `XOR` | `0`–`3`: `reg, imm` (AX, BX, CX, DX) · `4`–`F`: `reg, reg` (tabla de pares) | 2 · 1 |
| `2` | `LOAD` / `STORE` | bit 3: 0 = `LOAD`, 1 = `STORE` · bit 2: bit A8 de la dirección · bits 1–0: registro | 2 |
| `6` | `INC`, `DEC`, `NOT` | `0`–`3` `INC` · `4`–`7` `DEC` · `8`–`B` `NOT` (AX, BX, CX, DX) | 1 |
| `A` | saltos | `0` `JMP` · `1` `JZ` · `2` `JNZ` · `3` `JC` · `4` `JNC` · `5` `JS` · `6` `JNS` | 2 |
| `B` | E/S | `0`–`3` `IN reg, [KBD]` · `4`–`7` `OUT [LCD], reg` | 1 |
| `C` | `LOAD` / `STORE` con `[BX]` | bit 3: 0 = `LOAD`, 1 = `STORE` · bit 2: A8 = 0 · bits 1–0: registro | 1 |

Códigos de registro: `AX` = 00, `BX` = 01, `CX` = 10, `DX` = 11.

**Pares `reg, reg`** (destino, fuente):

| Nibble | `4` | `5` | `6` | `7` | `8` | `9` | `A` | `B` | `C` | `D` | `E` | `F` |
|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Destino, fuente | AX, BX | AX, CX | AX, DX | BX, AX | BX, CX | BX, DX | CX, AX | CX, BX | CX, DX | DX, AX | DX, BX | DX, CX |

Con `k = nibble − 4`, el destino es `k \ 3` y la fuente `k mod 3`, más 1 si
ese valor es mayor o igual que el destino.

**Direcciones de 9 bits.** `LOAD` y `STORE` ocupan 2 bytes: el operando lleva
los 8 bits bajos de la dirección y el bit A8 viaja en el opcode. Con A8 = 0
(`20h`–`23h`, `28h`–`2Bh`) llegan a `000h`–`0FFh`, y con A8 = 1
(`24h`–`27h`, `2Ch`–`2Fh`) a `100h`–`1FFh`; en EXECUTE,
`E1 MAR ← (A8, IR.op)`. Los saltos tienen destinos de 8 bits.

**Direccionamiento indirecto por BX.** BX es el registro base que pide el
enunciado (§2.1): `LOAD reg, [BX]` lee la celda cuya dirección es el valor
de BX, y `STORE [BX], reg` escribe en ella.
- **Opcodes:** ocupan 1 byte, porque la dirección no viaja en la
  instrucción. Usan el nibble alto `C` con los mismos bits que el grupo 2.
  Bit 3: 0 = `LOAD` (`C0h`–`C3h`) y 1 = `STORE` (`C8h`–`CBh`). Bits 1–0: el
  registro.
- **El bit A8.** En el modo directo, A8 sale del opcode porque el operando
  solo lleva 8 bits. Aquí el opcode lo fija en 0 (bit 2 = 0), así que la
  dirección efectiva es el valor de 8 bits de BX: `[BX]` llega a
  `000h`–`0FFh`, las páginas 0–7, donde están el código y los datos de los
  programas. `C4h`–`C7h` y `CCh`–`CFh`, los de A8 = 1, quedan libres. Para
  `100h`–`1FFh` siguen `LOAD` y `STORE` directos.
- **Solo BX sirve de base:** `[AX]`, `[CX]` y `[DX]` son un error del
  ensamblador.

| Micro-operación | `LOAD reg, [BX]` | `STORE [BX], reg` |
|---|---|---|
| `E1` | `MAR ← BX`: `En_BX` + `Ld_MAR` por el camino de direcciones (indicador `BXA`) | igual |
| `E2` | `MDR ← M[MAR]`: ciclo `MEM_R` | `MDR ← reg` |
| `S1` | `reg ← MDR` | `M[MAR] ← MDR`: ciclo `MEM_W` |

En el mapa, el cable `BX → MAR` sale del borde superior de BX y entra en el
MAR junto a la entrada del PC; en `E1` se enciende en naranja. Desde `E2`
el acceso es como cualquier otro: la MMU traduce la dirección (con un
fallo de página si su página no está en la RAM) y L1D lo atiende como un
acceso directo a esa dirección.

| Ejemplo | Bytes |
|---|---|
| `LOAD AX, [080h]` | `20 80` |
| `LOAD CX, [1A0h]` | `26 A0` |
| `STORE [1FFh], DX` | `2F FF` |
| `MOV DX, CX` | `1F` |
| `ADD BX, 05h` | `31 05` |
| `IN AX, [KBD]` | `B0` |
| `OUT [LCD], AX` | `B4` |
| `LOAD DX, [BX]` | `C3` |
| `STORE [BX], AX` | `C8` |

**Opcodes.** Hay 165 definidos y 91 inválidos (`02h`–`0Fh`, `6Ch`–`6Fh`,
`A7h`–`AFh`, `B8h`–`BFh`, `C4h`–`C7h` y `CCh`–`FFh`), que detienen la CPU.
`HLT` vale `00h`: si un programa se sale de su código a una zona vacía, la
CPU se detiene.

Tabla completa, generada desde el código del libro (`ModISA`) por
`build\Exportar-Doc.ps1`:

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
| `C0h` | `LOAD AX, [BX]` | 1 | AX ← M[BX] | - | indirecto por registro (BX), A8 = 0 |
| `C1h` | `LOAD BX, [BX]` | 1 | BX ← M[BX] | - | indirecto por registro (BX), A8 = 0 |
| `C2h` | `LOAD CX, [BX]` | 1 | CX ← M[BX] | - | indirecto por registro (BX), A8 = 0 |
| `C3h` | `LOAD DX, [BX]` | 1 | DX ← M[BX] | - | indirecto por registro (BX), A8 = 0 |
| `C8h` | `STORE [BX], AX` | 1 | M[BX] ← AX | - | indirecto por registro (BX), A8 = 0 |
| `C9h` | `STORE [BX], BX` | 1 | M[BX] ← BX | - | indirecto por registro (BX), A8 = 0 |
| `CAh` | `STORE [BX], CX` | 1 | M[BX] ← CX | - | indirecto por registro (BX), A8 = 0 |
| `CBh` | `STORE [BX], DX` | 1 | M[BX] ← DX | - | indirecto por registro (BX), A8 = 0 |
<!-- ISA:FIN -->

### Modos de direccionamiento

El modo dice dónde está el operando, y la última columna de la tabla de la
ISA lo da para cada opcode. Todas las instrucciones empiezan con `F1`–`F5`
(búsqueda) y `D1` (decodificación); las de 2 bytes añaden `D2`–`D6`, que
dejan el segundo byte en `IR.op`. La última columna cuenta el total de
micro-operaciones, medido en el libro.

| Modo | Sintaxis | Bytes | Dirección efectiva | EXECUTE y STORE | Micro-op. |
|---|---|:---:|---|---|:---:|
| Implícito | `HLT` · `NOP` | 1 | Ninguna: la operación va entera en el opcode | `HLT`: `E1` detiene el reloj. `NOP`: `E1` y `S1`, sin efecto | 7 · 8 |
| Inmediato | `MOV reg, imm` · `ADD`, `SUB`, `CMP`, `AND`, `OR` y `XOR reg, imm` | 2 | Ninguna: el dato es el segundo byte, en `IR.op` | `MOV`: `E1` sin ALU y `S1 reg ← IR.op`. ALU: `E1 TMP1 ← reg`, `E2 TMP2 ← IR.op`, `E3 ALU` y `S1 reg ← ALU` | 13 · 15 |
| Registro | `MOV reg, reg` · `ADD reg, reg` y demás · `INC`, `DEC` y `NOT reg` | 1 | Ninguna: los operandos son registros | `MOV`: `E1` sin ALU y `S1 dst ← src`. ALU: `E1 TMP1 ← dst`, `E2 TMP2 ← src`, `E3 ALU` y `S1 dst ← ALU`. `INC`, `DEC` y `NOT`: `E1 TMP1 ← reg`, `E2 ALU` y `S1 reg ← ALU` | 8 · 10 · 9 |
| Directo, con A8 | `LOAD reg, [dir]` · `STORE [dir], reg` | 2 | `A8 × 100h + IR.op`, con A8 en el bit 2 del opcode: `000h`–`1FFh` | `E1 MAR ← (A8, IR.op)`. `LOAD`: `E2 MDR ← M[MAR]` (`MEM_R`) y `S1 reg ← MDR`. `STORE`: `E2 MDR ← reg` y `S1 M[MAR] ← MDR` (`MEM_W`) | 14 |
| Indirecto por BX | `LOAD reg, [BX]` · `STORE [BX], reg` | 1 | `BX`, con A8 = 0: `000h`–`0FFh` | `E1 MAR ← BX` por el camino de direcciones; `E2` y `S1`, como en el directo | 9 |
| Salto | `JMP dir` · `JZ`, `JNZ`, `JC`, `JNC`, `JS` y `JNS dir` | 2 | `IR.op`, de 8 bits: el nuevo PC, en `00h`–`FFh` | `JMP`: `E1 PC ← IR.op`. Condicional: `E1` consulta el flag y `E2 PC ← IR.op` solo si se cumple. `S1`, sin escritura | 13 · 14 |
| Puerto | `IN reg, [KBD]` · `OUT [LCD], reg` | 1 | El puerto va implícito en el opcode: `KBD` = `00h` y `LCD` = `01h` | `E1 MAR ← puerto`. `IN`: `E2 MDR ← KBD` (`IO_R`) y `S1 reg ← MDR`. `OUT`: `E2 MDR ← reg` y `S1 LCD ← MDR` (`IO_W`) | 9 |

**Un programa con los siete modos.** Se escribe en el editor y se ejecuta
con **LOAD** y **RUN**:

```asm
        MOV BX, 40h        ; 000  11 40  inmediato: BX ← 40h
        LOAD AX, [BX]      ; 002  C0     indirecto por BX: AX ← M[040h] = 20h
        LOAD DX, [140h]    ; 003  27 40  directo, A8 = 1: DX ← M[140h] = 21h
        ADD AX, DX         ; 005  36     registro: AX ← 20h + 21h = 41h
        STORE [041h], AX   ; 006  28 41  directo, A8 = 0: M[041h] ← 41h
        OUT [LCD], AX      ; 008  B4     puerto: el LCD muestra «A» (41h)
        JMP fin            ; 009  A0 0D  salto: PC ← 0Dh
        MOV AX, 0FFh       ; 00B  10 FF  no se ejecuta
fin:    HLT                ; 00D  00     implícito
        ORG 40h
        DB 20h             ; 040
        ORG 140h
        DB 21h             ; 140, en la página 10
```

Al llegar a `HLT`: `AX = 41h`, `BX = 40h`, `CX = 0`, `DX = 21h`,
`M[041h] = 41h` y el LCD muestra `A`. `JMP` salta el `MOV AX, 0FFh`, así
que AX conserva 41h. Son 8 instrucciones y 89 micro-operaciones
(13 + 9 + 14 + 10 + 14 + 9 + 13 + 7), con 3 fallos de página, en las páginas
0, 2 y 10, y ninguna expulsión. En los 89 pasos, cada bus tiene como mucho un
emisor y ninguna micro-palabra incumple las reglas.

---

## 10. Ensamblador

Ensamblador de **dos pasadas** (la primera calcula direcciones y etiquetas,
la segunda resuelve operandos y escribe los bytes).

```
[etiqueta:] instrucción [operando[, operando]] [; comentario]
```

- Registros: `AX`, `BX`, `CX` y `DX`, nombres reservados.
- Números: `12` (decimal), `0Ch` o `0x0C` (hexadecimal), `1010b` (binario),
  `-1` (complemento a 2).
- Memoria: `[80h]`, `[1A0h]` o `[etiqueta]`, en todo el espacio virtual
  `000h`–`1FFh`; desde `100h` el ensamblador pone el bit A8 en el opcode.
- Destinos de salto e instrucciones: `000h`–`0FFh` (el PC es de 8 bits).
- Directivas: `ORG n` (seguir en la dirección `n`, hasta `1FFh`) y
  `DB a, b, …` (bytes de datos).
- Indirecto por BX: `LOAD reg, [BX]` y `STORE [BX], reg`, de 1 byte; la
  dirección es BX, en `000h`–`0FFh`. Solo BX sirve de base: `[AX]`, `[CX]`
  y `[DX]` dan error.
- Alias x86: `MOV reg, [dir]` = `LOAD`, `MOV [dir], reg` = `STORE` (también
  con `[BX]`), `JE` = `JZ`, `JNE` = `JNZ`.
- E/S: `IN reg, [KBD]` y `OUT [LCD], reg`; `KBD` y `LCD` son nombres
  reservados.

Errores detectados: instrucción desconocida, combinación de operandos no
soportada (por ejemplo `MOV CX, CX`), `INC`, `DEC` o `NOT` sin registro,
nombre reservado como etiqueta, valor que no cabe en 8 bits, etiqueta
repetida o no definida (las etiquetas no distinguen mayúsculas),
solapamiento de bytes, dirección fuera de `000h`–`1FFh` y código o salto
fuera de `000h`–`0FFh`.

### Subconjunto didáctico de C/C++

La hoja **C++ (subconjunto)** traduce un **subconjunto pequeño de C/C++** a
ASM de esta ISA. **No es un compilador de C++** ni usa programas externos:
el traductor está en el propio libro (`ModCSubset`). El ASM que genera entra
por el camino de siempre: se copia al editor del simulador y LOAD lo
ensambla y lo carga en las páginas virtuales.

| Admite | Cómo |
|---|---|
| Tipos | `int`, `char`, `unsigned char` y `uint8_t`, todos de **8 bits sin signo** (0–255) |
| Declaraciones | `int x;` o `int x = expr;`, una por línea y fuera de `if` y `while`. Se inicializan al ejecutarse (sin valor, a 0) |
| Asignaciones | `x = expr;` · `x += expr;` · `x -= expr;` · `x++;` · `x--;` · `++x;` · `--x;` |
| Expresiones | Valores unidos con `+` y `-`. Un valor es una variable o un número de 0 a 255 (decimal o `0x..`) |
| Condiciones | `a == b`, `a != b`, `a < b`, `a > b`, `a <= b`, `a >= b`: sin signo y una sola por condición |
| Control | `if (…) { … } else { … }` y `while (…) { … }`, con la `{` en la misma línea |
| Programa | `int main() { … }` es opcional; `return 0;` termina (`HLT`); comentarios con `//` |

No admite `for`, `do`, `switch`, `break`, funciones, punteros, arrays, `*`,
`/`, `%`, `&&`, `||`, textos ni entrada/salida (`cin`, `cout`, `printf`).
Cada uno da un error con su línea, que se marca en rojo.

**Cómo traduce.**

- La aritmética es módulo 256: `255 + 1 = 0` y `0 - 1 = 255`.
- Las variables son globales y viven en `100h`, `101h`… (página 8), hasta 32.
- `AX` acumula el resultado y `BX` lleva el segundo operando; `CX` y `DX` no
  se usan.
- Cada condición es un `CMP` seguido de un salto sin signo, que va al final
  del bloque (o al `else`) cuando la condición es falsa:

  | Condición | Instrucciones |
  |---|---|
  | `a == b` | `CMP a, b` · `JNZ` |
  | `a != b` | `CMP a, b` · `JZ` |
  | `a < b` | `CMP a, b` · `JNC` |
  | `a >= b` | `CMP a, b` · `JC` |
  | `a > b` | `CMP b, a` · `JNC` |
  | `a <= b` | `CMP b, a` · `JC` |

- El ASM generado tiene que caber en las **40 líneas** del editor del
  simulador (unas 15 a 20 sentencias). Si no cabe, el error lo dice.

Ejemplo *while: suma de 1 a n*, uno de los tres de la hoja:

```c
int main() {
    int n = 5;
    int i = 1;
    int suma = 0;
    while (i <= n) {
        suma += i;
        i++;
    }
    return 0;
}
```

Lo traduce a 19 instrucciones (34 bytes). Cada comentario lleva la línea de C
de la que sale:

```asm
MOV AX, 5    ; 3: int n = 5;
STORE [100h], AX
MOV AX, 1    ; 4: int i = 1;
STORE [101h], AX
MOV AX, 0    ; 5: int suma = 0;
STORE [102h], AX
L1: LOAD AX, [100h]    ; 6: while (i <= n) {
LOAD BX, [101h]
CMP AX, BX
JC L2
LOAD AX, [102h]    ; 7: suma += i;
LOAD BX, [101h]
ADD AX, BX
STORE [102h], AX
LOAD AX, [101h]    ; 8: i++;
INC AX
STORE [101h], AX
JMP L1    ; 9: }
L2: HLT    ; fin del programa
```

Al llegar a `HLT`, `suma` (`102h`) vale 15 e `i` (`101h`), 6. Los botones de
la hoja son **Abrir** (un ejemplo), **Compilar** (solo traduce), **Compilar y
cargar** (traduce, copia el ASM al editor y pulsa LOAD) y **Variables** (lee
los valores en memoria sin contar accesos).

---

## 11. Programas del catálogo y trazas

El **catálogo** del disco guarda los programas del libro y los del usuario,
y se edita desde la hoja ([editor CRUD](#editor-crud-del-catálogo)). Los del
libro:

| Programa | Qué muestra |
|---|---|
| 1. Multiplicación por sumas sucesivas | Bucle con `CMP` + `JZ` (traza abajo) |
| 2. c = a + b | El ejemplo de la diapositiva *Conexión con C++ y ASM* |
| 3. Mayor de dos números | `CMP` + `JC` |
| 4. Suma de un arreglo con [BX] | Direccionamiento indirecto: `LOAD DX, [BX]` en un bucle y `STORE [BX], AX` (traza abajo) |
| Programa 1 · A x B con CX y DX (desborde) | Los cuatro registros, un bucle decreciente (`DEC CX` + `JNZ`) y el desborde (`CF`) |
| Programa 2 · Eco del teclado en el LCD | Sondeo con `IN`, eco con `OUT` y la cola de 8 bytes |
| Programa 3 · Fallos de página y caché (FIFO/LRU) | Más páginas que marcos: reemplazo, write-back y cachés |
| Programa 4 · Presión del swap (16 páginas) | Las 16 páginas del swap con 7 marcos: write-back y swap lleno |
| Programa 5 · Del teclado al swap (write-back) | Una tecla leída por `IN` hasta el swap, etapa por etapa: página sucia y write-back |
| Programa 6 · Recorridos de la caché (L1/L2/RAM) | Cada caso alcanzable de L1I, L1D, L2 y RAM: llenados, aciertos, write-through, LRU e inclusión |
| Programa 7 · Demostración de todos los componentes | Una pasada corta por cada bloque del simulador, con su matriz de cobertura |

**Los que pide el enunciado** (apartado 3.2) son tres:

- *Programa 1 · A x B con CX y DX (desborde)*;
- *Programa 2 · Eco del teclado en el LCD*;
- *Programa 3 · Fallos de página y caché (FIFO/LRU)*.

Los programas 4 a 7 son demostraciones extra (#112–#115); los ejemplos 1
a 3 son ejemplos de clase y el 4 muestra el modo indirecto por BX. Las
pruebas automáticas cargan cada programa por su
nombre y comprueban sus resultados y que en cada ejecución se cumplen las
reglas de los buses.

**Qué se conservó y qué se retiró (#115).** La revisión del catálogo
retiró dos ejemplos que no añadían nada:

- *4. Cuenta regresiva*: el bucle con `DEC` y `JNZ` ya está en los
  programas 1 y 2 (el número 4 lo ocupa ahora *4. Suma de un arreglo con
  [BX]*, de EF-22);
- *5. Fibonacci hasta desbordar 8 bits*: el desborde con `ADD` y `JC` ya
  está en el programa 1.

Su código sigue en la versión v2.1.0 y en el historial. Se conservaron:

- **el ejemplo 1**, aunque el programa 1 también multiplica: es el programa
  por omisión, tiene la traza a mano de abajo y la del documento, y muchas
  pruebas lo usan;
- **el ejemplo 2**: es el de la diapositiva *Conexión con C++ y ASM*;
- **el ejemplo 3**: es el único en ensamblador con `CMP` y `JC`;
- los tres de la rúbrica y las demostraciones 4 a 7.

Los programas que guarda el usuario son de su libro: *Restore examples* no
los toca.

### Editor CRUD del catálogo

El panel del disco permite crear, abrir, editar, guardar, borrar y ejecutar
programas sin salir de la hoja. Cada cambio guarda el libro, así que sigue
ahí al cerrarlo y reabrirlo.

| Botón | Qué hace |
|---|---|
| **New** | Vacía el editor y el nombre de *Save as*. Con cambios sin guardar, el primer clic solo avisa y el segundo, o **Confirm**, los descarta |
| **Open** | Copia el programa elegido al editor y pone su nombre en *Save as* |
| **Save** | Guarda el editor con el nombre de *Save as*. Si ya existe (un ejemplo del libro o un programa tuyo), pregunta antes de reemplazarlo |
| **Delete** | Pregunta y, con **Confirm**, quita el programa elegido. Un ejemplo del libro también se puede borrar |
| **Restore examples** | Pregunta y, con **Confirm**, devuelve los 11 ejemplos de fábrica, con su texto y su orden. Tus programas se quedan |
| **Assemble & Run** | Ensambla el editor, lo carga y arranca RUN en un clic. Con un error no carga nada y marca la línea en rojo |
| **Confirm** / **Cancel** | Aparecen en la última fila del panel, con la pregunta, solo cuando hay algo que confirmar. **Cancel** lo deja todo como estaba |

- **Sin diálogos.** La pregunta vive en la hoja: un `MsgBox` bloquearía las
  pruebas automáticas.
- **Cancelar sin querer.** Cualquier otro botón del catálogo, elegir otro
  programa o escribir en el editor cancela la pregunta pendiente.
- **Ejemplos modificados.** Un ejemplo guardado con otro texto dice
  `edited` en la columna *Origin*, en ámbar, y el título del catálogo los
  cuenta. **Restore examples** sale de una copia de fábrica oculta en la hoja
  `_Ejemplos`: el libro la trae al generarse y nada la modifica.
- **Ensamblar sin ejecutar.** STEP y STEP INSTR siguen funcionando tras un
  **Load** o un **LOAD** normal.
- **Pruebas:** la sección 51 de `build/Verificar.ps1` recorre el ciclo
  completo, cierra y reabre el libro, y compara los ejemplos restaurados con
  los de un libro nuevo, texto y bytes.

### Multiplicación por sumas sucesivas (ejemplo 1)

`PROD = NUM1 × NUM2` con `NUM1 = 5` y `NUM2 = 3`: un bucle que resta 1 a
`NUM2` y suma `NUM1` al producto hasta que `NUM2` llega a cero.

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

        ORG 80h            ; datos
NUM1:   DB 5               ; 80: 05
NUM2:   DB 3               ; 81: 03
PROD:   DB 0               ; 82: 00  -> termina en 0Fh (15)
```

Traza de registros al final de cada instrucción, generada ejecutando el
programa en el libro (`build\Exportar-Doc.ps1`):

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

### Suma de un arreglo con [BX] (ejemplo 4)

Del catálogo: *4. Suma de un arreglo con [BX]*. Suma los 5 bytes de `ARR`
recorriéndolos con BX como puntero: es el ejemplo del direccionamiento
indirecto.

```asm
        MOV AX, 0      ; suma = 0
        MOV BX, ARR    ; BX apunta al primero (80h)
        MOV CX, 5      ; 5 elementos
bucle:  LOAD DX, [BX]  ; DX = M[BX] (indirecto)
        ADD AX, DX     ; suma += elemento
        INC BX         ; siguiente elemento
        DEC CX
        JNZ bucle
        STORE [BX], AX ; BX = 85h = SUMA
        HLT

        ORG 80h
ARR:    DB 3, 7, 12, 20, 9
SUMA:   DB 0
```

**Resultado, calculado a mano.** 3 + 7 + 12 + 20 + 9 = 51 (`33h`). Al
salir del bucle, BX ya pasó del último elemento (`84h`) a `85h`, que es
`SUMA`, así que `STORE [BX], AX` guarda allí el resultado.

| Al llegar a `HLT` | Valor |
|---|---|
| `SUMA` (`085h`) | 51 |
| AX · BX · CX · DX | 51 · `85h` (133) · 0 · 9 |
| Flags | ZF = 1 (el último `DEC CX`), CF = SF = OF = 0 |
| Instrucciones | 30: 3 `MOV`, 5 vueltas de 5 y `STORE` y `HLT` |
| Micro-operaciones | 310 = 3 × 13 + 5 × (9 + 10 + 9 + 9 + 14) + 9 + 7 |
| Fallos de página | 2: la página 0 (código) y la 4 (`080h`–`09Fh`), que trae el primer `LOAD DX, [BX]` |

La sección 52 de `Verificar.ps1` ejecuta este ejemplo contra la tabla y
comprueba cada micro-operación de `LOAD AX, [BX]` y `STORE [BX], CX`: el
`E1 MAR ← BX` por su camino, con `En_BX` y `Ld_MAR` en la micro-palabra.
También comprueba que los accesos a datos y el fallo de página son los
mismos que con un acceso directo, y las reglas de los buses (0
infracciones y 0 colisiones).

### Programa 1 · A x B con CX y DX (desborde)

`PROD = A × B` por sumas sucesivas, con un **bucle decreciente**: `AX = A`,
`BX = B`, `CX` = vueltas que faltan y `DX` = producto. `CX` empieza en `B` y
baja con `DEC CX`; `JNZ` repite el bucle mientras no llegue a 0. Es el
programa aritmético «con bucles decrecientes usando CX y saltos JNZ» que pide
el enunciado del Final. Si una suma pasa de 255, salta con `JC`: `PROD` queda
con la suma módulo 256, `DESB = 1` y `CF = 1`.

Con `B = 0`, `CMP CX, 0` y `JZ` saltan el bucle. Sin esa guarda, `DEC CX`
pasaría de `00h` a `FFh` y el bucle daría 256 vueltas.

```asm
        LOAD AX, [A]       ; AX = A
        LOAD BX, [B]       ; BX = B
        MOV CX, BX         ; CX = vueltas que faltan
        MOV DX, 0          ; DX = producto
        CMP CX, 0          ; B = 0: no hay vueltas
        JZ fin
bucle:  ADD DX, AX         ; CF = 1 si pasa de 255
        JC desborde
        DEC CX             ; ZF = 1 al llegar a 0; no toca CF
        JNZ bucle          ; quedan vueltas
        JMP fin
desborde: MOV AX, 1        ; MOV no toca los flags
        STORE [DESB], AX
fin:    STORE [PROD], DX
        HLT

        ORG 80h
A:      DB 12
B:      DB 10
PROD:   DB 0
DESB:   DB 0
```

| Entrada | Resultado al llegar a `HLT` |
|---|---|
| `A = 12`, `B = 10` | `AX = 12`, `BX = 10`, `CX = 0`, `DX = 120`; `PROD = 120`, `DESB = 0`, `CF = 0` |
| `A = 30`, `B = 10` (se escribe 30 en `080h` tras LOAD) | la novena suma da 270: `AX = 1`, `CX = 2` (quedaban 2 vueltas), `DX = 14`; `PROD = 14`, `DESB = 1`, `CF = 1` |
| `A = 12`, `B = 0` (se escribe 0 en `081h` tras LOAD) | sin vueltas: `CX = 0`, `DX = 0`; `PROD = 0`, `DESB = 0`, `CF = 0` |

### Programa 2 · Eco del teclado en el LCD

Lee `CANT` teclas de la cola del teclado y las repite en el LCD. `IN` da
`00h` con la cola vacía y no toca los flags, así que `CMP` + `JZ` siguen
esperando.

```asm
        LOAD CX, [CANT]    ; CX = teclas por leer
espera: IN AX, [KBD]       ; 00h si la cola está vacía
        CMP AX, 0
        JZ espera          ; vacía: seguir esperando
        OUT [LCD], AX      ; eco en el LCD
        DEC CX             ; ZF = 1 al terminar
        JNZ espera
        HLT

        ORG 80h
CANT:   DB 8
```

- **8 teclas** (`ABCDEFGH` en la cola): el LCD muestra `ABCDEFGH`, el cursor
  vuelve a `E8h` y la cola queda vacía.
- **9 teclas** (`CANT = 9`): al teclear `ABCDEFGHI` con la cola vacía, entran
  8 y la novena se rechaza a la vista (`Queue full (8 of 8)`). El programa
  repite las 8 y sigue esperando; la novena se teclea otra vez cuando hay
  sitio y aparece en la posición 0 del LCD (`IBCDEFGH`).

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

| Vuelta | FIFO | LRU | Reloj (*Clock*) |
|---|---|---|---|
| 1 | P0–P6 entran en M0–M6 (7 fallos sin expulsión). P8 → M0, expulsa P0 (la más antigua). La búsqueda de `DEC` (`012h`) falla: P0 → M1, expulsa P1 | P0–P6 entran en M0–M6. P8 → M1, expulsa P1 (P0 se acaba de usar en la búsqueda) | P0–P6 entran en M0–M6. P8: la manecilla da una vuelta poniendo `R = 0` y vuelve a M0: P8 → M0, sale P0. La búsqueda de `012h` falla: P0 → M1 (sale P1) |
| 2 | P1 → M2 (sale P2), P2 → M3 (sale P3), P3 → M4 (sale P4, sucia: write-back), P4 → M5 (sale P5), P5 → M6 (sale P6), P6 → M0 (sale P8), P8 → M1 (sale P0) y otra vez P0 → M2 en `012h` (sale P1) | P1 → M2 (sale P2), P2 → M3 (sale P3), P3 → M4 (sale P4, sucia: write-back), P4 → M5 (sale P5), P5 → M6 (sale P6), P6 → M1 (sale P8), P8 → M2 (sale P1) | P1 → M2 (sale P2), P2 → M3 (sale P3), P3 → M4 (sale P4, sucia: write-back), P4 → M5 (sale P5), P5 → M6 (sale P6). P6: otra vuelta poniendo `R = 0`; P6 → M0 (sale P8). P8: M1 tiene P0 con `R = 1` (segunda oportunidad), así que P8 → M2 (sale P1). La manecilla acaba en M3 |
| **Total** | **17 fallos, 10 expulsiones, 1 write-back** | **15 fallos, 8 expulsiones, 1 write-back** | **16 fallos, 9 expulsiones, 1 write-back** |

**Cachés** (aciertos/fallos; reglas de la [jerarquía de caché](#7-jerarquía-de-caché)). Cada página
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

### Programa 4 · Presión del swap (16 páginas) (#112)

Del catálogo: *Programa 4 · Presión del swap (16 páginas)*.

- El código ocupa las páginas 0 y 1 (`000h`–`03Ch`).
- Escribe un byte en la primera dirección de cada página de la 2 a la 15:
  la página *k* recibe *k*·11h, de `22h` en `040h` a `FFh` en `1E0h`.
- Son las **16 páginas del swap para 7 marcos paginables**: el marco 7 es de
  E/S y no aloja páginas.
- Al final lee otra vez las páginas 2 y 8, que ya habían salido de la RAM.

```asm
        MOV AX, 22h
        STORE [040h], AX  ; página 2
        MOV AX, 33h
        STORE [060h], AX  ; página 3
        ...               ; una pareja MOV / STORE por página, hasta la 15
        MOV AX, 0FFh
        STORE [1E0h], AX  ; página 15: la última del swap
        LOAD BX, [040h]   ; página 2 otra vez: vuelve del swap
        LOAD CX, [100h]   ; página 8 otra vez
        HLT
```

**Accesos.** Cada `MOV` hace 2 (opcode y operando), cada `STORE` y cada
`LOAD` 3 y `HLT` 1. En total, 14 × 2 + 14 × 3 + 2 × 3 + 1 = **77
traducciones**.

**Fallos de página** (marco libre de número más bajo; si no queda ninguno,
la víctima de la política):

- **Los siete primeros llenan los marcos 0–6:** la página 0 (código) y las
  2–7.
- **Desde la página 8, cada página nueva necesita una víctima.** Las páginas
  2–11 se escribieron (`D = 1`) y salen antes del final, así que cada una
  vuelve al swap con un write-back. Son **10 write-back con las dos
  políticas**.
- **FIFO saca también el código.** Saca la página 0 dos veces: la primera,
  cuando el código aún corre en ella, y su búsqueda de `01Ch` falla. Y saca
  la página 1 cuando `LOAD BX` trae la 2, así que la búsqueda siguiente
  falla. Total: **20 fallos y 13 expulsiones**.
- **LRU conserva la página del código en uso.** La 0 solo sale cuando ya no
  se usa, y la 1 nunca. Total: **18 fallos y 11 expulsiones**.
- **Reloj da segunda oportunidad.** La primera vuelta de la manecilla deja
  `R = 0` en todo, así que al principio se comporta como FIFO y saca el
  código. Pero en el fallo 18 la página 1 del código tiene `R = 1` y se
  salva. Total: **19 fallos y 12 expulsiones**, entre FIFO y LRU (tabla de
  abajo).
- **`LOAD BX, [040h]` demuestra el write-back:** la página 2 ya no está en la
  RAM y vuelve del swap con el `22h` escrito. Las tres políticas terminan
  con `BX = 22h`, `CX = 88h` y `AX = FFh`.

| Tras LOAD | Fallos | Expulsiones | Write-back | Traducciones | Páginas en RAM al llegar a `HLT` |
|---|:---:|:---:|:---:|:---:|---|
| FIFO | 20 | 13 | 10 | 77 | 1, 2, 8 y 12–15 (12–15 con `D = 1`) |
| LRU | 18 | 11 | 10 | 77 | 1, 2, 8 y 12–15 (12–15 con `D = 1`) |
| Reloj (*Clock*) | 19 | 12 | 10 | 77 | 1, 2, 8 y 12–15 (12–15 con `D = 1`) |

**Reloj, fallo a fallo** (calculado a mano: M = marco; la manecilla, después
del fallo):

| # | Acceso | Página → marco | Víctima | Write-back | Manecilla |
|---:|---|---|---|:---:|:---:|
| 1 | búsqueda de `000h` | P0 → M0 | — (marco libre) | — | 0 |
| 2–7 | `STORE` en las páginas 2–7 | P2 → M1 … P7 → M6 | — (marcos libres) | — | 0 |
| 8 | `STORE [100h]` | P8 → M0 | P0, tras una vuelta que deja `R = 0` en M0–M6 | no | 1 |
| 9 | búsqueda de `01Ch` | P0 → M1 | P2 | sí | 2 |
| 10 | `STORE [120h]` | P9 → M2 | P3 | sí | 3 |
| 11 | búsqueda de `020h` | P1 → M3 | P4 | sí | 4 |
| 12 | `STORE [140h]` | P10 → M4 | P5 | sí | 5 |
| 13 | `STORE [160h]` | P11 → M5 | P6 | sí | 6 |
| 14 | `STORE [180h]` | P12 → M6 | P7 | sí | 0 |
| 15 | `STORE [1A0h]` | P13 → M0 | P8, tras otra vuelta con `R = 0` en M0–M6 | sí | 1 |
| 16 | `STORE [1C0h]` | P14 → M1 | P0 | no | 2 |
| 17 | `STORE [1E0h]` | P15 → M2 | P9 | sí | 3 |
| 18 | `LOAD BX, [040h]` | P2 → M4 | P10 (en M3, la página 1 del código tiene `R = 1`: segunda oportunidad) | sí | 5 |
| 19 | `LOAD CX, [100h]` | P8 → M5 | P11 | sí | 6 |

**El swap solo recibe una página cuando sale de la RAM.** Al llegar a `HLT`,
el primer byte de las páginas 2–15 en el swap es
`22 33 44 55 66 77 88 99 AA BB 00 00 00 00`: las páginas 12–15 siguen
modificadas en la RAM (`CC DD EE FF`). RESET devuelve antes al swap las
páginas con `D = 1`, y entonces el swap queda lleno: el código en las
páginas 0 y 1 y `22 … BB CC DD EE FF` en las demás. La RAM queda vacía.

**Límites.** El swap tiene 512 B, que son 16 páginas: **no existe una página
16** y nada lo amplía.

- El ensamblador rechaza `STORE [200h], AX` (*Dirección fuera del espacio
  virtual (máxima 1FFh)*) y `ORG 200h`.
- También rechaza el código fuera de `000h`–`0FFh` (*El código debe ir en
  000h-0FFh*).
- Un LOAD que falla no deja ningún programa cargado.
- Durante la ejecución tampoco se puede pedir una dirección más allá: una
  instrucción solo lleva 8 bits de dirección más el bit A8, así que la
  dirección más alta es `1FFh`.

Para verlo: **Load** del programa 4, elegir *Policy* y pulsar RUN (o STEP
INSTR) con la vista **Disco**, que muestra el swap y la tabla de marcos.
Al llegar a `HLT`, comparar el swap con la tabla y pulsar RESET.

La sección 41 de `Verificar.ps1` comprueba los contadores, las páginas en
RAM, los bytes del swap antes y después de RESET y los límites. La sección
53 comprueba con Reloj esta tabla, fallo a fallo, y la del programa 3. La
sección 37 lo ejecuta con RUN: 413 micro-operaciones.

### Programa 5 · Del teclado al swap (write-back) (#113)

Del catálogo: *Programa 5 · Del teclado al swap (write-back)*. Sigue **una
tecla real** desde la cola del teclado hasta el swap por el camino que
existe en el simulador; no hay ningún atajo del teclado al disco. Reutiliza
la presión del programa 4 con un byte que entra por `IN`.

```asm
espera: IN AX, [KBD]      ; 00h si la cola está vacía
        CMP AX, 0
        JZ espera         ; vacía: seguir esperando
        STORE [040h], AX  ; página 2: la tecla, solo en RAM
        MOV BX, 33h
        STORE [060h], BX  ; página 3
        ...               ; un STORE por página, hasta la 7
        STORE [100h], BX  ; página 8: hay que sustituir
        LOAD CX, [040h]   ; página 2: vuelve del swap
        HLT
```

Para verlo: **Load** del programa 5, teclea una tecla (en la celda *Type* o
en el teclado en pantalla), elige *Policy* y pulsa RUN (o STEP INSTR). El
panel **Byte trace**, bajo el disco (vista **Todo**), marca cada etapa con
el sitio, el byte y la instrucción en que ocurre:

| Etapa | Qué pasa de verdad |
|---|---|
| 1. Cola del teclado | La tecla espera en la cabeza de la cola (`E0h`, en el marco 7 de E/S). |
| 2. IN | `En_KBD` pone la cabeza en el bus de datos y el MDR la carga. |
| 3. Registro | El S1 de `IN` la copia en `AX`. |
| 4. STORE | Con el MDR que lleva la tecla, la MMU traduce `040h` (página 2). |
| 5. RAM | La L1D es write-through sin write-allocate: el byte llega a la celda de la RAM. |
| 6. Página sucia | La página 2 queda con `D = 1`: **el swap sigue con `00h` en `040h`**. |
| 7. Write-back | La página 2 sale de la RAM y sus 32 bytes vuelven al swap: ahora `040h` tiene la tecla. |
| 8. Page-in | `LOAD CX, [040h]` trae otra vez la página 2 del swap: `CX` = la tecla. |

Debajo, **Held by** dice quién tiene el byte (registros, celda de la RAM,
swap) y **RAM / swap** compara los dos: en rojo mientras son distintos y en
verde cuando el write-back los iguala. Con *Animar datos*, cada etapa nueva
se resalta un momento en el panel y en su celda del mapa (la cola, el swap),
y *Seguir la acción* lleva la vista allí. Sin animar se anota lo mismo, sin
pausas: los resultados y los contadores no cambian.

**Cálculo** (con `A`, `41h`, en la cola antes de RUN). El código cabe en la
página 0 (`000h`–`017h`): 24 búsquedas de bytes de instrucción, 1 lectura y
7 escrituras, **32 traducciones** y 170 micro-operaciones. Los siete
primeros fallos llenan los marcos 0–6 con las páginas 0 y 2–7, y la página
8 necesita una víctima:

- **FIFO** saca primero la página 0 (limpia) en `STORE [100h]`. La búsqueda
  de `LOAD CX` (`015h`) la vuelve a pedir y entonces sale la página 2,
  sucia: **ese write-back lleva la tecla al swap**. El dato de `LOAD` trae
  la página 2 al marco 2 en lugar de la 3, también sucia (`33h` al swap).
- **LRU** conserva la página 0, que usa cada búsqueda, y saca la 2 en el
  mismo `STORE [100h]` (`013h`); después `LOAD` saca la 3.

| Tras LOAD | Fallos | Expulsiones | Write-back | Write-back de la tecla | Al llegar a `HLT` |
|---|:---:|:---:|:---:|---|---|
| FIFO | 10 | 3 | 2 | En la búsqueda de `LOAD CX` (`015h`) | `AX = CX = 41h`, `BX = 33h`; swap `040h = 41h` y `060h = 33h`; en RAM 0, 2 y 4–8 (4–8 con `D = 1`) |
| LRU | 9 | 2 | 2 | En `STORE [100h]` (`013h`) | Lo mismo |

**Antes del write-back la diferencia se ve.** Tras `STORE [040h]` la RAM
tiene `41h` en `020h` (página 2, marco 1) y el swap, `00h` en `040h`.
RESET o Power en ese momento también devuelven la página al swap antes de
vaciar la RAM (etapa 7, *RESET/Power*). Una `IN` posterior con otra tecla
empieza un recorrido nuevo, salvo que la tecla seguida esté en la RAM
esperando su write-back. Con el programa 2 (eco), el panel sigue cada tecla
hasta `AX`: `OUT` no escribe en la memoria.

La sección 42 de `Verificar.ps1` comprueba las etapas y su instrucción, el
panel, los contadores con las dos políticas, la misma ejecución con y sin
animación (y partida en dos, como tras PAUSE), un RESET pulsado durante RUN
y Power. La sección 37 lo ejecuta con RUN.

### Programa 6 · Recorridos de la caché (L1/L2/RAM) (#114)

Del catálogo: *Programa 6 · Recorridos de la caché (L1/L2/RAM)*. Es una
traza finita con los casos que permite la geometría real (L1I y L1D de una
línea, L2 de cuatro), sin cambiar ninguna política.

```asm
vuelta: LOAD AX, [A]   ; RAM -> L2 -> L1D; luego L2 HIT
        LOAD BX, [B]   ; misma línea: L1D HIT
        STORE [B], AX  ; write-through: L1D, L2 y RAM
        LOAD DX, [C]   ; otra línea: L1D pasa a C
        STORE [B], DX  ; L1D MISS, L2 HIT: L2 y RAM
        INC CX
        CMP CX, 2
        JNZ vuelta     ; 2a vuelta: L1 MISS, L2 HIT
        STORE [D], DX  ; L2 MISS: solo la RAM
        JMP fin        ; salta a otra línea de código
        ORG 018h
fin:    LOAD AX, [C]   ; 018h saca a C de L2 y de L1D
        HLT
```

El código está en la página 0 (marco 0: líneas `00h`, `08h`, `10h` y
`18h`). `A` y `B` (`040h`–`041h`), `C` (`048h`) y `D` (`050h`) están en la
página 2, que va al marco 1: líneas `20h`, `28h` y `30h`. Para verlo:
**Load** del programa 6 y RUN o STEP INSTR, con el panel **Cache path**
bajo L2.

**Traza razonada.** Son 49 accesos: 37 búsquedas, 7 lecturas de dato y 5
escrituras. Estos son los 18 que no son un acierto en L1I; los otros 31 sí
lo son.

| # | Acceso | Resultado | Por qué |
|---:|---|---|---|
| 1 | `I 00h` | L1I MISS, L2 MISS → RAM a la línea 0 de L2 | arranque en frío |
| 3 | `D 20h` | L1D MISS, L2 MISS → RAM a la línea 1 | primer `LOAD [A]` |
| 6 | `D 21h` | L1D HIT | `B` está en la línea de `A` |
| 9 | `W 21h` | L1D HIT, L2 HIT → RAM | write-through: L1D, L2 y RAM |
| 12 | `D 28h` | L1D MISS, L2 MISS → RAM a la línea 2 | `C` está en otra línea: L1D pasa a `C` |
| 13 | `I 08h` | L1I MISS, L2 MISS → RAM a la línea 3 | segunda línea de código; L2 queda llena |
| 15 | `W 21h` | L1D MISS, L2 HIT → RAM | L1D tiene `C`: cambian L2 y la RAM, L1D no |
| 21 | `I 00h` | L1I MISS, L2 HIT (línea 0) | segunda vuelta: el código vuelve de L2 |
| 23 | `D 20h` | L1D MISS, L2 HIT (línea 1) | `A` vuelve de L2; la RAM no se lee |
| 26, 29 | `D 21h`, `W 21h` | L1D HIT; L1D y L2 HIT | como 6 y 9 |
| 32, 33, 35 | `D 28h`, `I 08h`, `W 21h` | L1 MISS, L2 HIT | la L2 sigue sirviendo la vuelta |
| 42 | `I 10h` | L1I MISS, L2 MISS → RAM; sale `00h` (LRU) | el operando de `STORE [D]` está en otra línea |
| 43 | `W 30h` | L1D MISS, L2 MISS → solo la RAM | sin write-allocate: la línea no se carga |
| 46 | `I 18h` | L1I MISS, L2 MISS → RAM; sale `28h`, **también de L1D** | inclusión |
| 48 | `D 28h` | L1D MISS, L2 MISS → RAM; sale `08h` | `C` hay que volver a leerlo de la RAM |

**Por qué sale `C` en el acceso 46.** Los aciertos en L1 no pasan por L2 ni
renuevan su LRU. En la segunda vuelta, después de leer `C` (32), se usan la
línea `08h` (33) y la de `A` (35, la escritura). Al salir del bucle, `10h`
saca `00h`, la más antigua, y `18h` saca `28h`. Esa es la línea de `C`, que
seguía en L1D: por inclusión sale también de L1D, y `LOAD AX, [C]` tiene
que volver a la RAM.

| Tras LOAD | Aciertos / fallos | Al llegar a `HLT` |
|---|---|---|
| L1I | 31 / 6 | `18h` |
| L1D | 4 / 8 | `28h` |
| L2 | 8 / 8 | `10h`, `20h`, `18h` y `28h` |
| RAM | 7 líneas leídas (56 B) y 5 bytes escritos | `B` = `D` = `33h` |

Además: 264 micro-operaciones, 2 fallos de página (páginas 0 y 2) y ninguna
expulsión de página; `AX = BX = DX = 33h` y `CX = 2`. Los casos que no caben
en este programa están en otros:

- la E/S no pasa por la caché: `IN` y `OUT` usan el marco 7, que no se
  cachea;
- la invalidación por un marco reutilizado se ve en el programa 5 con FIFO:
  `STORE [100h]` lleva la página 8 al marco 0, y sus tres líneas de código
  salen de L2 y de L1I;
- editar un byte en la matriz invalida su línea.

La sección 43 de `Verificar.ps1` comprueba los 49 accesos uno por uno, el
panel, la narración y las rutas, y el estado final. También compara la
ejecución con y sin animación y prueba las invalidaciones, RESET y Power.
La sección 37 lo ejecuta con RUN.

### Programa 7 · Demostración de todos los componentes (#115)

Del catálogo: *Programa 7 · Demostración de todos los componentes*. Es una
pasada corta, de 13 instrucciones y 147 micro-operaciones, por cada bloque
del simulador. Lo que no cabe en un programa tan corto está en los pasos
guiados de la matriz.

```asm
espera: IN AX, [KBD]   ; 00h si la cola está vacía
        CMP AX, 0
        JZ espera      ; vacía: seguir esperando
        OUT [LCD], AX  ; eco de la 1a tecla
        IN BX, [KBD]   ; la 2a tecla (la sigue el Byte trace)
        OUT [LCD], BX
        MOV CX, AX
        ADD CX, BX     ; 41h + 42h = 83h: SF = 1, OF = 1
        STORE [SUMA], CX  ; página 2: fallo; solo RAM
        LOAD DX, [SUMA]   ; RAM -> L2 -> L1D
        STORE [TECLA], BX ; L1D HIT: write-through
        ADD DX, 7Dh    ; 83h + 7Dh = 00h: ZF = 1, CF = 1
        HLT
        ORG 040h       ; página 2
SUMA:   DB 0
TECLA:  DB 0
```

**Cómo verlo.**

1. **Load** del programa 7 y vista **Todo**.
2. Teclea `AB`, en la celda *Type* o en el teclado en pantalla.
3. Pulsa RUN con *Animar datos*, o STEP INSTR para ir instrucción a
   instrucción. Sin teclas, el programa espera en el bucle.
4. Al llegar a `HLT`, pulsa **RESET**: la página 2 vuelve al swap.
5. Pulsa **Power** dos veces, teclea `CD` y pulsa RUN: el programa sigue en
   el swap.

**Duración.** En el Excel de pruebas, minimizado, RUN sin animar tardó unos
29 s (196 ms por micro-operación) y con *Animar datos* a velocidad 10, unos
2 minutos (115 s). En una ventana visible va más despacio, porque Excel
repinta el mapa; esa medida aún no se ha hecho.

**Matriz de cobertura.** El programa 7 lo comprueba la sección 44 de
`Verificar.ps1`; los pasos guiados, las secciones de sus programas. Cada
evidencia es un valor o un contador que la CPU deja, no un color.

| Componente | Paso | Qué se ve | Resultado esperado | Evidencia |
|---|---|---|---|---|
| Catálogo y LOAD | **Load** del programa 7 | el programa en el editor y en las páginas 0 y 2 del swap | 21 bytes: 19 de código en `000h`–`012h` y 2 de datos en `040h`–`041h` | §44 |
| Teclado y su cola | `AB`; `IN AX` e `IN BX` | la cola `E0h`–`E7h`, `En_KBD`, el MDR | `AX = 41h`, `BX = 42h`; cola vacía (`H=2 T=2 N=0`) | §44 |
| LCD | `OUT [LCD], AX` y `OUT [LCD], BX` | `Ld_LCD` y el búfer `E8h`–`EFh` | el LCD muestra `AB` | §44 |
| ALU y flags | `ADD CX, BX` y `ADD DX, 7Dh` | Operand 1 y 2, Operation y los flags | `CX = 83h` con SF = OF = 1; `DX = 00h` con ZF = CF = 1 | §44 |
| Registros y bus interno | `MOV`, los XFER de cada instrucción | los chips de AX–DX, TMP1 y TMP2 | `AX = 41h`, `BX = 42h`, `CX = 83h`, `DX = 00h` | §44 |
| Micro-palabra, buses y tri-estado | cada micro-operación | *Control word*, los buses y los buffers | 147 pasos: la palabra derivada coincide con los buses, un solo emisor por bus y 0 infracciones | §44 |
| MMU y fallos de página | la primera búsqueda y `STORE [SUMA]` | el panel MMU y la tabla de marcos | 22 traducciones; 2 fallos (páginas 0 y 2 a los marcos 0 y 1), sin expulsiones | §44 |
| Cachés | búsquedas, `LOAD` y `STORE` | L1I, L1D, L2 y *Cache path* | L1I 16/3, L1D 1/2, L2 1/5; `STORE [TECLA]` con L1D HIT y write-through | §44 |
| Byte trace | `IN BX` y luego `STORE [TECLA], BX` | etapas 1 a 6: la tecla en la RAM, el swap aún con `00h` | etapa 6, `42h` en `021h` | §44 |
| Swap y write-back | RESET tras `HLT` | el swap en `040h`–`041h` | `83 42` en el swap; etapa 7 *RESET/Power* | §44 |
| Power | Power dos veces, `CD` y RUN | arranque en frío con el programa en el swap | `AX = 43h`, `BX = 44h`, `CX = 87h`, `DX = 04h` con CF = 1; LCD `CD` | §44 |
| Animación | RUN con y sin *Animar datos* | los recorridos de #113 y #114 | los mismos accesos y el mismo estado | §44 |
| Reemplazo y write-back al expulsar | programas 4 y 5 | FIFO y LRU, el swap | sus tablas, más arriba | §41, §42 |
| L2 reutilizada, LRU e inclusión | programa 6 | *Cache path* | su traza, más arriba | §43 |
| Fallos de página y caché del enunciado | programa 3 | FIFO y LRU | su tabla, más arriba | §30 |
| C/C++ | hoja C++: *Aritmética: a + b - c*, **Compilar y cargar** y RUN | **Variables** | `a = 200`, `b = 100`, `c = 50`, `r = 4` | §40, §44 |

**Cálculo** (con `AB`). Son 19 búsquedas de bytes de instrucción, 1 lectura
y 2 escrituras: 22 traducciones. Las líneas de código `00h`, `08h` y `10h`
fallan en L1I y en L2 y entran desde la RAM. `STORE [SUMA]` falla en L1D y
L2, y sin write-allocate solo escribe la RAM. `LOAD DX, [SUMA]` trae la
línea `20h` a L2 y L1D, y por eso `STORE [TECLA]` acierta en L1D y en L2.
Total: L1I 16/3, L1D 1/2, L2 1/5 y la RAM, 4 líneas leídas y 2 bytes
escritos.

La sección 44 comprueba cada fila del programa 7: el estado a mitad y al
final, los 22 accesos a la caché, la micro-palabra y el tri-estado en los
147 pasos, RESET, Power, el paso de C/C++ y que con y sin animación todo
sale igual. La sección 37 lo ejecuta con RUN.

---

## 12. Consola del sistema

Junto al teclado y el LCD hay una consola negra con 19 líneas a la vista y un
historial de 400. La orden se escribe tras el `>` y se ejecuta con **Enter**
o con **Send**. Colores: **verde** la orden y lo que sale bien, **cian** la
información, **ámbar** los avisos y **rojo** los errores.

Cada orden llama a la misma rutina que su botón o su panel (STEP, RUN,
RESET, el catálogo, la cola del teclado) y dice qué hizo y dónde mirarlo. El
LCD sigue siendo la salida de los programas.

| Orden | Alias | Argumentos | Qué hace |
|---|---|---|---|
| `AYUDA` | `HELP` | | lista las órdenes |
| `LIMPIAR` | `CLEAR` | | borra la consola |
| `ESTADO` | `STATUS` | | estado de la CPU y del programa |
| `CATALOGO` | `CATALOG` | | programas del disco: `[n]` y el elegido con `*` |
| `ABRIR` | `OPEN` | `n` | abre el programa `n` (o por nombre) en el editor |
| `VERIFICAR` | `VERIFY` | | ensambla el editor sin cargarlo |
| `CARGAR` | `LOAD` | | carga el programa elegido en las páginas virtuales |
| `PASO` | `STEP` | `[n]` | `n` micro-operaciones (STEP) |
| `INSTR` | `INSTR` | | una instrucción completa (STEP INSTR) |
| `EJECUTAR` | `RUN` | | el programa hasta `HLT` o PAUSE (RUN) |
| `PAUSA` | `PAUSE` | | detiene un RUN en marcha |
| `RESET` | `RESET` | | registros y PC a cero (RESET) |
| `REG` | `REGS` | | registros y flags |
| `MEM` | `MEM` | `dir [n]` | `n` bytes desde la dirección virtual `dir` |
| `PAGINAS` | `PAGES` | | páginas en RAM, marcos y contadores de la MMU |
| `CACHE` | `CACHE` | | líneas y contadores de L1I, L1D y L2 |
| `TECLA` | `KEY` | `texto` | teclea el texto en la cola del teclado (8 B) |

`TECLA abc` deja `61 62 63` en `E0h`–`E2h`; lo que no cabe en la cola, o no
es ASCII imprimible, aparece en rojo con el motivo.

---

## 13. Construir y probar

Requisitos: Excel para Windows y la opción *Confiar en el acceso al modelo de
objetos de proyectos de VBA* (Opciones → Centro de confianza → Configuración
de macros). Cierra el `.xlsm` antes de regenerarlo.

```powershell
powershell -ExecutionPolicy Bypass -File build\Generar-Simulador.ps1
powershell -ExecutionPolicy Bypass -File build\Verificar.ps1
powershell -ExecutionPolicy Bypass -File build\Exportar-Doc.ps1
```

- `Generar-Simulador.ps1` construye el libro desde `vba/` y `build/`.
- `Verificar.ps1` agrupa las pruebas en secciones numeradas: ALU y flags,
  ensamblador, ejemplos, memoria virtual, MMU, fallos de página, cachés,
  buses, micro-palabra, E/S, catálogo, programas 1–3, consola, formatos de
  la matriz y hoja Teoria, entre otras. Si alguna falla, termina con código
  de salida 1. Con `-Secciones "9,28-30"` corre solo esas secciones; si
  pides la 8, la 20 o la 25, añade sola la 3, la 19 o la 23, de las que
  dependen. Al final resume, por sección, las correctas, las fallidas, los
  segundos y la memoria: la comprometida del sistema, la privada de Excel y
  la de GPU compartida, que con gráficos integrados también sale de la RAM.
- `Exportar-Doc.ps1` regenera, desde el libro, la tabla de la ISA, la traza
  del ejemplo 1, la especificación de la micro-palabra y sus ecuaciones de
  activación: en español en `README.md` y en inglés en `README_EN.md`.
- `Comprobar-Docs.ps1` comprueba, sin Excel, que los documentos en español e
  inglés coinciden: las mismas secciones numeradas, los bloques generados,
  los enlaces relativos y sus anclas, que los documentos en inglés enlacen
  los de inglés, que las tablas generadas en inglés no tengan términos en
  español y que cada imagen de `docs/img` exista, pese 250 KB o menos, lleve
  texto alternativo y se use en los dos idiomas. También exige los mismos
  diagramas Mermaid en los dos idiomas, y al menos 7 en cada README.
- `Capturas-Manual.ps1` regenera con un solo comando las capturas del libro
  que ilustran este README y los manuales (`docs/img`). Las de la instalación
  se hacen a mano en Windows.
- `Comprobar-Capsulas.ps1` revisa las fichas de `capsulas/` y, en las
  cápsulas listas, la duración, los títulos y las pistas de subtítulos ES/EN
  ([formato de las cápsulas](capsulas/README.md)).
- `Comprobar-Sitio.ps1` monta el portal tal como se publica y comprueba sus
  páginas, los textos en los dos idiomas y sus enlaces.
- `Comprobar-Layout.ps1` comprueba la geometría del mapa sin abrir Excel.
- `Comprobar-Vba.ps1` revisa el VBA sin abrir Excel: solo ASCII,
  `Option Explicit`, las declaraciones de módulo antes del primer
  procedimiento y que cada identificador se escriba siempre igual. VBA
  unifica las mayúsculas en todo el proyecto; si `vba/` escribe un nombre de
  dos maneras, el libro deja de coincidir con `vba/`.

**Integración continua.** GitHub Actions corre cuatro workflows, ninguno con
Excel:

| Workflow | Cuándo | Qué comprueba |
|---|---|---|
| `comprobaciones.yml` | Cada push y cada PR | En Windows, la sintaxis de los scripts de `build/`, la geometría del mapa, la paleta y el VBA; en Linux, la documentación (`Comprobar-Docs.ps1`) |
| `capsulas.yml` | Cambios en `capsulas/` | Las 8 fichas y las pistas de las cápsulas listas, más una autoprueba con casos rotos |
| `cuantica.yml` | Cambios en `cuantica/` | Python 3.12 con las versiones fijas: las pruebas de pytest, un control negativo (sin la CNOT las pruebas fallan) y `bell.py`, cuyo circuito e histograma quedan como artefacto |
| `sitio.yml` | Cada PR y cada push a `develop` | El portal montado, sus textos ES/EN y sus enlaces, con su autoprueba; un push a `develop` lo publica en GitHub Pages |

La batería con Excel se corre en local, porque los runners de GitHub no
tienen Office: para una tarea bastan sus secciones, y la batería completa
queda para el cierre de cada lote o versión.

### Regla de integración del libro

`SimuladorCPU8bits.xlsm` es un archivo **generado y binario**: se construye
desde `vba/` y `build/`, y Git no puede combinar dos versiones distintas.

1. **Las ramas `feature/` y `bugfix/` llevan fuentes y recursos de marca**
   (`vba/`, `build/`, `docs/`, `assets/branding/` y los README), nunca el `.xlsm`.
   Los recursos de marca requeridos se versionan; `imgs/` queda local e ignorado.
2. **Para ver o probar una rama se genera una vista previa fuera del
   repositorio**, que no se versiona:

   ```powershell
   powershell -ExecutionPolicy Bypass -File build\Generar-Simulador.ps1 -Salida "$env:TEMP\SimuladorCPU8bits-preview.xlsm"
   powershell -ExecutionPolicy Bypass -File build\Verificar.ps1 -Libro "$env:TEMP\SimuladorCPU8bits-preview.xlsm"
   ```

3. **Solo el integrador regenera el libro del repositorio**, Leonardo
   ([@Duranzzz](https://github.com/Duranzzz)), al preparar cada versión:
   abre `release/<versión>` desde `develop`, genera el libro y lo verifica.
   El libro entra en el commit solo si `Verificar.ps1` termina sin fallos, y
   la rama `release` se integra en `main` y vuelve a `develop` mediante PR.
4. **Un conflicto en el `.xlsm` nunca se resuelve eligiendo una copia**: se
   regenera el libro desde las fuentes integradas.

### Estructura del repositorio

```
SimuladorCPU8bits.xlsm     El simulador (libro generado; ver la regla de integración)
README.md · README_EN.md   Esta documentación, en español e inglés
LICENSE · NOTICE.md        Licencia MIT y lo que no cubre: marcas, logo y fotos
docs/MANUAL.md             Manual de uso
docs/MANUAL_EN.md          Manual de uso en inglés
docs/img/                  Capturas del README y los manuales (Capturas-Manual.ps1)
docs/cuantica/             Capítulos de teoría y de hardware cuántico (ES/EN)
docs/AUDITORIA-PARCIAL2.md Auditoría de la versión del Segundo Parcial
docs/Defensa-Final.html    Diapositivas de la defensa del Final (ES/EN, sin conexión)
docs/*-P2.*                Documento y defensa del Segundo Parcial (historia)
cuantica/                  Estado de Bell con Qiskit: bell.py, pruebas y resultados
capsulas/                  Fichas, guiones y subtítulos de las 16 cápsulas
site/                      Portal de GitHub Pages: páginas, estilos, scripts y textos ES/EN
assets/branding/           Logos del equipo y UCB con su procedencia
imgs/                      Imágenes/evidencias locales, ignoradas por Git
.github/workflows/         Comprobaciones, cápsulas, cuántica y portal en GitHub Actions
build/
├── Layout.ps1             Mapa del sistema: zonas, paneles, vistas y cableado
├── Generar-Simulador.ps1  Construye el libro completo
├── Verificar.ps1          Pruebas por secciones
├── Exportar-Doc.ps1       Regenera la tabla ISA, la traza, la micro-palabra y sus ecuaciones en los README
├── Comprobar-Layout.ps1   Geometría del mapa, sin Excel
├── Comprobar-Paleta.ps1   Paleta frente al logo y contraste
├── Comprobar-Docs.ps1     Paridad de la documentación en español e inglés, sin Excel
├── Comprobar-Capsulas.ps1 Fichas y subtítulos de las cápsulas, sin Excel
├── Comprobar-Sitio.ps1    Portal montado: páginas, textos ES/EN y enlaces
├── Comprobar-Vba.ps1      VBA sin Excel: ASCII, declaraciones y mayúsculas
├── Captura.ps1            Imagen PNG de una hoja o de un rango
├── Capturas-Manual.ps1    Las capturas de docs/img, con un solo comando
├── Emitir-Svg.ps1         Vista previa SVG del mapa
├── Probar-Vba.ps1         Recarga solo el VBA sobre un libro generado
├── Diagnosticar-Vba.ps1   Localiza el módulo que rompe la compilación
├── Pdf-A-Png.ps1          Rasteriza un PDF (lo usan Captura.ps1 y Capturas-Manual.ps1)
└── Comun.ps1              Instancia de Excel propia y utilidades
vba/
├── ModISA.bas             Tabla de instrucciones (ROM de decodificación)
├── ModCPU.bas             Registros, flags y ALU
├── ModSecuenciador.bas    Control Unit: microprogramas y log
├── ModControl.bas         Micro-palabra y reglas de los buses
├── ModBus.bas             Bus externo y buffers tri-estado
├── ModAcceso.bas          Interfaz de acceso: MMU, caché y RAM
├── ModVirtual.bas         Swap, tabla de marcos, MMU y fallos de página
├── ModCache.bas           Cachés L1I, L1D y L2, sus paneles y sus recorridos
├── ModMemoria.bas         RAM en 8 marcos: matriz, formatos e inspector
├── ModES.bas              Teclado y LCD
├── ModEnsamblador.bas     Ensamblador de dos pasadas
├── ModCSubset.bas         Subconjunto didáctico de C/C++ (hoja C++)
├── ModCatalogo.bas        Catálogo de programas del disco
├── ModConsola.bas         Consola del sistema
├── ModEditor.bas          Colores del editor
├── ModAnimacion.bas       Buses, dato viajero y velocidad
├── ModRecorrido.bas       Recorrido de la tecla de IN hasta el swap
├── ModVista.bas           Vistas del mapa y seguimiento de la acción
├── ModInterfaz.bas        Botones, hoja Teoria y API de pruebas
├── ModUtil.bas            Formatos y textos
├── HojaSimulador.cls.txt  Eventos de la hoja
└── ThisWorkbook.cls.txt   Eventos del libro
```

---

## 14. Gestión del proyecto

**Kanban.** Las tareas del Final están en el
[Project 9](https://github.com/users/Duranzzz/projects/9) de GitHub Projects,
público, con las columnas *Backlog*, *To Do*, *In Progress*,
*In Review / Testing* y *Done*. Cada tarea es un issue con descripción,
objetivo, criterios de aceptación, pruebas, responsable, prioridad,
estimación e hito.

**Gitflow.**

```mermaid
gitGraph
    commit id: "Primer Parcial"
    branch develop
    checkout develop
    branch feature/usuario/tema
    checkout feature/usuario/tema
    commit id: "tarea"
    checkout develop
    merge feature/usuario/tema id: "Revisor asignado"
    branch release/version
    checkout release/version
    commit id: "libro generado y verificado"
    checkout main
    merge release/version id: "entrega"
    checkout develop
    merge release/version id: "merge-back"
```

- `main` guarda las entregas y `develop` integra el trabajo.
- Cada tarea se desarrolla en su rama: `feature/<usuario>/<tema>` o, para
  correcciones, `bugfix/<usuario>/<tema>`, y vuelve a `develop` mediante un
  pull request.
- Cada pull request enlaza la issue correspondiente en GitHub y tiene un
  revisor asignado. La revisión y su resultado se registran en el historial
  del PR. En el Segundo Parcial se registraron aprobaciones por delegación.
  Una asignación identifica a la persona que debe revisar el PR.
- **En el Final**, cada pull request se abre desde la cuenta de su
  responsable, se aprueba desde la del revisor asignado, que es otro
  integrante, y lo integra Leonardo en `develop`. Cada tarjeta recorre el
  tablero en orden: *Backlog*, *To Do*, *In Progress*, *In Review / Testing*
  y *Done*, y solo llega a *Done* con la evidencia de sus pruebas.
- Cada tarjeta trae su prueba de cierre. La batería con Excel, los
  comprobadores sin Excel y los workflows de la integración continua son la
  evidencia que se cita en cada PR.
- Cada versión se prepara en `release/<versión>`: es la única rama en la que
  se regenera el libro.
- Los commits siguen el formato `tipo(ámbito): descripción` (`feat`, `fix`,
  `docs`, `test`, `chore`…) y citan su issue.

---

## 15. Decisiones de diseño

- **Las láminas y el ejemplo de la asignatura como referencia.** La
  disposición de la CPU y la explicación del ciclo de instrucción siguen las
  láminas y el ejemplo de la asignatura. La bibliografía del material de
  clase cita *Informática básica*. En la [sección 17](#17-bibliografía) se
  incluyen lecturas complementarias para el camino de datos, el control y
  la jerarquía de memoria.
- **La lámina como base, los nombres en inglés.** El diagrama respeta la
  disposición de la lámina de clase, pero los componentes usan su nombre
  técnico en inglés (`MAR`, `MDR`, `Decoder`, `Sequencer`…); la tabla de la
  [sección 4](#4-arquitectura) y la hoja Teoria dan la equivalencia. En la
  lámina RDM es el registro de **direcciones** y RIM el de **datos**; el
  audio del vídeo los intercambia en algún momento, y aquí se sigue la
  diapositiva, coherente con `RDM ← C.P.` y `RIM ← M(RDM)`.
- **Bus interno de datos.** Con cuatro registros de propósito general, la ALU
  y el MDR, los buses punto a punto se volvían una maraña; el bus compartido
  es además el modelo de los diagramas del 8085/8086 de las diapositivas.
- **El PC se incrementa en la ALU**, como en la lámina, en dos ciclos y sin
  tocar los flags. El ejemplo 1 tarda 470 ciclos (408 con un incrementador
  propio).
- **El operando se busca en DECODE** («preparar los operandos»), como los
  ciclos de lectura de operando del 8085.
- **`HLT = 00h`**: una zona vacía detiene la CPU.
- **Flags con semántica x86**, porque el parcial pide una «x86 de 8 bits».
- **Cachés detrás de la MMU** (con la dirección física): dos páginas
  virtuales nunca comparten línea por error.
- **Estado en hojas ocultas**, no en variables de VBA: sobrevive a un
  reinicio del proyecto VBA.
- **Mapa plano y amplio.** La hoja es un mapa grande que se recorre con
  vistas y zoom, sin paneles inmovilizados; los textos que hay que leer se
  leen en las vistas de detalle o acercando el zoom.

---

## 16. Identidad del equipo

**«En mi compu sí le daba»**: Leonardo (`Duranzzz`), Luna (`Luugallego17`)
y Belén (`belenmejia07`).

- **Nombre:** se escribe siempre así, con tilde en «sí»; dentro de una frase
  va entre comillas latinas.
- **Logo:** [`assets/branding/team-logo.jpeg`](assets/branding/team-logo.jpeg), un chip con una matriz de
  8 × 8 bits, una marca de verificación en verde y el cursor de memoria en
  ámbar. Se usa entero y sobre su propio fondo oscuro, sin recortarlo,
  deformarlo ni cambiarle los colores, con un margen libre de al menos el
  10 % de su ancho y a 2,5 cm (unos 100 px) de ancho o más.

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

### Dónde se aplica

| Pieza | Cómo |
|---|---|
| Hoja *Simulador* | Banda de cabecera en fondo, con el logo y el nombre en crema. El mapa, la matriz, el editor y el log siguen claros |
| README | Esta sección: nombre, logo y paleta |
| Documento | Portada oscura con el logo; cuerpo claro, con acentos en verde de 18 pt o más |
| Diapositivas | Tema claro; portada y separadores de sección con la banda oscura |

### Reglas de uso

1. **Legibilidad en el proyector:** la zona de simulación queda clara; la
   paleta oscura se limita a la banda de cabecera y a las áreas de título.
2. **Sobre fondo oscuro**, el texto va en crema, el secundario en gris, y el
   verde y el ámbar sirven para destacar.
3. **Sobre fondo claro**, el texto va en `#0E1B14`; el verde solo en texto
   grande (18 pt, o 14 pt en negrita) y sobre blanco; el ámbar y el gris
   nunca como texto sobre claro.
4. **Sobre un relleno** verde, ámbar o gris, el texto va en `#0E1B14`.
5. **El verde y el ámbar contrastan poco entre sí** (1,42:1) y se confunden
   con algunos tipos de daltonismo: un estado nunca se distingue solo por ese
   par de colores.
6. **La paleta no sustituye los colores funcionales del simulador** (buses,
   ruta activa, registro que cambia), que siguen la leyenda del mapa.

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

---

## 17. Bibliografía

Material de la asignatura, en el que se basan la disposición de la CPU y la
explicación del ciclo de instrucción:

- Alcalde Lancharro, E., y García López, M. *Informática básica*. McGraw-Hill.
  Es la bibliografía que cita el material de clase (la diapositiva
  «Bibliografía» del vídeo de J. Filippi), sin indicar la edición. El
  [catálogo REBIUN](https://catalogo.rebiun.org/OpacDiscovery/public/catalog/detail/pdf?detailId=b2FpOmNlbGVicmF0aW9uOmVzLmJhcmF0ei5yZW4vMjk2MDA4OQ)
  registra la 2.ª edición, de 1994 (ISBN 8448118510).
- Filippi, J. (2020, 15 de junio). *2 Estructura de un computador Ciclo de
  Instrucción Ej1* [Video]. YouTube. https://www.youtube.com/watch?v=q4MAxVeNny4
- Diapositivas de la materia: *Ciclos del CPU*, *Hitos y Registros* y
  *Componentes*.

### Lecturas complementarias

Referencias de consulta de esta etapa, como respaldo teórico; el diseño del
Segundo Parcial siguió el material de la asignatura.

- Patterson, D. A., y Hennessy, J. L. *Computer Organization and Design
  RISC-V Edition: The Hardware/Software Interface* (2.ª ed.). Morgan
  Kaufmann. ISBN 9780128203316. Procesador, control y jerarquía de memoria
  (capítulos 4 y 5 y apéndice C).
  [Ficha de Elsevier](https://shop.elsevier.com/books/computer-organization-and-design-risc-v-edition/patterson/978-0-12-820331-6).
- Stallings, W. *Computer Organization and Architecture: Designing for
  Performance* (11.ª ed.). Pearson, 2019. ISBN 9780134997193. Buses, caché y
  memoria.
  [Ficha de Pearson](https://www.pearson.com/en-us/subject-catalog/p/computer-organization-and-architecture/P200000003394/9780134997193).
- Harris, D. M., y Harris, S. L. *Digital Design and Computer Architecture*
  (2.ª ed.). Morgan Kaufmann. ISBN 9780123944245. Lógica secuencial,
  microarquitectura multiciclo, caché y memoria virtual (capítulos 3, 7 y 8).
  [Ficha de Elsevier](https://shop.elsevier.com/books/digital-design-and-computer-architecture/harris/978-0-12-394424-5).
