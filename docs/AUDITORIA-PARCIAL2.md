# Auditoría de cumplimiento del enunciado del Segundo Parcial

Revisión, instrucción por instrucción, del enunciado `parcial2.pdf` frente a la
versión publicada **v2.1.0** del simulador (tarea T52, issue #109). Es un
informe: no cambia el libro, las fuentes ni otros documentos.

## Identidad de lo auditado

| Qué | Identidad |
|---|---|
| Enunciado | `parcial2.pdf`, 4 páginas, SHA-256 `8f6e8c3d6b784c247be0d07a9cc32eb31184579f839625acda872bbe88f74ac3` (material local, fuera del repositorio) |
| Versión auditada | Etiqueta `v2.1.0`: commit `a310988` (2026-10-27), integrado en `develop` por `77cf1f5` (PR #108) |
| Libro | `SimuladorCPU8bits.xlsm`, 613 699 bytes, SHA-256 `74FD4EF375D512842EF0966CBB3AB324FA2CD50D73F0BDFC5D3F5675B7E9BE8A` |
| Batería de ese libro | 491 comprobaciones correctas y 0 fallidas, 37 de 37 secciones (1–25, 27–38), código de salida 0; ejecutada del 2026-10-26 23:48 al 2026-10-27 00:20 sobre copias idénticas del libro |
| Fecha de la auditoría | 2026-10-29 |

Las mejoras autorizadas el 2026-10-29 (T53–T59 y T42) **no** forman parte de
lo auditado: este informe describe v2.1.0.

## Fecha de examen y continuidad acordadas

Leonardo indicó el 2026-10-29 que el examen será el 9 de noviembre de 2026 y autorizó continuar. Se usa 2026-11-09 como fecha de planificación. El PDF no especifica fecha ni hora oficial de cierre; la hora de cierre sigue sin confirmar. Esta fecha proporcionada por el usuario no se presenta como dato del PDF o del aula virtual.

La fila 8-04 conserva «No comprobado» para el cierre oficial; esa incertidumbre no bloquea las mejoras autorizadas por Leonardo.

## Método

- **El enunciado se leyó entero dos veces:** como texto extraído y como imagen
  de cada una de sus 4 páginas, para no perder tablas, cajas ni código en
  línea. Las dos lecturas coinciden. La numeración del PDF pasa de la sección 6
  a la 8: no existe una sección 7.
- **Una fila por instrucción comprobable**, con un identificador estable que
  empieza por la página o la sección del PDF. Se incluyen también la tabla
  comparativa, la defensa, Gitflow, la documentación, la rúbrica y la
  normativa.
- **Evidencia usada:**
  - las fuentes de esta versión (`vba/`, `build/`);
  - `README.md`, `README_EN.md`, `docs/MANUAL.md`, `docs/MANUAL_EN.md`, el
    documento del proyecto y el deck de la defensa;
  - el historial Git, consultado con referencias locales;
  - los resultados de la batería de v2.1.0;
  - los registros de las operaciones en GitHub (issues, tablero, PR,
    release), confirmadas por API cuando se hicieron.
- **Qué no se repitió:** no se ejecutó Excel ni la batería; se citan las
  secciones de la batería de v2.1.0 como «Verificar §N (correctas/fallidas)».
  Tampoco se abrió GitHub en el navegador: el tablero y los PR no se
  observaron directamente en esta auditoría.
- **Única consulta nueva:** la fecha de cierre en el aula virtual, que
  respondió con un error 503 (ver 8-04).

**Estados:**

| Estado | Significa |
|---|---|
| Cumple | La versión auditada lo hace y hay evidencia concreta. |
| Parcial | Se hace en parte, o se hace con una diferencia que el evaluador podría notar. |
| No cumple | Falta. |
| No comprobado | Depende de un evento o un equipo real que aún no ocurrió, o de un dato que no se pudo obtener. |
| No aplica | No pide nada al producto ni al equipo (datos de la materia, reglas de calificación). |

En la rúbrica (sección 6), **Cumple** quiere decir que la evidencia respalda
la banda *Excelente* y **Parcial**, que respalda *Bueno* con algo pendiente
para *Excelente*. No es una nota: la nota la pone el docente.

Una función que va más allá de lo pedido no se cuenta como incumplimiento,
y tampoco excusa algo que falte.

---

## Página 1 · Encabezado e introducción

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| ENC-01 | p. 1, encabezado | Equipos de 2 o 3 integrantes, no individual | Cumple | Tres integrantes: Leonardo Durán (`Duranzzz`), Luna Gallego (`Luugallego17`) y Belén Mejía (`belenmejia07`). | `README.md` §1; `README_EN.md` §1 | — |
| ENC-02 | p. 1, encabezado | Defensa oral de 30 min: 20 min de exposición (TFG) y 10 min de preguntas | No comprobado | Es un evento futuro. El deck está planificado para 18:35 min: Leonardo 6:20, Luna 6:15 y Belén 6:00. | `docs/Defensa-P2.html` (tiempos por diapositiva) | Dos ensayos cronometrados reales (pendiente de T50, #94). |
| ENC-03 | p. 1, encabezado | Universidad, unidad, carrera, semestre, materia y docente | No aplica | Identifican la evaluación; no piden nada. El documento del proyecto cita el enunciado. | `docs/Documento-Proyecto-P2.docx` (referencias) | — |
| INT-01 | p. 1, §1 | Extender el núcleo del Parcial 1 a un sistema completo y modular: buses tri-estado y micro-palabra, caché L1I/L1D/L2, memoria virtual con tabla de marcos y fallo de página, y E/S con teclado y LCD 8×1 | Cumple | El repositorio parte del simulador del Parcial 1 (commit `10a40ec`) y añade cada bloque en su módulo: `ModBus`, `ModControl`, `ModVirtual`, `ModAcceso`, `ModCache`, `ModES`, `ModCatalogo` y `ModConsola`. El detalle está en las filas 31-01 a 37-08. | `vba/`; `README.md` §4–§8 | — |

## Página 1 · §2 Cuadro comparativo

La columna «Primer Parcial» describe la base anterior. Cada fila de la
columna «Segundo Parcial» es un requisito, y casi todas se detallan en la
sección 3.

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| CMP-00 | p. 1, §2, columna «Primer Parcial» | Situación de partida del Parcial 1 | No aplica | Describe la versión anterior; no es una orden. | — | — |
| CMP-01 | p. 1, §2 | Equipos estrictos de 2 a 3 integrantes con nombre y logotipo oficial | Cumple | Tres integrantes, nombre «En mi compu sí le daba» y logo propio (ver ENC-01 y 4-01 a 4-03). | `README.md` §1 y §16; `imgs/logo.jpeg` | — |
| CMP-02 | p. 1, §2 | Repositorio GitHub nuevo, Kanban nuevo y ramas Gitflow individuales por alumno | Cumple | Ver 4-04 a 4-06. | — | — |
| CMP-03 | p. 1, §2 | 4 registros generales (AX, BX, CX, DX) y registros de control (PC, IR, MAR, MDR, Flags) | Cumple | Ver 33-01 a 33-04. | — | — |
| CMP-04 | p. 1, §2 | RAM de 8 marcos de 32 B = 256 B | Cumple | Ver 34-01. | — | — |
| CMP-05 | p. 1, §2 | 16 páginas virtuales de 32 B = 512 B, más un área de swap | Cumple | Ver 34-02. | — | — |
| CMP-06 | p. 1, §2 | Tabla de marcos con bits Presente, Dirty y Ref, y animación del fallo de página | Cumple | Ver 34-03 a 34-09. | — | — |
| CMP-07 | p. 1, §2 | Caché L1I (8 B), L1D (8 B) y L2 (32 B) con contadores y animación de aciertos y fallos | Cumple | Ver 35-01 a 35-04 y G2. | — | — |
| CMP-08 | p. 1, §2 | Buses de control, dirección y datos con buffers tri-estado (High-Z) y micro-palabra | Cumple | Ver 36-01 a 36-09; la señal de reloj del bus de control se trata en 36-01. | — | — |
| CMP-09 | p. 1, §2 | Teclado (cola de 8 B en RAM) y LCD 8×1 (búfer de video de 8 B en RAM) | Cumple | Ver 37-01 a 37-08. | — | — |
| CMP-10 | p. 1, §2 | Directorio de programas emulado: catálogo, editor, ensamblador y cargador a memoria | Cumple | Ver 32-01 a 32-07. | — | — |
| CMP-11 | p. 1, §2 | Documentación bilingüe (español e inglés) | Cumple | Ver 4-11 a 4-16; el renderer de los diagramas en inglés se trata en 4-13. | — | — |
| CMP-12 | p. 1, §2 | Defensa oral estilo TFG de 30 min, uniformados | No comprobado | Ver ENC-02 y 5-01 a 5-08. | — | — |

## Página 1 · §3.1 a §3.3

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| 31-01 | p. 1, §3.1 | Desarrollado en VBA para Microsoft Excel (o JavaScript para Google Sheets) | Cumple | Un libro `.xlsm` con macros VBA, generado desde las fuentes. | `SimuladorCPU8bits.xlsm`; `vba/*.bas`; `build/Generar-Simulador.ps1` | — |
| 31-02 | p. 1, §3.1 | Una única CPU mononúcleo con un único programa, un solo proceso y un solo hilo | Cumple | Hay una sola CPU (hoja `_CPU`) y un solo programa cargado a la vez: LOAD sustituye al anterior. No hay cola de procesos ni planificador, y VBA ejecuta en un solo hilo. Ni el README ni el manual lo dicen con estas palabras. | `vba/ModCPU.bas`; `vba/ModInterfaz.bas` (un único bucle de RUN) | Opcional: una frase en el README que lo diga. |
| 32-01 | p. 1, §3.2 | Catálogo en disco: un panel con al menos 3 programas completos en ensamblador | Cumple | El catálogo tiene 8 programas del libro (5 ejemplos y los 3 que pide el enunciado) más los que guarde el usuario. | `README.md` §11; `vba/ModCatalogo.bas`; Verificar §28 (22/0), «al menos tres programas» | — |
| 32-02 | p. 1, §3.2 | Programa 1: cálculo aritmético con bucles usando AX, BX, CX y DX | Cumple | *Programa 1 · A x B con CX y DX*: AX = A, BX = B, CX cuenta las vueltas y DX acumula el producto. El bucle usa `CMP`, `JZ` y `JMP`, y el desborde se detecta con `JC`. | `README.md` §11; Verificar §29 (9/0), con dos juegos de datos, uno con desborde | — |
| 32-03 | p. 1, §3.2 | Programa 2: entrada de texto desde el teclado con eco interactivo en el LCD 8×1 | Cumple | *Programa 2 · Eco del teclado en el LCD*: sondea la cola con `IN`, `CMP` y `JZ` y escribe con `OUT`; está probado con 8 y 9 teclas. | `README.md` §11; Verificar §29 y §38 (eco con el teclado en pantalla) | — |
| 32-04 | p. 1, §3.2 | Programa 3: accesos dispersos que provoquen fallos de página y fallos de caché | Cumple | *Programa 3*: 8 páginas para 7 marcos. Con FIFO hay 17 fallos, 10 expulsiones y 1 write-back; con LRU, 15, 8 y 1. Hay contadores por caché. | `README.md` §11; Verificar §30 (5/0) | — |
| 32-05 | p. 1, §3.2 | Editor: editar o escribir código ensamblador nuevo en celdas | Cumple | La columna *Código* del editor tiene coloreado de sintaxis, y *Open* copia en ella un programa del catálogo. | `README.md` §3; `docs/MANUAL.md`; `vba/ModEditor.bas` | — |
| 32-06 | p. 1, §3.2 | Verificar la sintaxis | Cumple | *Verify* (u orden `VERIFICAR` en la consola) ensambla sin cargar y marca en rojo la línea con error. | Verificar §28: «Verify: error en la línea 5», «Verify no toca RAM ni swap» | — |
| 32-07 | p. 1, §3.2 | Cargar el programa con un botón en las páginas virtuales | Cumple | LOAD escribe el programa ensamblado en el swap (16 páginas), deja la RAM a `00h` y todas las páginas con P = 0; la primera búsqueda falla en la página 0. | `README.md` §6, «Cargador virtual»; Verificar §23 (10/0) y §28, «Load: a las páginas virtuales» | — |
| 33-01 | p. 1, §3.3 | Registros de propósito general AX, BX, CX y DX de 8 bits | Cumple | Están en la hoja `_CPU` y en el mapa. La ISA los usa en 157 opcodes ejecutables. | `vba/ModCPU.bas`; `README.md` §4 y §9; Verificar §5 (25/0) y §6 (20/0) | — |
| 33-02 | p. 1, §3.3 | Papeles: AX acumulador, BX base, CX contador de bucles, DX datos y periféricos de E/S | Cumple | Son los papeles convencionales de x86 y el README los recoge. Los programas los siguen: el Programa 1 cuenta con CX. La ISA es ortogonal, como x86: `IN` y `OUT` aceptan cualquier registro, así que DX no tiene un papel exclusivo en la E/S. | `README.md` §4 (tabla de registros) | Para la defensa, se puede mostrar `IN DX, [KBD]` si el docente lo pide. |
| 33-03 | p. 1, §3.3 | Registros de control PC, IR, MAR y MDR | Cumple | Están en el mapa y en `_CPU`. El MAR es de 9 bits, para direcciones virtuales. | `README.md` §4; Verificar §7 (12/0) | — |
| 33-04 | p. 1, §3.3 | Flags ZF, CF y SF | Cumple | Siguen la semántica x86. Además hay OF. | `README.md` §4 (tabla de flags); Verificar §1 (14/0) | — |
| 33-05 | p. 1, título de §3.3 | ALU | Cumple | La ALU tiene 8 operaciones, entradas TMP1 y TMP2 y los selectores Op 1 y Op 2; también incrementa el PC. | `README.md` §4 y §5; Verificar §1 | — |

## Página 2 · §3.4 Memoria principal, memoria virtual y tabla de marcos

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| 34-01 | p. 2, §3.4 | RAM de 256 B dividida en 8 marcos de 32 B (marcos 0 a 7) | Cumple | La matriz de 16 × 16 está dividida en 8 marcos, dos filas por marco. El marco 7 está fijado a la E/S (teclado, LCD y bytes reservados), así que la paginación dispone de 7 marcos. | `README.md` §6; Verificar §11 (10/0) | En la defensa, explicar que el marco 7 existe y es RAM, pero está fijado a la E/S. |
| 34-02 | p. 2, §3.4 | Memoria virtual de 512 B en 16 páginas de 32 B (0 a 15), el doble de la física | Cumple | El swap es de 512 B y la dirección virtual, de 9 bits (VPN de 4 bits y desplazamiento de 5). | `README.md` §6; Verificar §10 (14/0) y §7 | — |
| 34-03 | p. 2, §3.4 | Tabla visible con las 16 entradas: VPN, P, PFN (0–7), Dirty y Ref | Cumple | La *Frame table* muestra VPN, P, PFN, D y R, y además el orden FIFO y el último uso para LRU. Se actualiza en cada acceso. | `README.md` §6; `docs/MANUAL.md` §8; Verificar §12 (8/0) | — |
| 34-04 | p. 2, §3.4 | Si la CPU accede a una página con P = 0, el fallo de página se resalta en rojo | Cumple | El panel MMU marca el fallo en rojo, el aviso lo explica y la tabla resalta la página. | `README.md` §6, «Fallos de página», paso 1; `vba/ModVirtual.bas` (`TablaResaltar`); Verificar §15 (17/0) y §19 (13/0) | El color se comprueba en el código y en las pruebas; en esta auditoría no se observó a ojo. |
| 34-05 | p. 2, §3.4 | Si la RAM está llena, se aplica el reemplazo FIFO o LRU | Cumple | Se usa el marco libre de número más bajo; si no queda ninguno, la víctima la elige la política del desplegable *Policy*. | Verificar §19 y §30 (FIFO 17/10/1, LRU 15/8/1) | — |
| 34-06 | p. 2, §3.4 | Guardar la víctima en el disco si está modificada | Cumple | El write-back se hace solo si D = 1. | Verificar §19, «write-back solo si D = 1»; `README.md` §6 | — |
| 34-07 | p. 2, §3.4 | Transferir el bloque de 32 B desde la memoria virtual al marco | Cumple | Los 32 bytes de la página pasan del swap al marco. | `README.md` §6; Verificar §19 | — |
| 34-08 | p. 2, §3.4 | Actualizar la tabla (P = 1) | Cumple | La entrada queda con P = 1, el PFN y su orden de carga. | Verificar §12 y §19 | — |
| 34-09 | p. 2, §3.4 | Reanudar la instrucción | Cumple | El acceso sigue en la misma micro-operación y la instrucción termina. Está probado con fallos en la búsqueda, en D3 y en S1. | Verificar §19: «fallo en D3 (operando)», «fallo en S1 (escritura)», «el programa termina bien» | — |

## Página 2 · §3.5 Jerarquía de caché

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| 35-01 | p. 2, §3.5 | L1I de 8 B (1 línea) con solo el código máquina del flujo del PC | Cumple | Recibe solo las búsquedas de instrucción (F2 y D3). | `README.md` §7; Verificar §16 (21/0) | — |
| 35-02 | p. 2, §3.5 | L1D de 8 B (1 línea) con las variables y operandos leídos y escritos | Cumple | Recibe las lecturas (E2 de `LOAD`) y las escrituras (S1 de `STORE`). Con write-through sin write-allocate, una escritura que falla no carga la línea; es una decisión de diseño documentada. | `README.md` §7 (políticas y traza de 10 accesos) | — |
| 35-03 | p. 2, §3.5 | L2 unificada de 32 B (4 líneas de 8 B), entre L1 y la RAM | Cumple | Tiene 4 líneas, es totalmente asociativa con LRU e inclusiva. | `README.md` §7; Verificar §16 | — |
| 35-04 | p. 2, §3.5 | Indicadores dinámicos de acierto y fallo en L1I, L1D y L2, con contadores acumulativos y tasa de aciertos | Cumple | Cada panel muestra `HIT`, `MISS` o `-` en cada acceso, los aciertos, los fallos, la tasa y una nota del último acceso. | `README.md` §7, «Paneles»; Verificar §20 (12/0), «ejemplo 1: contadores y tasas» | — |

## Página 2 · §3.6 Buses, buffers tri-estado y micro-palabra

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| 36-01 | p. 2, §3.6 | Bus de control con las señales Read, Write, Clock e IO | Parcial | `MEM_R`, `MEM_W`, `IO_R` e `IO_W` van por el bus de control, con su estado en la etiqueta del bus. El reloj existe como el componente *Clock* de la Control Unit, que muestra el ciclo T en cada pulso, y la documentación incluye `CLK` en el bus de control. Pero la etiqueta del bus no muestra una línea CLK. | `vba/ModBus.bas` (cabecera y etiqueta `TAG_BUSX_CTL`); `build/Layout.ps1` (`RELOJ`); `vba/ModAnimacion.bas` (`VAL_RELOJ`); `README.md` §4 | Mostrar CLK en el bus de control. Es un cambio pequeño que afecta a G1; no está entre las mejoras autorizadas. |
| 36-02 | p. 2, §3.6 | Bus de direcciones | Cumple | Hay dos tramos: `BUSX_VA`, la dirección virtual del MAR a la MMU, y `BUSX_DIR`, la dirección física o el puerto. | `README.md` §4; Verificar §13 (13/0) | — |
| 36-03 | p. 2, §3.6 | Bus de datos bidireccional | Cumple | Para el tri-estado es un único bus de datos (`DAT`), con un emisor por ciclo en uno u otro sentido. Se dibuja con dos carriles: lectura (`BUSX_DATR`) y escritura (`BUSX_DATW`). | `vba/ModBus.bas`; `README.md` §4 (tablas de buses y de emisores) | En la defensa, explicar que los dos carriles son los dos sentidos del mismo bus. |
| 36-04 | p. 2, §3.6 | Bus interno: une la ALU con AX, BX, CX, DX, PC, IR, MAR y MDR | Cumple | El bus interno de datos se ilumina en naranja dentro de la CPU, con sus emisores y receptores. | `README.md` §4; Verificar §18 (16/0) | — |
| 36-05 | p. 2, §3.6 | Bus externo: une la CPU con la RAM, la caché y la E/S | Cumple | Ocupa la franja central del mapa y llega a la MMU, las cachés, la RAM y la E/S. | `README.md` §4; Verificar §13 | — |
| 36-06 | p. 2, §3.6 | Cada registro y periférico conectado al bus tiene un buffer de 3 estados (1, 0 y alta impedancia) | Cumple | Cada componente tiene un indicador junto a su conexión: el valor si está habilitado (*Enable*), `Ld` si carga y `Z` en alta impedancia. | `vba/ModBus.bas` (`TRI_BUSES`); `README.md` §4 (tabla de emisores y receptores); Verificar §18 | — |
| 36-07 | p. 2, §3.6 | Regla física: en cada instante solo un componente tiene la salida habilitada y los demás quedan en High-Z | Cumple | Se comprueba en cada micro-paso. Si se incumple, la CPU se detiene y dice qué señales chocan. | `README.md` §4, «Reglas de los buses»; Verificar §27 (9/0) y §18 («un emisor por bus», «dos emisores: colisión visible») | — |
| 36-08 | p. 2, §3.6 | Micro-palabra: un vector de señales binarias por micro-paso (`En_PC`, `Ld_MAR`, `Mem_R`, `Mem_W`, `Ld_MDR`, `En_MDR`, `Ld_IR`, `En_ALU`, `Ld_AX`, `En_AX`, …, `En_KBD`, `Ld_LCD`) | Cumple | Es un vector horizontal de 32 bits que contiene todas las señales de la lista (`MEM_R` y `MEM_W` en mayúsculas), con una forma vertical de 16 bits. Se ve en el panel *Control word* y en las columnas T, U y V del Log. | `README.md` §5 (especificación generada desde `ModControl`); Verificar §22 (28/0) | — |
| 36-09 | p. 2, §3.6 | La hoja ilumina qué buffers conducen y cuáles están en High-Z | Cumple | En el mapa, naranja indica *Enable*, verde indica *Load* y gris indica `Z`. | `README.md` §4; Verificar §18 («F2 en el mapa», «el reposo vuelve a Z») | — |

## Página 2 · §3.7 Entrada/salida

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| 37-01 | p. 2, §3.7 | 8 bytes dedicados en memoria como cola del teclado | Cumple | Cola circular en `E0h`–`E7h`. | `README.md` §6 y §8; Verificar §14 (15/0) | — |
| 37-02 | p. 2, §3.7 | Panel interactivo para escribir caracteres | Cumple | Hay un panel de entrada, un teclado en pantalla de 43 teclas y la orden `TECLA` en la consola. | `README.md` §8; Verificar §14, §31 (27/0) y §38 (17/0) | — |
| 37-03 | p. 2, §3.7 | El teclado pone los datos en el bus mediante su buffer tri-estado (`En_KBD`) | Cumple | En el E2 de `IN` se activan `IO_R`, `En_KBD` y `Ld_MDR`. | `README.md` §5 y §8; Verificar §21 (17/0), «IN: E2 en el mapa» | — |
| 37-04 | p. 2, §3.7 | Display de 1 línea y 8 caracteres | Cumple | LCD 8×1 con cursor. | Verificar §17 (10/0) | — |
| 37-05 | p. 2, §3.7 | 8 bytes en la RAM como memoria de video | Cumple | `E8h`–`EFh`, visibles en la matriz. | Verificar §17, «el búfer en la matriz (E8h-EFh)» | — |
| 37-06 | p. 2, §3.7 | La CPU escribe en el LCD por el bus, habilitando el registro receptor (`Ld_LCD`) | Cumple | En el S1 de `OUT` se activan `IO_W`, `En_MDR` y `Ld_LCD`. | Verificar §17, «Ld_LCD a 1 y de vuelta a 0», y §21 | — |
| 37-07 | p. 2, §3.7 | Instrucciones `IN reg, [KBD]` y `OUT [LCD], reg` integradas en el ciclo completo | Cumple | 8 opcodes (4 registros × 2) que pasan por FETCH, DECODE, EXECUTE y STORE; no tocan los flags. | `README.md` §8 y §9; Verificar §21 | — |
| 37-08 | p. 2, título de §3.7 | Periféricos de E/S mapeados en memoria | Cumple | Los 16 bytes viven en la RAM (marco 7) y se ven en la matriz. La CPU llega a ellos con `IN` y `OUT` y las líneas IO, como piden §3.6 y §3.7, y no con `LOAD` ni `STORE`. | `README.md` §8 | En la defensa, explicar que la E/S está en la RAM pero se accede por puerto (`IO_R`/`IO_W`). |

## Página 2 · §4 Metodología, equipo y repositorio

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| 4-01 | p. 2, §4 | Nombre oficial y logotipo en la hoja | Cumple | Una banda de cabecera con el logo entero y el nombre del equipo. | Verificar §24 (9/0), «logo entero, cuadrado y con margen» | — |
| 4-02 | p. 2, §4 | Nombre oficial y logotipo en la presentación | Cumple | El deck lleva el logo incrustado y el nombre del equipo. | `docs/Defensa-P2.html` | — |
| 4-03 | p. 2, §4 | Nombre oficial y logotipo en la documentación | Cumple | El README tiene el logo en §1 y el documento del proyecto lleva la identidad en la portada. | `README.md` §1 y §16; `docs/Documento-Proyecto-P2.docx` y `.pdf` | — |
| 4-04 | p. 2, §4 | Repositorio nuevo, creado desde cero en GitHub | Cumple | Es un repositorio propio del Segundo Parcial, con historia nueva: su primer commit es `10a40ec`, del 2026-10-22. Empieza con el código del Parcial 1, que es lo que pide §1. | `git log`; `README.md` §14 | En la defensa, explicar que «desde cero» se refiere al repositorio y que el código parte del Parcial 1. |
| 4-05 | p. 2, §4 | Tablero en GitHub Projects con las columnas Backlog, To Do, In Progress, In Review y Done | Cumple | El Project 7 tiene Backlog, To Do, In Progress, *In Review / Testing* y Done: la cuarta columna lleva «/ Testing» añadido. | `README.md` §14; registros de la configuración del tablero | No se observó en el navegador en esta auditoría. Si se quiere el nombre literal, renombrar la columna (decide Leonardo). |
| 4-06 | p. 2, §4 | Cada tarea asignada a un estudiante se desarrolla en su propia rama feature (`feature/nombre-estudiante/modulo`) | Cumple | Hay 42 ramas `feature/<usuario>/<tema>`, 5 `bugfix/<usuario>/<tema>`, 1 `docs/` y 1 `release/`, todas conservadas. El usuario de GitHub identifica a cada estudiante (tabla de `README.md` §1). Por persona: Duranzzz 13, Luugallego17 17 y belenmejia07 18. | `git branch -r` (referencias locales) | Las correcciones usan `bugfix/` en vez de `feature/`, como manda Gitflow; explicarlo si el docente pregunta. |
| 4-07 | p. 2, §4 | Pull Requests revisados | Parcial | Cada tarea entró en `develop` por un PR (50 merges de PR), aprobado con la cuenta de otra integrante. Esas aprobaciones las hizo Codex por delegación, basándose en las pruebas de Claude; no hay una revisión humana independiente documentada. | `git log --merges`; registros de las operaciones de GitHub | Si el docente revisa los PR, explicar el flujo tal como fue; no presentar las aprobaciones como una lectura humana. |
| 4-08 | p. 2, §4 | Commits semánticos | Cumple | Los 53 commits sin merge siguen la forma `tipo(ámbito): descripción` (`feat`, `fix`, `docs`, `test`, `chore`). | `git log --no-merges` | — |
| 4-09 | p. 2, §4 | Commits frecuentes | Cumple | Hay commits todos los días del 22 al 27 de octubre, y cada cuenta tiene commits en al menos cuatro de esos días (ver la tabla de abajo). | `git log --date=short` | Casi siempre hay un commit por tarea, y el proyecto ocupó 6 días, no semanas. |
| 4-10 | p. 2, §4 | Se auditará el reparto equitativo del código en el commit graph | Cumple | Por cuenta: 16, 18 y 19 commits sin merge; 13, 17 y 18 ramas (ver la tabla de abajo). | `git shortlog -sne --no-merges`; `git log --numstat` | Según la guía de trabajo, la implementación la hizo Claude y Codex hizo los commits con la cuenta de la responsable de cada tarea. Por eso el grafo refleja el reparto de tareas, y cada integrante debe poder explicar y modificar en vivo su parte (I2, I4). |
| 4-11 | p. 2, §4 | Documentación exhaustiva en español (`README.md`) | Cumple | 17 secciones: equipo, descarga, uso, arquitectura, ciclo y micro-palabra, memoria virtual, caché, E/S, ISA, ensamblador, programas y trazas, consola, construcción y pruebas, gestión, decisiones, identidad y bibliografía. | `README.md` | — |
| 4-12 | p. 2, §4 | Documentación en inglés (`README_EN.md`) | Cumple | Traducción equivalente, con las mismas 17 secciones y la especificación de la micro-palabra en inglés. | `README_EN.md` | — |
| 4-13 | p. 2, §4 | Diagramas Mermaid | Parcial | Cada README tiene 5 diagramas. En GitHub, los 5 en español se ven bien. Los 5 en inglés mostraron «Unable to render rich display» en la revisión del 2026-10-26, y la causa no se ha diagnosticado. | `README.md` y `README_EN.md` (bloques `mermaid`); registro de la revisión de T50 | Diagnosticar el renderer en inglés (pendiente de T50). |
| 4-14 | p. 2, §4 | Tabla de la ISA | Cumple | 160 filas generadas desde `ModISA`, en los dos README. | `README.md` §9; `build/Exportar-Doc.ps1` | — |
| 4-15 | p. 2, §4 | Manual de uso | Cumple | Manuales equivalentes en español e inglés. | `docs/MANUAL.md`; `docs/MANUAL_EN.md` | Pendiente (T50): que un compañero siga el manual desde cero. |
| 4-16 | p. 2, §4 | Enlace web directo a la planilla (`.xlsm`) | Cumple | Los dos README enlazan `raw/main/SimuladorCPU8bits.xlsm` en la cabecera y en §2. `main` contiene el libro de v2.1.0, que también es el archivo de la release v2.1.0. | `README.md` líneas 18 y 67; `README_EN.md` líneas 17 y 70 | Pendiente (T50): la descarga, el desbloqueo y la apertura reales; ver también G6. |

Reparto por cuenta en el historial de v2.1.0 (commits sin merge; las líneas
son de archivos de texto, sin el libro ni los binarios):

| Cuenta | Commits | Líneas añadidas | Líneas borradas | Ramas personales | Tareas asignadas |
|---|---:|---:|---:|---:|---:|
| Duranzzz | 16 | 9 735 | 544 | 13 | 19 |
| Luugallego17 | 18 | 5 798 | 1 776 | 17 | 19 |
| belenmejia07 | 19 | 5 098 | 560 | 18 | 20 |

Commits por día: 22/10: 5 · 23/10: 18 · 24/10: 18 · 25/10: 7 · 26/10: 4 · 27/10: 1.

## Página 2 · §5 Protocolo de la defensa oral

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| 5-01 | p. 2, §5 | Presentación uniformada: todos con la indumentaria formal del equipo | No comprobado | Es un requisito del día de la defensa y no depende del repositorio. | — | Acordar la indumentaria. |
| 5-02 | p. 2, §5 | Reparto equitativo en el material: cada integrante tiene una parte técnica sustancial (buses y tri-estado, memoria virtual y fallo de página, caché L1/L2, periféricos de E/S y Gitflow) | Cumple | El deck asigna a Leonardo los buses, el tri-estado, la micro-palabra y Gitflow (6:20); a Luna, la memoria virtual y el fallo de página (6:15); y a Belén, las cachés y la E/S (6:00). | `docs/Defensa-P2.html` | — |
| 5-03 | p. 2, §5 | Reparto equitativo en la exposición real | No comprobado | Todavía no hay ensayos cronometrados. | — | Dos ensayos reales con tiempos por persona (T50). |
| 5-04 | p. 2, §5 | Demostración en vivo de los 3 programas del catálogo, con los fallos de caché y de página en tiempo real: material | Cumple | Cada parte del deck tiene su demo: el Programa 1 (Leonardo), el Programa 3 con FIFO (Luna) y el eco del teclado en el LCD (Belén). Lleva además diapositivas de respaldo. El libro ejecuta los tres con contadores en vivo. | `docs/Defensa-P2.html`; Verificar §29 y §30 | — |
| 5-05 | p. 2, §5 | La demostración real, en el equipo de la defensa | No comprobado | Las tres demos con el libro descargado, en un Excel visible y en el proyector, todavía no se han hecho. | — | Pendiente de T50. |
| 5-06 | p. 2, §5 | Preguntas individuales sobre líneas de código y micro-operaciones | No comprobado | Depende de cada integrante. El material de apoyo existe: las micro-operaciones (`README.md` §5), la hoja Log, la especificación de la micro-palabra y las fuentes de `vba/`. | — | Preparación individual (I4). |
| 5-07 | p. 2, §5 | Modificar o insertar una instrucción, o cambiar un valor de memoria, en vivo | Cumple | El libro lo permite: el editor con *Verify* y LOAD, y la edición en vivo de la matriz, que invalida la línea de caché. La ejecución real por cada integrante se evalúa en I4. | `README.md` §3, «Matriz, inspector y edición en vivo»; Verificar §17 («editar E8h en la matriz») y §32 (11/0) | — |
| 5-08 | p. 2, §5 | Auditoría de Gitflow: revisión de las ramas y commits personales en GitHub | Cumple | Las ramas personales se conservan (ninguna se ha borrado y las protecciones lo impiden) y los commits están a nombre de cada cuenta. | Ver 4-06 a 4-10 | — |

## Páginas 3 y 4 · §6 Rúbrica

| ID | PDF | Criterio | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| R-00 | p. 3, §6 | Parte A (grupal, 100 pts) y Parte B (individual, 60 pts) = 160 pts | No aplica | Es una regla de calificación. | — | — |
| G1 | p. 3, §6 (20 pts) | Buses del sistema, buffers tri-estado y micro-palabra | Cumple | *Excelente* pide buses internos y externos, tri-estado riguroso con High-Z dinámico, señales Enable/Load y micro-palabra animada; todo está (36-02 a 36-09). Observaciones: CLK no se ve en el bus de control (36-01) y el bus de datos se dibuja en dos carriles (36-03). | Verificar §13, §18, §22 y §27 | Ver 36-01. |
| G2 | p. 3, §6 (15 pts) | Jerarquía de caché L1I/L1D/L2 y animación de aciertos y fallos | Cumple | Lo de *Bueno* está: tamaños de 8, 8 y 32 B, y aciertos y fallos en lecturas y escrituras (la traza incluye 2 escrituras). Lo de *Excelente* también: con *Animar datos*, la línea cargada se ilumina en los paneles en orden RAM → L2 → L1; hay políticas (LRU, write-through, inclusión) y contadores sincronizados. | `vba/ModCache.bas` (`PanelViaje`); Verificar §16 y §20 («viaje animado y reposo») | El viaje se ve en los paneles, no a lo largo de los buses del mapa. La mejora T56, ya autorizada, lo amplía; no es una carencia del PDF. |
| G3 | p. 3, §6 (15 pts) | Memoria virtual, paginación y tabla de marcos | Parcial | *Bueno* se cumple de sobra. Para *Excelente* están: los 512 B y 256 B, la traducción exacta (`PA = PFN × 32 + offset`, en el panel MMU) y la animación del fallo de página. Lo que se discute es la «tabla de marcos interactiva»: se actualiza y resalta en cada acceso, pero no responde a clics. El único control es *Policy*. | Verificar §12, §15 y §19; `vba/HojaSimulador.cls.txt` (`Worksheet_SelectionChange` solo atiende el catálogo y la matriz) | Decidir si «interactiva» exige que el usuario pueda interactuar con la tabla. Si es así, sería una mejora nueva (no está entre las autorizadas). |
| G4 | p. 3, §6 (15 pts) | Periféricos de E/S: teclado y LCD 8×1 | Cumple | El teclado es interactivo (panel, teclado en pantalla y consola) y el LCD es dinámico. Los dos funcionan con `IN`/`OUT` y con `En_KBD`/`Ld_LCD` en tiempo real, sobre la cola y el búfer de 8 B en la RAM. | Verificar §14, §17, §21 y §38 | — |
| G5 | p. 3, §6 (15 pts) | Directorio de programas y ejecución ASM (AX..DX) | Cumple | Editor, ensamblador de dos pasadas y cargador a memoria virtual. La ISA tiene 157 opcodes con los 4 registros y los flags, y los 3 programas de la rúbrica incluyen E/S y bucles. | Verificar §2, §6, §23 y §28–§30 | — |
| G6 | p. 3, §6 (10 pts) | Documentación técnica bilingüe | Parcial | *Bueno* se cumple: README en los dos idiomas con Mermaid, la ISA, el manual y el enlace. Para *Excelente* faltan dos cosas. Los diagramas en inglés no se vieron en GitHub (4-13). Y el enlace está comprobado por API, pero no con una descarga y apertura reales. La especificación de la micro-palabra sí está en los dos idiomas. | 4-11 a 4-16 | Diagnosticar Mermaid en inglés y registrar la descarga real (T50). |
| G7 | p. 3, §6 (10 pts) | Identidad del equipo e interfaz gráfica dinámica | Parcial | *Bueno* se cumple: nombre y logo en la hoja y los documentos, y una interfaz organizada con STEP, RUN y RESET. Para *Excelente* están el logo integrado y la animación de los cables. Lo que no está demostrado es la «ergonomía impecable»: en la vista Memoria, el binario y el mnemónico se leen a unos 5,9 pt (observado en 1360 × 768) y no se ha probado en un proyector. | Verificar §24 y §36; registro de la observación de T49 | Probar en el equipo y el proyector de la defensa (T50). |
| I1 | p. 3, §6 (10 pts) | Reparto equitativo y gestión en el Kanban | Cumple | 59 issues con la plantilla del equipo (descripción, criterios de aceptación y pruebas), asignadas 19, 19 y 20. Se movieron por etapas reales con fechas de inicio entre el 22 y el 26 de octubre. | Registros del tablero (Project 7) | No se observó en el navegador en esta auditoría. Las tarjetas las movió Codex con la cuenta de cada responsable, y el proyecto duró una semana. |
| I2 | p. 3, §6 (15 pts) | Gitflow personal: ramas feature y commits | Cumple | Por cuenta: ramas personales 13, 17 y 18; commits atómicos y semánticos 16, 18 y 19. Hubo 50 PR integrados, con descripción y pruebas. | 4-06 a 4-10 | Ver las observaciones de 4-07 (revisión delegada) y 4-10 (autoría). |
| I3 | p. 3, §6 (15 pts) | Desempeño en la exposición oral (20 min, uniformados) | No comprobado | Es un evento futuro. El material está listo (5-02, 5-04). | — | Ensayos y uniforme (5-01, 5-03). |
| I4 | p. 4, §6 (20 pts) | Defensa técnica individual y código en vivo (10 min) | No comprobado | Es un evento futuro. El libro permite la modificación en vivo (5-07). | — | Que cada integrante practique explicar su parte y modificar código y memoria en vivo (ver 4-10). |

## Página 4 · §8 Nota final y políticas académicas

| ID | PDF | Requisito | Estado | Justificación | Evidencia | Pendiente / acción |
|---|---|---|---|---|---|---|
| 8-01 | p. 4, §8 | Nota final = Parte A + Parte B, máximo 160 | No aplica | Es una regla de calificación. | — | — |
| 8-02 | p. 4, §8 | Descriptores globales (Excelente, Bueno, Regular, Malo) | No aplica | Son descriptores de nota. La evidencia técnica de este informe encaja con «computadora virtual completa con buffers tri-estado y micro-control», con las observaciones marcadas como Parcial. | — | — |
| 8-03 | p. 4, §8 | Las defensas individual (10 min) y grupal (20 min) son obligatorias; faltar es 0 en la parte individual | No comprobado | Depende de la asistencia. | — | — |
| 8-04 | p. 4, §8 | No se admite ningún commit ni movimiento en GitHub posterior a la fecha y hora oficiales de cierre | No comprobado | El PDF no da la fecha ni la hora de cierre, y el aula virtual respondió con un error 503 al consultarla el 2026-10-29. Los últimos commits de v2.1.0 son `a310988` y `77cf1f5`, del 2026-10-27. Las mejoras T53–T59 añadirán commits y movimientos de tarjetas. | Consulta al aula virtual (error 503); `git log` | Examen: 2026-11-09, informado por Leonardo; continuar autorizado el 2026-10-29. Confirmar aparte la hora y el cierre oficial, sin atribuir esa fecha al PDF. |
| 8-05 | p. 4, §8 | Prohibido el plagio o la duplicación de código entre equipos | No comprobado | El código se escribió en este repositorio sobre el del Parcial 1 del propio equipo, con toda la historia a la vista. El diseño tomó ideas de escala, consola y tabla de páginas visible de un libro de ejemplo usado como referencia (guardado fuera del repositorio), con la regla explícita de no copiar código. Esta auditoría no comparó el código con ese libro ni con otros equipos. | Decisión de diseño del 2026-10-23, registrada en la planificación del equipo (no versionada); `README.md` §15 no la menciona | Tener documentado el origen del libro de referencia y qué se tomó de él, por si el docente pregunta. |

---

## Conclusión

Recuento: 102 filas. **Cumple 80 · Parcial 6 · No cumple 0 ·
No comprobado 11 · No aplica 5.**

**Requisitos obligatorios que faltan: ninguno.** Todas las especificaciones
técnicas de la sección 3, los tres programas, la documentación bilingüe y
Gitflow tienen evidencia en v2.1.0.

**Parciales** (diferencias que el evaluador podría notar):

| ID | Qué | Alcance | Prioridad | ¿Lo cubre una mejora autorizada? |
|---|---|---|---|---|
| 36-01 | No se ve la señal CLK en el bus de control | Cambio pequeño en `ModBus` y `Layout` (G1) | Media | No |
| G3 | La tabla de marcos no es interactiva en sentido estricto | Interacción con las filas de la tabla, si Leonardo decide que hace falta | Media | No (T54 y T55 tratan el swap y el write-back, no la tabla) |
| 4-13 | Diagramas Mermaid en inglés sin renderizar en GitHub | Diagnóstico en el renderer | Media | Pendiente de T50 |
| G6 | «Enlace verificado» sin una descarga real | Prueba de descarga y apertura | Media | Pendiente de T50 |
| G7 | «Ergonomía impecable» sin probar en un proyector | Prueba en el equipo de la defensa | Media | Pendiente de T50; T53 y T57 ayudan, pero no la demuestran |
| 4-07 | Las revisiones de los PR fueron aprobaciones delegadas | Es un hecho del historial; solo cabe explicarlo con transparencia | Informativa | No aplica |

**No comprobados que dependen de personas o eventos:**

- defensa y tiempos: ENC-02, 5-03 e I3;
- uniforme: 5-01;
- demo real con el libro descargado: 5-05;
- preparación individual: 5-06 e I4;
- asistencia: 8-03.

Se registrarán solo cuando ocurran.

**Cierre oficial (8-04):** sigue sin fecha y hora acreditadas en el PDF.
Leonardo fijó el examen para 2026-11-09 como referencia de planificación y
autorizó continuar; no se bloquean las mejoras por esta confirmación pendiente.

**Riesgo de integridad que conviene preparar:** 8-05, el origen del libro de
referencia, y 4-10, el modelo de autoría frente a la defensa individual.

**Mejoras autorizadas y enunciado:**

- T53, T42, T54, T55, T56, T57, T58 y T59 son extras: ninguna corrige un
  «No cumple», porque no los hay.
- Algunas refuerzan criterios de la rúbrica: T56 refuerza G2, T57 apoya la
  demo (5-04), T54 y T55 apoyan G3, y T59 apoya el documento.
- El logo de la UCB de T58 no lo pide el PDF; el logotipo que se exige es el
  del equipo (4-01 a 4-03).
- Las brechas 36-01 y G3 no están en la lista autorizada. Si se quieren
  cerrar, hace falta una decisión explícita de Leonardo.
