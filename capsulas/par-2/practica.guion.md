# Guion · Par 2 · Práctica

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `2` · `practica` |
| Tarjeta | EF-41 ([#168](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/168)) |
| Expositor | Leonardo Durán Cuenca (`Duranzzz`) |
| Título en español | Transferencias por bus, pulso a pulso |
| Título en inglés | Bus transfers, pulse by pulse |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | La [portada](../portadas.html#p2-practica) y la hoja **Simulador**: vista **Disco** para cargar, vista **Demo** para F1–F5 y vista **CPU** para los buses |
| Cámara | **Vistas Disco y Demo: abajo a la derecha**, sobre las líneas más viejas del log. **Vista CPU: abajo a la izquierda**, sobre la leyenda de los tri-estado: abajo a la derecha están RD, WR, IOR, IOW, CLK y RST. La cámara se cambia de esquina al pulsar **Vista CPU** (ver la [guía](../GUIA-GRABACION.md#3-la-cámara-según-lo-que-se-ve)) |
| Preparado antes de grabar | Ver abajo |

## Objetivo

Ver en vivo, pulso a pulso, qué buffer conduce y cuáles quedan en Z, qué
bits de la micro-palabra se encienden en F1 a F5, cuándo se activan las
líneas RD y WR del bus de control, y cómo CLK cambia en cada pulso.

## Antes de grabar

1. Abrir la **copia de grabación** del libro ([guía](../GUIA-GRABACION.md#1-preparar-la-pc)) y maximizar Excel.
2. **Animar datos desmarcado** (se marca durante el video) y **Velocidad** en 10/10.
3. Pulsar la vista **Disco**.
4. Abrir la portada [`portadas.html#p2-practica`](../portadas.html#p2-practica) a pantalla completa (**F**).

Se usa el mismo programa que en la práctica del par 1, *2. c = a + b
(diapositiva C++ y ASM)*:
`LOAD AX, [A]` · `LOAD BX, [B]` · `ADD AX, BX` · `STORE [C], AX` · `HLT`,
con `A` = 5 en `080h`, `B` = 3 en `081h` y `C` en `082h`.

**Pulsos que se señalan.** Las filas del log y las micro-palabras se
comprobaron en el libro (vista previa de `develop`, Excel 16.0 build
20625):

| Reloj | Fila del log | Horizontal · vertical | Qué señalar |
|---|---|---|---|
| T 15 | `FETCH F1 MAR ← PC` · `MAR=0x002` | `0xA0000000` · `0x1100` | `En_PC` y `Ld_MAR`; la fila 15 del log |
| T 16 | `FETCH F2 MDR ← M[MAR]` · `MDR=0x21 Read(0x02)` | `0x14000000` · `0x0208` | `MEM_R` y `Ld_MDR`; el opcode `21h` |
| T 17 | `FETCH F3 IR ← MDR` | `0x03000000` · `0x3300` | `En_MDR` y `Ld_IR` |
| T 18 | `FETCH F4 ALU INC` | `0x000D4000` · `0x0090` | Las cajas azules; «ALU PC+1» en la vertical |
| T 19 | `FETCH F5 PC ← ALU` | `0x40001000` · `0x4500` | PC `03h` |
| T 22 | `DECODE D3 MDR ← M[MAR]` · `Read(0x03)` | `0x14000000` · `0x0208` | Vista CPU: RD en 1 (lee el operando `81h`) |
| T 27 | `EXECUTE E2 MDR ← M[MAR]` · `MAR=0x081, MDR=0x03 Read(0x21)` | `0x14000000` · `0x0208` | **RD 1**; el carril de direcciones con `081h`, el de datos con `03h`. La página 4 está en el marco 1: física `21h` |
| T 28 | `STORE S1 BX ← MDR` · `BX=0x03` | `0x02000200` · `0x3900` | El tri-estado del MDR con su valor (naranja), BX con `Ld` (verde) y los demás en `Z` |
| T 52 | `STORE S1 M[MAR] ← MDR` · `Write(0x22, 0x08)` | `0x0A000000` · `0x3004` | **WR 1**: la escritura de `c` |

`CLK` es la paridad del reloj: cambia en cada pulso. `IOR` e `IOW` quedan en
0 en todo el programa, y `RST` solo se enciende durante RESET o Power.

**Tiempos medidos** (velocidad 10/10): el STEP INSTR inicial, sin animación,
unos 3 s; con *Animar datos*, cada STEP tarda de 0,2 a 2 s, el STEP INSTR de
`ADD` unos 9 s y el de `STORE` unos 18 s.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:12 | Portada `#p2-practica` | Hola, soy Leonardo Durán. En esta práctica seguimos las transferencias por bus, pulso a pulso: qué buffer conduce, cuál queda en Z y qué bits de la micro-palabra se encienden. | La portada queda al menos 3 s; después Alt+Tab a Excel. |
| 0:12–0:40 | Vista Disco | Cargo el programa c igual a a más b: dos lecturas de memoria, una suma y una escritura. La primera instrucción la ejecuto entera con STEP INSTR, sin animación, para ir rápido. Ahora marco Animar datos y paso a la vista Demo, que pone lado a lado la Unidad de Control y el log. El reloj marca T 14. | En **Program:**, elegir *2. c = a + b (diapositiva C++ y ASM)* y su **Load**. **STEP INSTR** (en los mandos). Marcar **Animar datos**. Clic en **Demo** y señalar el reloj. |
| 0:40–1:08 | T 15 · F1 | Ahora voy pulso a pulso. T 15, F1: el MAR recibe el PC. En la micro-palabra se encienden dos cajas: En_PC en naranja, porque el PC pone su valor, y Ld_MAR en verde, porque el MAR carga. La palabra es A0000000, y la vertical, 1100: emisor PC, destino MAR. Arriba del log aparece la fila 15. | **STEP**. Señalar el reloj, las dos cajas, la línea H, la línea V y la fila del log. |
| 1:08–1:32 | T 16 · F2 | T 16, F2: la lectura de memoria. Se encienden MEM_R, en morado, y Ld_MDR. En el log se lee Read: la memoria devolvió el byte 21h, el opcode de LOAD BX. | **STEP**. Señalar MEM_R y `Read(0x02)` en el log. |
| 1:32–1:48 | T 17 · F3 | T 17, F3: el MDR pone ese byte en el bus interno y el IR lo carga: En_MDR y Ld_IR. | **STEP**. Señalar las dos cajas y el IR. |
| 1:48–2:10 | T 18 y T 19 | F4 y F5: la ALU suma uno al PC, en azul, sin tocar los flags, y en F5 el resultado vuelve: se encienden En_ALU y Ld_PC. El PC ya vale 03h. | **STEP** ×2. Señalar las cajas azules y después el PC. |
| 2:10–2:22 | Vista CPU | Ahora miro los buses en la vista CPU. | **Vista CPU** (sobre la Unidad de Control). Mover la cámara abajo a la izquierda. |
| 2:22–3:02 | T 20 a T 27 | Avanzo hasta la lectura del dato b. Fíjense en CLK, abajo a la derecha: cambia en cada pulso. En D3 se lee el operando, y en E2 se enciende otra vez RD: el carril de direcciones lleva 081h, la dirección de b, y el de datos devuelve 03h. | **STEP** ×8, sin prisa. Señalar CLK al principio, RD en T 22 y, en T 27, RD, el carril de direcciones y el de datos. |
| 3:02–3:25 | T 28 · S1 | S1: BX recibe el MDR por el bus interno. El indicador del MDR muestra el 03 en naranja: es el único emisor. El de BX dice Ld, porque carga. Todos los demás buffers dicen Z: desconectados. | **STEP**. Señalar el tri-estado del MDR, el de BX y dos o tres `Z`. |
| 3:25–3:58 | T 52 | Con dos STEP INSTR paso la suma y la escritura de c. El último pulso de STORE es una escritura: ahora la que se enciende es WR, y el MDR conduce hacia la memoria. | **STEP INSTR** dos veces (unos 9 s y 18 s). Señalar WR. |
| 3:58–4:30 | Vista CPU | IOR e IOW siguen en cero: se usan con la entrada y salida, en el par cinco. RST solo se enciende durante un RESET o al pulsar Power. En resumen: un emisor por bus en cada pulso, la micro-palabra lo decide y las líneas de control dicen si se lee o se escribe. Gracias por ver. | Señalar IOR, IOW y RST. Mirar a cámara y cortar. |

## Si algo falla

- **Se pasó un pulso.** Seguir: cada pulso queda en el log, y basta con decir «este es el T 16». Si se pasaron varios, **Vista CPU** y **Ctrl + Inicio**, desmarcar *Animar datos*, **Load** del programa en **Program:** y repetir desde 0:12.
- **La vista Demo no muestra los botones.** Pulsar otra vez **Demo**: encuadra la Unidad de Control con STEP, STEP INSTR y Vista CPU encima.
- **RD o WR se ven apagados.** Están encendidos solo durante su pulso; si la toma pasó de largo, volver a cargar y repetir el bloque.

## Resultado que tiene que verse

F1 a F5 con sus micro-palabras (`0xA0000000`, `0x14000000`, `0x03000000`,
`0x000D4000`, `0x40001000`); `MEM_R` en la micro-palabra de T 16 y la
línea RD en 1 en T 27; el MDR como único emisor en T 28; WR en 1 en T 52.

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Ningún corte oculta un error: la práctica se ve en vivo.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
