# Guion · Par 5 · Práctica

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `5` · `practica` |
| Tarjeta | EF-44 ([#171](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/171)) |
| Expositor | Belén Mejía Medina (`belenmejia07`) |
| Título en español | Del teclado al LCD, carácter a carácter |
| Título en inglés | From keyboard to LCD, one character at a time |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | La [portada](../portadas.html#p5-practica), la vista **Disco** para cargar y la vista **E/S** de la hoja **Simulador**: teclado y cola, LCD, consola y teclado en pantalla |
| Cámara | Abajo a la izquierda. En la vista E/S queda sobre el margen del panel, a la izquierda de **Caps** y **Shift**; arriba quedan las líneas `IOR` e `IOW` del bus, y a la derecha, la consola |
| Preparado antes de grabar | Ver abajo |

## Objetivo

Llenar la cola con el teclado en pantalla, ver el rechazo de la novena
tecla, y detener la CPU justo en el pulso en que el teclado pone la tecla en
el bus (`IN`, `En_KBD`) y en el que el LCD la toma (`OUT`, `Ld_LCD`).
Después, terminar el programa y ver «HOLA CPU» en el LCD.

## Antes de grabar

1. Abrir la **copia de grabación** del libro ([guía](../GUIA-GRABACION.md#1-preparar-la-pc)) y maximizar Excel.
2. **Animar datos desmarcado** (se marca y se desmarca durante el video) y **Velocidad** en 10/10.
3. Pulsar la vista **Disco**. El teclado en pantalla está en mayúsculas (**Caps** en verde).
4. Abrir la portada [`portadas.html#p5-practica`](../portadas.html#p5-practica) a pantalla completa (**F**).

**Las teclas, en orden:** `H` `O` `L` `A` **Space** `C` `P` `U` (8 teclas,
`48 4F 4C 41 20 43 50 55` en `E0h`–`E7h`), y después `X` para el rechazo.

**Las órdenes de la consola** (cada una, seguida de **Enter**): `PASO 8`,
`PASO 39`, `EJECUTAR` y `ESTADO`. `PASO n` ejecuta n micro-operaciones,
como n veces **STEP**, y `EJECUTAR` hace lo mismo que **RUN**.

**Qué se ve en cada paso.** Se comprobó en el libro (vista previa de
`develop`, Excel 16.0 build 20625). Los tiempos son a 10/10.

| Paso | Dónde queda la CPU | Qué señalar | Tiempo |
|---|---|---|---|
| **STEP INSTR**, en la vista Disco | Tras `LOAD CX, [CANT]`: CX = 8 | (la primera instrucción trae del disco las páginas 0 y 4) | unos 3 s, sin animación |
| Las 8 teclas | — | *In queue* `8 / 8`, H y T en `E0h` | — |
| `X` | — | `Queue full (8 of 8): key 'X' rejected` | — |
| `PASO 8` | En `E2` de `IN AX, [KBD]`: `MDR ← KBD (IO_R, En_KBD)`, `MDR=0x48`, micro-palabra `0x0400000A` | `Tri-state buffer: En_KBD = 1, drives the data bus`, la línea `IOR` en 1, la cabeza en `E1h` y `7 / 8` | unos 7 s, con animación |
| `PASO 39` | En `S1` de `OUT [LCD], AX`: `LCD ← MDR (IO_W, Ld_LCD)`, micro-palabra `0x02000005` | `Latch open (Ld_LCD = 1)`, la línea `IOW` en 1, la `H` en `E8h` y el cursor en `E9h` | unos 28 s, con animación |
| `EJECUTAR` | Hasta `HLT`: 520 micro-operaciones más | `HOLA CPU` en el LCD, el cursor otra vez en `E8h` y la cola en `0 / 8` | unos 100 s, sin animación |
| `ESTADO` | — | `fase HALT \| instr 50 \| ciclos 581` | — |

Entre los dos `PASO`, la CPU termina `IN` (AX recibe `48h`, la H), compara
AX con 0 (`CMP`), no salta (`JZ`) y ejecuta `OUT`.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:12 | Portada `#p5-practica` | Hola, soy Belén Mejía. En esta práctica escribimos en el teclado del simulador y seguimos un carácter desde la cola hasta la pantalla LCD. | La portada queda al menos 3 s; después Alt+Tab a Excel. |
| 0:12–0:36 | Vista Disco | Uso el programa 2 del catálogo, el eco del teclado. Lo elijo en Program y pulso Load. La primera instrucción carga en CX cuántas teclas hay que leer: ocho. La ejecuto con STEP INSTR. Marco Animar datos y paso a la vista de entrada y salida. | En **Program:**, elegir *Programa 2 · Eco del teclado en el LCD* y su **Load**. **STEP INSTR**. Marcar **Animar datos**. Clic en **E/S**. |
| 0:36–0:46 | Vista E/S | Arriba, la cola del teclado, vacía; debajo, el LCD, en blanco; a la derecha, la consola, y abajo, el teclado en pantalla. | Señalar *In queue*, el LCD, la consola y el teclado en pantalla. |
| 0:46–1:12 | Teclado en pantalla | Escribo HOLA CPU. Cada clic mete un byte en la cola, con su código ASCII: H es 48h, O es 4Fh… La T avanza con cada tecla. Son ocho: la cola está llena, ocho de ocho. | Clic en `H`, `O`, `L`, `A`, **Space**, `C`, `P`, `U`. Señalar la fila *Hex* y `8 / 8`. |
| 1:12–1:22 | Novena tecla | Una novena, la X, se rechaza: la cola solo tiene ocho bytes. | Clic en `X`. Señalar el aviso `Queue full (8 of 8): key 'X' rejected`. |
| 1:22–1:45 | `PASO 8` | Ahora avanzo ocho micro-operaciones con la consola y me detengo justo en la lectura del teclado. Se enciende IOR, la lectura de E/S, y el teclado habilita su buffer: En_KBD vale uno y pone la H en el bus de datos. La cabeza de la cola pasa a E1h: quedan siete. | Clic en la entrada de la consola, `PASO 8` + Enter. Señalar `IOR`, la línea `Tri-state buffer: En_KBD = 1`, la marca H en `E1h` y `7 / 8`. |
| 1:45–2:22 | `PASO 39` | AX recibe la H. Ahora el programa compara AX con cero: si fuera cero, la cola estaría vacía y volvería a leer. No es cero, así que sigue y ejecuta OUT. Avanzo hasta el último pulso de OUT: se enciende IOW, la escritura de E/S, y el latch del LCD se abre, Ld_LCD. La H aparece en la primera posición, E8h, y el cursor pasa a E9h. | `PASO 39` + Enter (unos 28 s). Al terminar, señalar `IOW`, la línea `Latch open (Ld_LCD = 1)`, la `H` del LCD y el cursor. |
| 2:22–2:32 | Mandos | Para el resto, desmarco Animar datos, así va más rápido, y vuelvo a la vista de entrada y salida. | **Ctrl + Inicio**, desmarcar **Animar datos**, clic en **E/S**. |
| 2:32–4:15 | `EJECUTAR` | Con EJECUTAR, el programa corre hasta el final. Miren la cola: la cabeza avanza letra por letra, y el LCD va mostrando O, L, A, el espacio, C, P y U. En cada vuelta, IN lee la cabeza de la cola, CMP comprueba que no sea cero, OUT la manda al LCD y DEC descuenta una tecla. Si la cola se vaciara antes de tiempo, el programa seguiría preguntando, sin avanzar: eso es el sondeo. Arriba se ven parpadear IOR e IOW, las dos líneas de entrada y salida. Ya está: HOLA CPU. La cola está vacía y el cursor volvió a E8h. | `EJECUTAR` + Enter. Señalar la cabeza de la cola y el LCD mientras corre (unos 100 s). Al terminar, señalar el LCD y `0 / 8`. |
| 4:15–4:30 | `ESTADO` | ESTADO lo resume: cincuenta instrucciones y 581 micro-operaciones. La cola guarda, IN lee y OUT muestra. Gracias por ver. | `ESTADO` + Enter. Señalar la línea de la consola. Mirar a cámara y cortar. |

## Si algo falla

- **Se escribió una tecla de más o equivocada antes de ejecutar.** **Backspace** del teclado en pantalla borra la última tecla que sigue en la cola.
- **La consola no responde.** Hacer clic otra vez en la entrada, tras el `>`, y pulsar **Enter** o **Send**.
- **Hay que repetir la toma.** Vista **Disco** (**Ctrl + Inicio**), desmarcar *Animar datos*, **Load** del programa 2 en **Program:** y empezar desde 0:12. LOAD vacía la cola y el LCD.

## Resultado que tiene que verse

La cola llena (`8 / 8`) con `48 4F 4C 41 20 43 50 55`, la `X` rechazada,
`En_KBD = 1` con `IOR` en el pulso de lectura, `Ld_LCD = 1` con `IOW` y la
`H` en `E8h`, y al final `HOLA CPU` en el LCD, la cola en `0 / 8` y
`ESTADO` con 50 instrucciones y 581 ciclos.

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Ningún corte oculta un error: la práctica se ve en vivo.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
