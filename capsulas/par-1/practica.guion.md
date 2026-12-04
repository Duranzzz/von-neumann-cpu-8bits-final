# Guion · Par 1 · Práctica

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `1` · `practica` |
| Tarjeta | EF-40 ([#167](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/167)) |
| Expositor | Luna Saleth Gallego Martínez (`Luugallego17`) |
| Título en español | Una suma paso a paso: PC, IR, ALU y registros |
| Título en inglés | One addition step by step: PC, IR, ALU and registers |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | La [portada](../portadas.html#p1-practica) y la hoja **Simulador**: vista **Disco** para cargar y vista **CPU** para seguir la suma |
| Cámara | Abajo a la izquierda en las dos vistas: en Disco, sobre la parte baja del editor; en CPU, sobre la leyenda de los tri-estado. No tapa las fases, el Microprogram ni los registros |
| Preparado antes de grabar | Ver abajo |

## Objetivo

Seguir en vivo `ADD AX, BX` del programa *2. c = a + b*: cómo cambian el
PC, el MAR, el IR, la ALU y AX en cada pulso, y después una instrucción
completa con STEP INSTR.

## Antes de grabar

1. Abrir la **copia de grabación** del libro (ver la [guía](../GUIA-GRABACION.md#1-preparar-la-pc)) y maximizar Excel.
2. **Animar datos desmarcado** (se marca durante el video) y **Velocidad** en 10/10.
3. Pulsar la vista **Disco**: se ven los mandos, el editor y el catálogo.
4. Abrir la portada [`portadas.html#p1-practica`](../portadas.html#p1-practica) en el navegador, a pantalla completa (**F**).

**El programa** (*2. c = a + b (diapositiva C++ y ASM)*):

```asm
        LOAD AX, [A]   ; 000: 20 80
        LOAD BX, [B]   ; 002: 21 81
        ADD AX, BX     ; 004: 34
        STORE [C], AX  ; 005: 28 82
        HLT            ; 007: 00
        ORG 80h
A:      DB 5
B:      DB 3
C:      DB 0
```

**Valores que se van a ver.** Se comprobaron en el libro (vista previa de
`develop`, Excel 16.0 build 20625) con los botones STEP y STEP INSTR. El
reloj cuenta un T por micro-operación; los fallos de página no suman pulsos.

| STEP | Reloj | Fila del log | Señalar |
|---|---|---|---|
| — | T 28 | tras dos STEP INSTR | `AX = 05h (5)`, `BX = 03h (3)`, `PC = 04h`; el IR todavía dice `21 81` |
| 1 | T 29 | `FETCH F1 MAR ← PC` · `MAR=0x004` | MAR `004h`; fase **FETCH** |
| 2 | T 30 | `FETCH F2 MDR ← M[MAR]` · `MDR=0x34 Read(0x04)` | MDR `34h` |
| 3 | T 31 | `FETCH F3 IR ← MDR` | IR `34 --` |
| 4 | T 32 | `FETCH F4 ALU INC` · `ALU=0x05 (flags sin cambios)` | La ALU con Op 1 = PC y Op 2 = 1 |
| 5 | T 33 | `FETCH F5 PC ← ALU` · `PC=0x05` | PC `05h` |
| 6 | T 34 | `DECODE D1` · `IR=0x34 -> ADD AX, BX` | fase **DECODE**; Decoder `ADD AX, BX` |
| 7 | T 35 | `EXECUTE E1 TMP1 ← AX` · `TMP1=0x05` | TMP1 `05h`; fase **EXECUTE** |
| 8 | T 36 | `EXECUTE E2 TMP2 ← BX` · `TMP2=0x03` | TMP2 `03h` |
| 9 | T 37 | `EXECUTE E3 ALU ADD` · `ALU=0x08 ZF=0 CF=0 SF=0 OF=0` | Operation `ADD`; flags `0 0 0 0` |
| 10 | T 38 | `STORE S1 AX ← ALU` · `AX=0x08` | AX `08h (8)`; fase **STORE** |

Después, STEP INSTR ejecuta `STORE [C], AX` hasta el T 52
(`M[MAR] ← MDR`, `Write(0x22, 0x08)`, MAR `082h`), y otra vez STEP INSTR
ejecuta `HLT` hasta el T 59.

**Tiempos medidos** (velocidad 10/10): STEP INSTR sin animación, unos 3 s
cada una; con *Animar datos*, cada STEP tarda de 0,2 a 2 s, el STEP INSTR de
`STORE` unos 18 s y el de `HLT` unos 7 s. Las dos primeras instrucciones se
ejecutan sin animación porque la primera trae dos páginas del disco, y con
animación tardaría casi 40 s.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:12 | Portada `#p1-practica` | Hola, soy Luna Gallego. En esta práctica ejecutamos una suma en el simulador, micro-operación a micro-operación, y miramos cómo cambian el PC, el IR, la ALU y los registros. | La portada queda al menos 3 s; después pasar a Excel (Alt+Tab). |
| 0:12–0:35 | Vista Disco | Uso el programa dos del catálogo: c igual a a más b. Carga a en AX, b en BX, los suma y guarda el resultado en c. Lo elijo en Program y pulso Load: el programa queda en la memoria virtual y la CPU arranca de cero. | En **Program:**, elegir *2. c = a + b (diapositiva C++ y ASM)* y pulsar su **Load**. |
| 0:35–1:00 | Vista Disco | Las dos primeras instrucciones son las cargas de a y de b. Las ejecuto enteras con STEP INSTR, sin animación, para llegar rápido a la suma. Ahora marco Animar datos y paso a la vista CPU. | **STEP INSTR** dos veces (en los mandos). Marcar **Animar datos**. Clic en **CPU**. |
| 1:00–1:15 | Vista CPU | AX vale 5 y BX vale 3, y el PC apunta a 04h: la suma. | Señalar AX, BX y el PC. |
| 1:15–1:38 | Vista CPU · T 29 y T 30 | Ahora voy pulso a pulso con STEP. F1: el MAR recibe el PC, la dirección 004h. Se enciende FETCH. F2: la memoria responde con el byte 34h, que entra en el MDR. | **STEP** (T 29): señalar MAR y la fase. **STEP** (T 30): señalar MDR. |
| 1:38–2:06 | T 31 a T 33 | F3: el byte pasa al IR. Es el opcode de ADD AX, BX, y como ocupa un solo byte, el operando queda vacío. F4: la ALU suma uno al PC, sin tocar los flags. F5: el resultado vuelve al PC, que ya vale 05h. | **STEP** ×3. Señalar IR (`34 --`), la ALU (Op 1 = PC, Op 2 = 1) y el PC. |
| 2:06–2:24 | T 34 | D1: se enciende DECODE. El decodificador reconoce ADD AX, BX y el microprograma se completa con los pasos que faltan. | **STEP**. Señalar el Decoder y la lista Microprogram. |
| 2:24–3:02 | T 35 a T 37 | E1: AX pone su 5 en el bus interno y TMP1 lo carga. E2: BX pone su 3 y lo carga TMP2. E3: la ALU suma. Da 8, y los flags quedan en cero: no es cero, no hay acarreo, no es negativo y no hay desborde. | **STEP** ×3. Señalar TMP1, TMP2, el chip Operation y los cuatro flags. |
| 3:02–3:22 | T 38 | S1, el write-back: el resultado de la ALU entra en AX. AX parpadea y ahora vale 8. Se encendió STORE. Fueron diez pulsos, del T 29 al T 38. | **STEP**. Señalar AX y la fase STORE. |
| 3:22–3:52 | STEP INSTR | Ahora pulso STEP INSTR, que ejecuta una instrucción entera de una vez. Es STORE C, AX: guarda el 8 en c, en la dirección 082h. El log muestra cada pulso; arriba, el último: M de MAR recibe MDR. | **STEP INSTR** (botón sobre la CPU) y esperar a que termine. Señalar el MAR (`082h`), el MDR (`08h`) y la línea de arriba del log. |
| 3:52–4:10 | STEP INSTR | Una más: HLT detiene el reloj. El programa terminó en el T 59. | **STEP INSTR**. Señalar el reloj (`T 59`). |
| 4:10–4:30 | Vista CPU | En resumen: el PC avanzó solo, usando la ALU; el IR guardó la instrucción, y la ALU sumó lo que le pasaron TMP1 y TMP2. El resultado acabó en AX y después en la memoria. Gracias por ver. | Mirar a cámara y cortar. |

## Si algo falla

- **Un STEP de más o de menos.** Pulsar **Ctrl + Inicio** para ver los mandos, desmarcar *Animar datos*, elegir otra vez el programa en **Program:** y pulsar su **Load**, y repetir desde 0:35. LOAD deja todo como al principio; RESET no sirve, porque conserva lo que la ejecución anterior escribió.
- **Se olvidó desmarcar *Animar datos* antes de las dos cargas.** No es un error: la primera tarda unos 40 s, porque se ve cómo llegan las dos páginas. Seguir y recortar la espera en la edición, sin cortar ningún paso.
- **La vista CPU no muestra los registros a un tamaño legible.** Cerrar la cinta de opciones (**Ctrl + F1**) y volver a pulsar **CPU**.

## Resultado que tiene que verse

`AX = 08h (8)` tras el T 38, `c` (`082h`) = `08h` tras `STORE`, y el reloj en
`T 59` al llegar a `HLT`.

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Ningún corte oculta un error: la práctica se ve en vivo.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
