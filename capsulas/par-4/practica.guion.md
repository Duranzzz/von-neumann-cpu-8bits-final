# Guion · Par 4 · Práctica

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `4` · `practica` |
| Tarjeta | EF-43 ([#170](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/170)) |
| Expositor | Luna Saleth Gallego Martínez (`Luugallego17`) |
| Título en español | Un fallo de página en vivo: víctima, write-back y recarga |
| Título en inglés | A live page fault: victim, write-back and reload |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | La [portada](../portadas.html#p4-practica) y la vista **Disco** de la hoja **Simulador**: mandos, swap, tabla de marcos, MMU y *Policy* |
| Cámara | Abajo a la izquierda, sobre la parte baja del editor, que queda vacía |
| Preparado antes de grabar | Ver abajo |

## Objetivo

Provocar en vivo, con el *Programa 3 · Fallos de página y caché
(FIFO/LRU)* y la política FIFO, los primeros fallos con marcos libres, el
primer reemplazo, la recarga de la página del código y un write-back de una
página sucia, y leer los contadores al final.

## Antes de grabar

1. Abrir la **copia de grabación** del libro ([guía](../GUIA-GRABACION.md#1-preparar-la-pc)) y maximizar Excel.
2. **Animar datos** marcado y **Velocidad** en 10/10. Durante el video se desmarca y se vuelve a marcar: la animación queda en los tres fallos que se explican.
3. Pulsar la vista **Disco**. Comprobar que se ven los mandos (STEP INSTR, RUN, *Animar datos*), el área de swap, la tabla de marcos, el panel MMU y *Policy*.
4. Abrir la portada [`portadas.html#p4-practica`](../portadas.html#p4-practica) a pantalla completa (**F**).

**El programa** (dos vueltas por 8 páginas con 7 marcos):

```asm
        MOV CX, 2          ; 00   dos vueltas
vuelta: LOAD AX, [020h]    ; 02   página 1
        LOAD BX, [021h]    ; 04   misma línea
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

**Qué pasa en cada STEP INSTR con FIFO.** Los avisos de la MMU y los
contadores se comprobaron en el libro (vista previa de `develop`, Excel 16.0
build 20625). Los tiempos son a 10/10: sin animación, unos 3 s por
instrucción; con animación, lo que indica la tabla.

| STEP INSTR | Instrucción | Aviso de la MMU | Fallos | Animar datos | Qué señalar |
|---|---|---|---:|---|---|
| 1 | `MOV CX, 2` | `Page 0 in frame 0 · R = 1` (la página 0 acaba de entrar en el marco 0) | 1 | sí, unos 24 s | Primer fallo: el código entra en el marco libre más bajo |
| 2 a 8 | las seis lecturas y el `STORE` de la vuelta 1 | `Page fault: page 1 -> free frame 1` … `page 6 -> free frame 6` | 7 | no | En la 6 (`STORE [080h], BX`), la fila 4 pasa a `D = 1` |
| 9 | `LOAD AX, [100h]` | `Page fault: page 8 -> frame 0, evicts page 0 (FIFO)` | 8 | sí, unos 31 s | *Policy*: 1 expulsión, 0 write-back |
| 10 | `DEC CX` (en `012h`) | `Page fault: page 0 -> frame 1, evicts page 1 (FIFO)` | 9 | no | El código tuvo que volver |
| 11 a 14 | `JNZ` y la vuelta 2 hasta `LOAD AX, [040h]` | `page 1 -> frame 2, evicts page 2` y `page 2 -> frame 3, evicts page 3` | 11 | no | |
| 15 | `LOAD AX, [060h]` | `Page fault: page 3 -> frame 4, evicts page 4 (FIFO, written back)` | 12 | sí, unos 32 s | **Write-back:** en el swap, la celda `080h` pasa de `00` a `22`; *Policy*: 1 write-back |

Después, RUN sin animación termina en unos 16 s. Al llegar a `HLT`:
**17 fallos, 10 expulsiones y 1 write-back**, y `AX = 77h`, `BX = 22h`,
`CX = 0`.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:12 | Portada `#p4-practica` | Hola, soy Luna Gallego. En esta práctica provocamos fallos de página en vivo: veremos la víctima, el write-back de una página modificada y la recarga en la RAM. | La portada queda al menos 3 s; después Alt+Tab a Excel. |
| 0:12–0:45 | Vista Disco | Uso el programa 3 del catálogo: recorre dos veces ocho páginas, pero solo hay siete marcos. Lo elijo en Program y pulso Load. Después de cargar elijo la política: FIFO. A la izquierda está el swap, con las dieciséis páginas; en el centro, la tabla de marcos, todavía vacía; y a la derecha, la MMU con sus contadores. | En **Program:** elegir *Programa 3 · Fallos de página y caché (FIFO/LRU)* y pulsar su **Load**. En **Policy**, elegir **FIFO**. Señalar el swap, la tabla y el panel MMU. |
| 0:45–1:15 | STEP INSTR 1 | Primera instrucción. La búsqueda falla: la página 0 no está en la RAM. El reloj se detiene, la MMU lo marca en rojo y la página viaja del swap al marco 0, el libre más bajo. En la tabla, la fila 0 tiene ahora P en uno. | **STEP INSTR** y seguir la animación (unos 24 s). Señalar el aviso de la MMU y la fila 0 de la tabla. |
| 1:15–1:50 | STEP INSTR 2 a 8 | Para llenar los marcos voy más rápido, sin animación. Cada lectura nueva trae su página al siguiente marco libre: la 1, la 2, la 3… Esta es la escritura en la página 4: su bit D pasa a uno, porque ahora la RAM tiene un dato que el disco no tiene. Con la página 6, los siete marcos están llenos. | Desmarcar **Animar datos**. **STEP INSTR** siete veces. Tras la sexta, señalar `D = 1` en la fila 4. Tras la séptima, señalar los marcos 0 a 6 ocupados. |
| 1:50–2:35 | STEP INSTR 9 | Ahora la página 8, con animación. No queda marco libre, así que FIFO elige víctima: la que entró primero, la página 0, la del código. Como no estaba modificada, no hace falta write-back: se reemplaza. La MMU lo dice: página 8 al marco 0, expulsa la página 0. Policy cuenta una expulsión. | Marcar **Animar datos**. **STEP INSTR** (unos 31 s), siguiendo cada paso con el puntero. Señalar el aviso, las filas 0 y 8 de la tabla y *Policy*. |
| 2:35–2:55 | STEP INSTR 10 | Y aquí se ve el problema de FIFO: la siguiente instrucción, DEC CX, está en la página 0, que acaba de salir. Nuevo fallo: el código vuelve, al marco 1, y sale la página 1. | Desmarcar **Animar datos**. **STEP INSTR**. Señalar el aviso y la fila 0 otra vez con `P = 1`. |
| 2:55–3:48 | STEP INSTR 11 a 15 | Empieza la segunda vuelta y cada página vuelve, echando a la siguiente más antigua. Atención a la próxima, que va con animación: para traer la página 3, la víctima es la 4, que tiene D en uno. Primero sus 32 bytes vuelven al disco: el write-back. En el swap, la celda 080h ya no tiene 00, tiene 22, el valor que escribió el STORE. Policy cuenta un write-back. | **STEP INSTR** cuatro veces. Marcar **Animar datos** y **STEP INSTR** (unos 32 s). Señalar la fila 4 (`P = 0`), la celda `080h` del swap y el contador de write-back. |
| 3:48–4:12 | RUN | Para terminar, desmarco Animar datos y pulso RUN. Al llegar a HLT, FIFO hizo 17 fallos, 10 expulsiones y un write-back. Con LRU serían 15 fallos, porque LRU no echa el código. | Desmarcar **Animar datos** y pulsar **RUN ▶** (unos 16 s). Señalar los fallos de la MMU y los contadores de *Policy*. |
| 4:12–4:30 | Vista Disco | En resumen: un fallo detiene el reloj, elige un marco, salva la víctima si está sucia y trae la página del disco. Gracias por ver. | Mirar a cámara y cortar. |

## Si algo falla

- **Se eligió la política antes de Load.** No pasa nada si se vuelve a elegir **FIFO** después de **Load** y antes del primer STEP INSTR.
- **Se pasaron instrucciones.** Pulsar **Load** del programa 3 otra vez (no RESET: conserva en el swap lo que escribió la vuelta anterior), elegir **FIFO** y repetir desde 0:45.
- **Se olvidó desmarcar *Animar datos* en las instrucciones 2 a 8.** Cada una tarda entonces entre 15 y 31 s: seguir, y recortar la espera en la edición sin cortar ningún paso.

## Resultado que tiene que verse

El primer reemplazo (`page 8 -> frame 0, evicts page 0`), la recarga de la
página 0, el write-back de la página 4 (`080h` = `22` en el swap) y, al
final, 17 fallos, 10 expulsiones y 1 write-back con FIFO.

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Ningún corte oculta un error: la práctica se ve en vivo.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
