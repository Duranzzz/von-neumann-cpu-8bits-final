# Guion · Par 3 · Práctica

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `3` · `practica` |
| Tarjeta | EF-42 ([#169](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/169)) |
| Expositor | Belén Mejía Medina (`belenmejia07`) |
| Título en español | Fallo, acierto y escritura en las cachés |
| Título en inglés | Miss, hit and write in the caches |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | La [portada](../portadas.html#p3-practica) y la hoja **Simulador** encuadrada en los paneles **Cache hierarchy** y la **consola del sistema** |
| Cámara | Arriba a la derecha, sobre la parte alta de la consola, que queda vacía: las órdenes y sus respuestas salen abajo |
| Preparado antes de grabar | Ver abajo |

## Objetivo

Ejecutar el *Programa 6 · Recorridos de la caché (L1/L2/RAM)* instrucción a
instrucción y señalar, con los paneles reales, un primer fallo con recarga
desde la RAM, un acierto por localidad espacial, una escritura
write-through y un acierto de L2 en la segunda vuelta, con la tasa de
aciertos de cada nivel.

## Antes de grabar

1. Abrir la **copia de grabación** del libro ([guía](../GUIA-GRABACION.md#1-preparar-la-pc)) y maximizar Excel.
2. **Animar datos** marcado y **Velocidad** en 10/10.
3. Vista **Disco**. En **Program:** (arriba del catálogo) elegir *Programa 6 · Recorridos de la caché (L1/L2/RAM)* y pulsar el **Load** de esa fila. Las cachés quedan vacías y los contadores en 0.
4. **Encuadre.** Las cachés no tienen vista propia y los mandos quedan lejos, así que se avanza con la consola:
   1. pulsar la vista **Todo**;
   2. seleccionar con el ratón desde la esquina superior izquierda del panel **Cache hierarchy** hasta la esquina inferior derecha de la **consola del sistema**;
   3. **Vista → Zoom → Ampliar selección** y cerrar la cinta con **Ctrl + F1**;
   4. hacer clic en una celda vacía y después en la entrada de la consola, tras el `>`.
5. Comprobar que se leen los contadores de L1I, L1D y L2 (`H · M · %`), el panel **Cache path** y la consola. Si no se leen, encuadrar solo de **Cache hierarchy** hasta la entrada de la consola, sin el teclado en pantalla.
6. Abrir la portada [`portadas.html#p3-practica`](../portadas.html#p3-practica) a pantalla completa (**F**).

La orden `INSTR` de la consola hace lo mismo que **STEP INSTR** y responde,
por ejemplo, `OK: INSTR → 14 micro-operación(es); la última: STORE S1 AX ← MDR | PC=02h`.

**El programa:**

```asm
vuelta: LOAD AX, [A]   ; RAM -> L2 -> L1D; luego L2 HIT
        LOAD BX, [B]   ; misma línea: L1D HIT
        STORE [B], AX  ; write-through: L1D, L2 y RAM
        LOAD DX, [C]   ; otra línea: L1D pasa a C
        STORE [B], DX  ; L1D MISS, L2 HIT: L2 y RAM
        INC CX
        CMP CX, 2
        JNZ vuelta     ; 2a vuelta: L1 MISS, L2 HIT
        ...            ; (sigue hasta HLT)
        ORG 040h
A:      DB 11h
B:      DB 22h
        ORG 048h
C:      DB 33h
```

El código está en el marco 0 y los datos en el marco 1, así que `A` y `B`
tienen las direcciones físicas `20h` y `21h`, y `C`, `28h`.

**Contadores después de cada `INSTR`.** Se comprobaron en el libro (vista
previa de `develop`, Excel 16.0 build 20625), y coinciden con la traza del
programa 6 del [README](../../README.md#programa-6--recorridos-de-la-caché-l1l2ram-114).
El tiempo es el de cada `INSTR` con *Animar datos* a 10/10.

| `INSTR` | Tiempo | Instrucción | Acceso que se señala | L1I | L1D | L2 | RAM |
|---|---:|---|---|---|---|---|---|
| 1 | 39 s | `LOAD AX, [A]` | `D 20h`: L1D MISS → L2 MISS → RAM → L2 → L1D | H 1 · M 1 | H 0 · M 1 | H 0 · M 2 | 2 líneas leídas |
| 2 | 16 s | `LOAD BX, [B]` | `D 21h`: **L1D HIT** | H 3 · M 1 | H 1 · M 1 · 50.0 % | H 0 · M 2 | igual |
| 3 | 18 s | `STORE [B], AX` | `W 21h`: L1D HIT, L2 HIT y la RAM | H 5 · M 1 | H 2 · M 1 · 66.7 % | H 1 · M 2 | 1 byte escrito |
| 4 | 19 s | `LOAD DX, [C]` | `D 28h`: L1D MISS → L2 MISS → RAM | H 7 · M 1 | H 2 · M 2 | H 1 · M 3 | 3 líneas |
| 5 | 20 s | `STORE [B], DX` | `I 08h`: L1I MISS (otra línea de código); `W 21h`: L1D MISS, L2 HIT | H 8 · M 2 | H 2 · M 3 | H 2 · M 4 | 4 líneas · 2 bytes |
| 6–8 | 37 s | `INC`, `CMP`, `JNZ` | solo aciertos en L1I | H 13 · M 2 | igual | igual | igual |
| 9 | 17 s | `LOAD AX, [A]` (2.ª vuelta) | `D 20h`: L1D MISS, **L2 HIT**; la RAM no se lee | H 14 · M 3 · 82.4 % | H 2 · M 4 · 33.3 % | H 4 · M 4 · 50.0 % | sigue en 4 líneas |

La primera `INSTR` tarda más porque antes trae del disco las páginas del
código y de los datos; esa animación pasa en la zona de la MMU, fuera del
encuadre. Al llegar a `HLT`: L1I `H 31 · M 6 · 83.8 %`, L1D
`H 4 · M 8 · 33.3 %`, L2 `H 8 · M 8 · 50.0 %` y la RAM con 7 líneas leídas y
5 bytes escritos.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:12 | Portada `#p3-practica` | Hola, soy Belén Mejía. En esta práctica vemos las cachés en acción: un fallo, un acierto, una escritura y la tasa de aciertos de cada nivel. | La portada queda al menos 3 s; después Alt+Tab a Excel. |
| 0:12–0:37 | Encuadre: cachés y consola | Tengo cargado el programa 6 del catálogo: dos vueltas que leen A, B y C y escriben en B. A la izquierda están las tres cachés, vacías; debajo, el panel Cache path, que cuenta cada acceso tal como ocurrió. A la derecha, la consola: con la orden INSTR ejecuto una instrucción completa. | Señalar L1I, L1D, L2, Cache path y la consola. |
| 0:37–1:17 | `INSTR` 1 | Primera instrucción: LOAD AX, A. Tarda un poco más, porque antes la MMU trae del disco las páginas del código y de los datos. Ahora sí: la búsqueda falla en L1I y en L2, porque todo arranca vacío. Y el dato A también falla: en Cache path se ve el camino, de la RAM a L2 y de L2 a L1D. La línea 20h ya está en las dos cachés. | Escribir `INSTR` y Enter. Esperar a que termine (unos 39 s). Señalar la fila `D 20h` de Cache path, la línea nueva de L1D y la de L2, y el MISS rojo. |
| 1:17–1:39 | `INSTR` 2 | Segunda: LOAD BX, B. Ahora L1D acierta: HIT en verde. B está en la dirección 21h, en la misma línea que A, que ya trajimos. Es la localidad espacial. L1D va un acierto y un fallo: 50 %. | `INSTR` + Enter. Señalar el HIT verde de L1D y su contador. |
| 1:39–2:02 | `INSTR` 3 | Tercera: STORE B, AX, una escritura. Como es write-through, el byte se escribe en L1D, que tiene la línea, en L2 y también en la RAM. Abajo, la RAM cuenta un byte escrito. | `INSTR` + Enter. Señalar el byte nuevo en la línea de L1D, la de L2 y el tráfico con la RAM. |
| 2:02–2:44 | `INSTR` 4 y 5 | LOAD DX, C lee otra línea, la 28h: fallo en las dos, y L1D cambia de línea. Después, STORE B, DX: la búsqueda pasa a la segunda línea de código, que tampoco estaba; y como L1D ya no tiene la línea de B, la escritura va solo a L2 y a la RAM. | `INSTR` + Enter dos veces. Señalar la línea `28h` en L1D y, tras la segunda, la fila `W 21h` de Cache path. |
| 2:44–3:22 | `INSTR` 6, 7 y 8 | INC, CMP y el salto: solo búsquedas de código, y todas aciertan en L1I, porque ese código ya está en su línea. Es la otra cara de la localidad: un bucle repite las mismas instrucciones, así que cada vuelta encuentra el código en la caché. La tasa de L1I sube. | `INSTR` + Enter tres veces. Señalar el contador de L1I. |
| 3:22–3:52 | `INSTR` 9 | Segunda vuelta: otra vez LOAD AX, A. L1D tiene la línea de C, así que falla, pero L2 acierta: la línea de A seguía ahí. La RAM no se lee; su contador no cambió. Es la localidad temporal. L2 ya va 4 aciertos y 4 fallos. | `INSTR` + Enter. Señalar el HIT de L2, la fila `D 20h` y el contador de la RAM. |
| 3:52–4:30 | Contadores | Fíjense en las tasas: L1I acierta un 82 %, porque el código se repite; L1D, un 33 %, y L2, la mitad. Al terminar las dos vueltas, L1I llega al 84 % y la RAM solo leyó siete líneas en todo el programa. En resumen: primero se falla y se trae una línea; después, los vecinos y las repeticiones aciertan. Gracias por ver. | Señalar los tres contadores. Mirar a cámara y cortar. |

## Si algo falla

- **La consola no responde.** Hacer clic otra vez en la entrada, tras el `>`, escribir la orden y pulsar **Enter** o **Send**.
- **Se ejecutó una instrucción de más.** No pasa nada: decir cuál fue y seguir; los contadores de la tabla de arriba permiten ubicarse. Para empezar de cero, escribir `CARGAR` en la consola: vuelve a cargar el programa 6 y vacía las cachés.
- **La primera `INSTR` parece detenida.** Está trayendo las páginas del disco fuera del encuadre: esperar a que la consola responda (unos 40 s) y seguir.

## Resultado que tiene que verse

Un MISS en L1D y en L2 en la primera lectura de `A`, un HIT en L1D al leer
`B`, una escritura que llega a la RAM, y en la segunda vuelta un acierto de
L2 sin lectura de la RAM, con los contadores de la tabla.

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Ningún corte oculta un error: la práctica se ve en vivo.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
