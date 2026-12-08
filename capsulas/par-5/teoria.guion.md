# Guion · Par 5 · Teoría

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `5` · `teoria` |
| Tarjeta | EF-44 ([#171](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/171)) |
| Expositor | Belén Mejía Medina (`belenmejia07`) |
| Título en español | E/S mapeada: cola del teclado, LCD, IN y OUT |
| Título en inglés | Memory-mapped I/O: keyboard queue, LCD, IN and OUT |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | Las 6 diapositivas de [`teoria.diapositivas.html`](teoria.diapositivas.html), a pantalla completa |
| Cámara | Arriba a la derecha, dentro del recuadro que marca la tecla **C** |
| Preparado antes de grabar | Las diapositivas abiertas en la 1 (portada), con **F** para la pantalla completa |

## Objetivo

Quien mire el video sabe dónde viven la cola del teclado y el búfer del LCD,
cómo funciona una cola circular, qué hacen IN y OUT en cada pulso, con
`En_KBD` y `Ld_LCD`, y por qué el programa 2 sondea el teclado.

## Material

| Diapositiva | Enlace | Qué muestra |
|---|---|---|
| 1 | [`#1`](teoria.diapositivas.html#1) | Portada ES/EN |
| 2 | [`#2`](teoria.diapositivas.html#2) | El marco 7: cola `E0h`–`E7h`, LCD `E8h`–`EFh`; puertos y líneas `IO_R`/`IO_W` |
| 3 | [`#3`](teoria.diapositivas.html#3) | La cola circular llena con «HOLA CPU» |
| 4 | [`#4`](teoria.diapositivas.html#4) | `IN AX, [KBD]` pulso a pulso, con `En_KBD` |
| 5 | [`#5`](teoria.diapositivas.html#5) | `OUT [LCD], AX` pulso a pulso, con `Ld_LCD`, y el cursor que da la vuelta |
| 6 | [`#6`](teoria.diapositivas.html#6) | El programa 2 (sondeo) y el resumen |

Los microprogramas son los de `vba/ModSecuenciador.bas` (README §8). Las
cifras de la diapositiva 6 (50 instrucciones y 581 micro-operaciones con 8
teclas) son las que muestra la consola en la captura
[`vista-es.png`](../../docs/img/vista-es.png).

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:15 | Diapositiva 1: portada | Hola, soy Belén Mejía, del equipo «En mi compu sí le daba». En esta cápsula vemos cómo la CPU se comunica con el teclado y con la pantalla LCD: la entrada y salida mapeada en memoria. | Mirar a cámara. La portada queda al menos 3 s. |
| 0:15–1:00 | Diapositiva 2: el marco 7 | Los periféricos de nuestro simulador tienen su memoria dentro del mapa: el marco 7 de la RAM. De E0h a E7h está la cola del teclado, de ocho bytes; de E8h a EFh, el búfer de video del LCD, también de ocho. Ese marco nunca se pagina ni pasa por la caché, porque un dato que cambia solo no puede quedarse viejo en una copia. La CPU llega a él con dos instrucciones, IN y OUT. En esos ciclos, el bus de direcciones lleva un número de puerto, cero para el teclado y uno para el LCD, y en el bus de control se activan IO_R o IO_W en lugar de las líneas de memoria. | → al empezar. Señalar las dos filas resaltadas y las tres viñetas. |
| 1:00–1:55 | Diapositiva 3: la cola | El teclado guarda las teclas en una cola circular de ocho bytes. Cada tecla entra como su código ASCII en la posición T, la cola, y T avanza. La instrucción IN lee la posición H, la cabeza, y H avanza. Después de E7h, las dos vuelven a E0h: por eso es circular. Si escribimos HOLA CPU, son exactamente ocho teclas y la cola queda llena: una novena se rechaza a la vista. Y si la cola está vacía, IN devuelve cero. | → al empezar. Recorrer el anillo desde `E0h` y señalar «8 / 8». |
| 1:55–2:45 | Diapositiva 4: IN | Veamos IN AX, KBD por dentro. Después de la búsqueda, en E1 el MAR recibe el número de puerto del teclado. En E2 viene lo importante: se activa IO_R, la lectura de E/S, y el teclado habilita su buffer tri-estado, En_KBD, para poner la cabeza de la cola en el bus de datos. El MDR la carga. Y en S1, AX recibe el MDR. Fuera de ese pulso, el buffer del teclado queda en Z, como cualquier otro emisor. | → al empezar. Bajar por la tabla; detenerse en la fila E2. |
| 2:45–3:35 | Diapositiva 5: OUT | OUT LCD, AX es el camino inverso. En E1, el MAR recibe el puerto del LCD. En E2, AX pasa al MDR. Y en S1 se activa IO_W: el MDR pone el byte en el bus de datos y el registro del LCD lo captura con Ld_LCD. El byte va a la posición del cursor, que avanza. Después de EFh vuelve a E8h: si escribimos diez letras, de la A a la J, las dos últimas pisan a las primeras y la pantalla muestra I, J, C, D, E, F, G, H. | → al empezar. Señalar la fila S1 y después el LCD de la diapositiva. |
| 3:35–4:30 | Diapositiva 6: el sondeo | ¿Cómo sabe el programa que llegó una tecla? Preguntando: eso es el sondeo, o polling. El programa 2 lee el teclado con IN; como IN no cambia los flags, CMP AX con cero decide. Si es cero, la cola estaba vacía y vuelve a leer. Si no, manda el carácter al LCD con OUT y cuenta una tecla menos. Para cerrar: los búferes viven en la RAM, IN y OUT usan puertos y líneas de E/S, y el teclado y el LCD tienen su propio tri-estado. Gracias por ver. | → al empezar. Señalar las líneas del código al nombrarlas. Mirar a cámara al final. |

## Antes de grabar

- [ ] El texto leído en voz alta cabe en 4:30 (cronometrar un ensayo).
- [ ] La cámara está arriba a la derecha, dentro del recuadro de la tecla **C**, y la tecla **C** volvió a ocultarlo.
- [ ] Las diapositivas están a pantalla completa (**F**) y en la 1.
- [ ] Las notificaciones del sistema están desactivadas (lista de la [guía](../GUIA-GRABACION.md#2-lista-corta-antes-de-cada-toma)).

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
