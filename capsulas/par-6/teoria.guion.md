# Guion · Par 6 · Teoría

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `6` · `teoria` |
| Tarjeta | EF-45 ([#172](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/172)) |
| Expositor | Leonardo Durán Cuenca (`Duranzzz`) |
| Título en español | Diseño de la ISA: del mnemónico al código máquina |
| Título en inglés | Designing the ISA: from mnemonic to machine code |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | Las 6 diapositivas de [`teoria.diapositivas.html`](teoria.diapositivas.html), a pantalla completa |
| Cámara | Arriba a la derecha, dentro del recuadro que marca la tecla **C** |
| Preparado antes de grabar | Las diapositivas abiertas en la 1 (portada), con **F** para la pantalla completa |

## Objetivo

Quien mire el video entiende cómo se codifica una instrucción (operación y
modo en el opcode, el bit A8), los modos de direccionamiento con `[BX]`, y
cómo el catálogo guarda los programas en disco.

## Material

| Diapositiva | Enlace | Qué muestra |
|---|---|---|
| 1 | [`#1`](teoria.diapositivas.html#1) | Portada ES/EN |
| 2 | [`#2`](teoria.diapositivas.html#2) | Los grupos del opcode (README §9) |
| 3 | [`#3`](teoria.diapositivas.html#3) | El programa con los siete modos y sus bytes; `27h` bit a bit |
| 4 | [`#4`](teoria.diapositivas.html#4) | Los siete modos, con bytes y micro-operaciones |
| 5 | [`#5`](teoria.diapositivas.html#5) | El ejemplo 4 del catálogo, *Suma de un arreglo con [BX]* (SUMA = 51) |
| 6 | [`#6`](teoria.diapositivas.html#6) | El catálogo en disco y los botones del CRUD |

El programa de los siete modos, sus bytes y sus 89 micro-operaciones son los
del [README](../../README.md#modos-de-direccionamiento).

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:15 | Diapositiva 1: portada | Hola, soy Leonardo Durán, del equipo «En mi compu sí le daba». En esta cápsula vemos cómo diseñamos el conjunto de instrucciones del procesador, cómo un mnemónico se convierte en código máquina y cómo se guardan los programas. | Mirar a cámara. La portada queda al menos 3 s. |
| 0:15–1:05 | Diapositiva 2: la ISA | Una ISA es el contrato entre el programador y el hardware: qué instrucciones existen y cómo se codifican. Nuestro procesador tiene cuatro registros, de AX a DX, y cada uno se codifica con dos bits. El opcode es un byte, y lo partimos en dos. El nibble alto dice la operación: 1 es MOV, 3 es ADD, 2 es LOAD o STORE, A son los saltos. El nibble bajo dice el modo: con qué registros o con qué tipo de operando. Así el decodificador mira cuatro bits para saber qué hacer. Algunas instrucciones ocupan un byte y otras dos: el segundo es un dato, una dirección o el destino de un salto. | → al empezar. Señalar la columna del nibble alto y las dos filas resaltadas. |
| 1:05–2:00 | Diapositiva 3: el código máquina | Veamos cómo se traduce un programa. MOV BX, 40h es 11 40: el 1 de arriba es MOV, el 1 de abajo es BX, y 40 es el dato. LOAD AX, BX entre corchetes es C0, un solo byte. Fijémonos en LOAD DX, 140h: el opcode es 27h. En binario, cero cero uno cero dice grupo dos; el siguiente bit, cero, dice LOAD; el siguiente, uno, es el bit A8 de la dirección; y uno uno es DX. El segundo byte, 40h, lleva los ocho bits bajos: juntos forman 140h, una dirección de nueve bits. El ensamblador hace esto en dos pasadas: primero calcula dónde cae cada etiqueta y después escribe los bytes. | → al empezar. Señalar `11 40`, `C0` y después las casillas de `27h` de izquierda a derecha. |
| 2:00–2:50 | Diapositiva 4: los modos | El modo de direccionamiento dice dónde está el operando. En el implícito, como HLT, no hay operando. En el inmediato, el dato viene en la instrucción. En el modo registro, los operandos son registros. En el directo, el dato está en memoria y la dirección viene en la instrucción. En el indirecto por BX, la dirección está en BX. Y además están el salto y el puerto. Cada modo cuesta distinto: el indirecto tarda 9 micro-operaciones y el directo 14, porque tiene que traer la dirección. | → al empezar. Bajar por la tabla; detenerse en la fila resaltada. |
| 2:50–3:40 | Diapositiva 5: `[BX]` | El indirecto por BX es lo que permite recorrer un arreglo. Este programa suma cinco números. BX empieza apuntando al primero, en 80h. En cada vuelta, LOAD DX, BX lee la celda a la que apunta, la suma, e INC BX pasa a la siguiente. Por dentro, en E1 el MAR recibe BX por un cable propio. Ocupa un solo byte, porque la dirección no viaja en la instrucción, y solo BX sirve de base. La misma instrucción lee cinco direcciones distintas, y la suma da 51. | → al empezar. Señalar `LOAD DX, [BX]`, `INC BX` y el recuadro final. |
| 3:40–4:30 | Diapositiva 6: el catálogo | Por último, los programas en disco. El catálogo vive en el disco del simulador, y cada programa dice su origen: example si es de fábrica, edited si se cambió y user si es nuestro. Con New y Save creamos, con Open leemos, con Save modificamos, con Delete borramos, y con Verify y Assemble and Run ensamblamos y ejecutamos. Save guarda también el libro, así que el programa sigue ahí al reabrirlo, y una copia oculta de fábrica permite restaurar los ejemplos. En la práctica haremos el ciclo completo en vivo. Gracias por ver. | → al empezar. Señalar la tabla del CRUD fila a fila. Mirar a cámara al final. |

## Antes de grabar

- [ ] El texto leído en voz alta cabe en 4:30 (cronometrar un ensayo).
- [ ] La cámara está arriba a la derecha, dentro del recuadro de la tecla **C**, y la tecla **C** volvió a ocultarlo.
- [ ] Las diapositivas están a pantalla completa (**F**) y en la 1.
- [ ] Las notificaciones del sistema están desactivadas (lista de la [guía](../GUIA-GRABACION.md#2-lista-corta-antes-de-cada-toma)).

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
