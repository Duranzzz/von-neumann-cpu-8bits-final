# Guion · Par 2 · Teoría

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `2` · `teoria` |
| Tarjeta | EF-41 ([#168](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/168)) |
| Expositor | Leonardo Durán Cuenca (`Duranzzz`) |
| Título en español | Buses, buffers tri-estado y la micro-palabra |
| Título en inglés | Buses, tri-state buffers and the control word |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | Las 6 diapositivas de [`teoria.diapositivas.html`](teoria.diapositivas.html), a pantalla completa |
| Cámara | Arriba a la derecha, dentro del recuadro que marca la tecla **C** |
| Preparado antes de grabar | Las diapositivas abiertas en la 1 (portada), con **F** para la pantalla completa |

## Objetivo

Quien mire el video distingue los tres buses y los dos niveles (interno y
externo), entiende qué es la alta impedancia, por qué hay un solo emisor por
bus en cada pulso y cómo la micro-palabra elige quién habla y quién escucha.

## Material

| Diapositiva | Enlace | Qué muestra |
|---|---|---|
| 1 | [`#1`](teoria.diapositivas.html#1) | Portada ES/EN |
| 2 | [`#2`](teoria.diapositivas.html#2) | Los tres buses, su sentido y los buses interno y externo |
| 3 | [`#3`](teoria.diapositivas.html#3) | El buffer tri-estado y su tabla de verdad, con la Z |
| 4 | [`#4`](teoria.diapositivas.html#4) | `E1 TMP1 ← AX` de `ADD AX, DX`: AX conduce, los demás en Z |
| 5 | [`#5`](teoria.diapositivas.html#5) | Las 32 señales con F1 encendido y la tabla de F1 a F5 |
| 6 | [`#6`](teoria.diapositivas.html#6) | La palabra vertical, dos ecuaciones de activación y el resumen |

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:15 | Diapositiva 1: portada | Hola, soy Leonardo Durán, del equipo «En mi compu sí le daba». En esta cápsula vemos cómo se comunican las partes de la computadora: los buses, los buffers tri-estado y la micro-palabra de control. | Mirar a cámara. La portada queda al menos 3 s. |
| 0:15–1:10 | Diapositiva 2: tres buses | Un bus es un conjunto de cables compartidos, y hay tres. El bus de direcciones sale de la CPU y dice a qué celda o a qué puerto se quiere llegar: en nuestro simulador lleva la dirección virtual de 9 bits hasta la MMU, que la traduce a una física de 8. El bus de datos va en los dos sentidos y lleva el byte: de la memoria al MDR al leer, y del MDR a la memoria al escribir. El bus de control lleva las órdenes: leer o escribir memoria, leer o escribir E/S, además del reloj y el reset. Y hay dos niveles: el bus interno une los registros y la ALU dentro de la CPU, y el externo une la CPU con la memoria, las cachés y la E/S. | → al empezar. Señalar cada fila de la tabla y después los dos paneles. |
| 1:10–1:55 | Diapositiva 3: tri-estado | Si muchos componentes comparten un mismo cable, ¿cómo evitamos que hablen todos a la vez? Con el buffer tri-estado. Tiene una entrada, una salida y una señal Enable. Con Enable en uno, copia la entrada: pone un cero o un uno en el bus. Con Enable en cero, su salida queda en alta impedancia, la Z: es como si el cable estuviera cortado. Ojo: Z no es un cero lógico, significa «no estoy conectado». Gracias a eso, AX, BX, el MDR y la ALU pueden colgar del mismo bus. | → al empezar. Señalar Enable en el dibujo y la fila resaltada de la tabla. |
| 1:55–2:45 | Diapositiva 4: un emisor | De ahí sale la regla de oro: en cada pulso, como mucho un emisor por bus. Miremos el primer paso de ADD AX, DX: TMP1 recibe AX. Solo AX tiene su Enable en uno y conduce su valor. DX, el MDR y la ALU quedan en Z. Del otro lado, TMP1 tiene su Load en uno y carga lo que hay en el bus. Varios Load a la vez sí valen; dos emisores no, porque habría contención eléctrica. El simulador lo comprueba en cada pulso: si dos emisores chocaran, marcaría X, se detendría y encendería la lámpara FAULT. | → al empezar. Señalar AX (05), las tres Z y TMP1. |
| 2:45–3:40 | Diapositiva 5: la micro-palabra | ¿Y quién decide qué Enable y qué Load se activan? La micro-palabra: un vector de 32 bits, una señal por bit, que la Unidad de Control emite en cada pulso de reloj. Aquí está F1, el primer paso de toda búsqueda: el MAR recibe el PC. Solo dos bits valen uno: En_PC, el PC habla, y Ld_MAR, el MAR escucha. En hexadecimal, A0000000. En F2 se activan MEM_R, la lectura de memoria, y Ld_MDR. En F3, En_MDR y Ld_IR. En F4 y F5, la ALU suma uno al PC y el resultado vuelve al PC. | → al empezar. Señalar los dos bits encendidos y bajar por la tabla. |
| 3:40–4:30 | Diapositiva 6: vertical y ecuaciones | La misma información cabe en 16 bits: la palabra vertical. Como en cada pulso hay como mucho un emisor y un destino, basta con guardar sus códigos, la operación de la ALU y las cuatro líneas; al decodificarla sale exactamente la horizontal. Y cada señal se puede escribir como una ecuación: MEM_R vale uno en F2, en D3, o en E2 si la instrucción es LOAD. Para cerrar: tres buses, un solo emisor por bus en cada pulso, y la micro-palabra decide quién habla y quién escucha. Gracias por ver. | → al empezar. Señalar la tabla vertical y la primera ecuación. Mirar a cámara al final. |

## Antes de grabar

- [ ] El texto leído en voz alta cabe en 4:30 (cronometrar un ensayo).
- [ ] La cámara está arriba a la derecha, dentro del recuadro de la tecla **C**, y la tecla **C** volvió a ocultarlo.
- [ ] Las diapositivas están a pantalla completa (**F**) y en la 1.
- [ ] Las notificaciones del sistema están desactivadas (lista de la [guía](../GUIA-GRABACION.md#2-lista-corta-antes-de-cada-toma)).

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
