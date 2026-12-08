# Guion · Par 1 · Teoría

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `1` · `teoria` |
| Tarjeta | EF-40 ([#167](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/167)) |
| Expositor | Luna Saleth Gallego Martínez (`Luugallego17`) |
| Título en español | La máquina de Von Neumann y el ciclo de instrucción |
| Título en inglés | The Von Neumann machine and the instruction cycle |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | Las 6 diapositivas de [`teoria.diapositivas.html`](teoria.diapositivas.html), a pantalla completa |
| Cámara | Arriba a la derecha, dentro del recuadro que marca la tecla **C** en las diapositivas |
| Preparado antes de grabar | Las diapositivas abiertas en el navegador, en la 1 (portada), con **F** para la pantalla completa |

## Objetivo

Quien mire el video entiende que el código y los datos comparten una sola
memoria, para qué sirve cada registro y cómo una instrucción recorre las
cuatro fases, pulso a pulso, con el ejemplo de `ADD AX, BX`.

## Material

| Diapositiva | Enlace | Qué muestra |
|---|---|---|
| 1 | [`#1`](teoria.diapositivas.html#1) | Portada ES/EN con el expositor |
| 2 | [`#2`](teoria.diapositivas.html#2) | El modelo: CPU, una memoria con código y datos, E/S y los tres buses |
| 3 | [`#3`](teoria.diapositivas.html#3) | Los registros y los cuatro flags |
| 4 | [`#4`](teoria.diapositivas.html#4) | Las cuatro fases con sus micro-operaciones |
| 5 | [`#5`](teoria.diapositivas.html#5) | `ADD AX, BX` en diez pulsos, con a = 5 y b = 3 |
| 6 | [`#6`](teoria.diapositivas.html#6) | La vista CPU del simulador ([`vista-cpu.png`](../../docs/img/vista-cpu.png)) y el resumen |

## Guion

Se avanza con **→**. El texto está pensado para leerse a ritmo de clase,
unas 130 palabras por minuto.

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:15 | Diapositiva 1: portada | Hola, soy Luna Gallego, del equipo «En mi compu sí le daba». En esta cápsula vemos la máquina de Von Neumann: sus registros y el ciclo con el que la CPU ejecuta cada instrucción. | Mirar a cámara. La portada queda al menos 3 s. |
| 0:15–1:05 | Diapositiva 2: el modelo | Casi todas las computadoras siguen el modelo que describió John von Neumann en 1945. Hay una CPU, una sola memoria y la entrada y salida, unidas por buses. La idea clave es que el programa y los datos viven en la misma memoria: a la izquierda están los bytes del código, y a la derecha los datos a, b y c. La CPU llega a esa memoria por un solo camino. El bus de direcciones dice qué celda, el bus de datos lleva el byte y el bus de control dice si se lee o se escribe. Por eso cada ciclo de memoria trae una instrucción o un dato, nunca los dos a la vez. Es el famoso cuello de botella de Von Neumann. | → al empezar. Señalar con el puntero «Código», «Datos» y cada bus al nombrarlo. |
| 1:05–2:00 | Diapositiva 3: registros | Dentro de la CPU, los registros guardan lo que se está usando. Nuestro simulador tiene cuatro de propósito general, de 8 bits. AX es el acumulador; BX, el registro base, que sirve de puntero; CX cuenta los bucles, y DX lleva datos y la entrada y salida. Después vienen los de control. El PC guarda la dirección de la próxima instrucción y el IR, la instrucción que se ejecuta. El MAR pone la dirección en el bus y el MDR guarda el dato que entra o sale. Por último, los flags: ZF se activa si el resultado es cero, CF si hay acarreo, SF si es negativo y OF si se desborda con signo. | → al empezar. Recorrer la tabla de arriba abajo con el puntero. |
| 2:00–2:50 | Diapositiva 4: las cuatro fases | Cada instrucción recorre cuatro fases. En FETCH, la búsqueda, el MAR recibe el PC, la memoria entrega el byte al MDR, el byte pasa al IR y el PC avanza uno usando la propia ALU. En DECODE, el decodificador lee el opcode y, si la instrucción ocupa dos bytes, trae también el operando. En EXECUTE, la ALU calcula, se lee la memoria o se decide un salto. Y en STORE, el resultado vuelve a un registro o a la memoria. Cada paso dura un pulso de reloj y se llama micro-operación. | → al empezar. Señalar los cuatro paneles en orden. |
| 2:50–3:50 | Diapositiva 5: `ADD AX, BX` | Veámoslo con una suma real: ADD AX, BX, con a igual a 5 en AX y b igual a 3 en BX. En F1 el MAR toma la dirección 004h, donde está la suma. En F2 la memoria devuelve el opcode, 34h. En F3 ese byte pasa al IR, y en F4 y F5 el PC avanza a 05h. En D1 el decodificador reconoce ADD AX, BX: ocupa un byte, así que no hay operando que traer. En E1 y E2 los dos valores pasan a la ALU, por TMP1 y TMP2. En E3 la ALU suma: 5 más 3 da 8, y como no es cero ni hay acarreo, los flags quedan en cero. Y en S1, el write-back, AX recibe 8. Son diez pulsos. | → al empezar. Bajar fila a fila con el puntero; detenerse en la fila S1, resaltada. |
| 3:50–4:20 | Diapositiva 6: la vista CPU | En el simulador todo esto se ve en la vista CPU: la fase se enciende arriba, el microprograma marca cada pulso, los registros que cambian parpadean y el log guarda cada paso. Para cerrar, tres ideas: una sola memoria para código y datos, un pulso por micro-operación y cuatro fases que se repiten. En la práctica seguimos esta misma suma, pulso a pulso. | → al empezar. Señalar las cuatro zonas de la captura al nombrarlas. |
| 4:20–4:30 | Diapositiva 6 | Gracias por ver. | Mirar a cámara y cortar. |

## Antes de grabar

- [ ] El texto leído en voz alta cabe en 4:30 (cronometrar un ensayo).
- [ ] La cámara está arriba a la derecha, dentro del recuadro de la tecla **C**, y la tecla **C** volvió a ocultarlo.
- [ ] Las diapositivas están a pantalla completa (**F**) y en la 1.
- [ ] Las notificaciones del sistema están desactivadas (lista de la [guía](../GUIA-GRABACION.md#2-lista-corta-antes-de-cada-toma)).

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
