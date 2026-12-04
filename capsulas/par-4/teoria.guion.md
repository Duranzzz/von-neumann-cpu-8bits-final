# Guion · Par 4 · Teoría

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `4` · `teoria` |
| Tarjeta | EF-43 ([#170](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/170)) |
| Expositor | Luna Saleth Gallego Martínez (`Luugallego17`) |
| Título en español | Memoria virtual: páginas, marcos y reemplazo |
| Título en inglés | Virtual memory: pages, frames and replacement |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | Las 6 diapositivas de [`teoria.diapositivas.html`](teoria.diapositivas.html), a pantalla completa |
| Cámara | Arriba a la derecha, dentro del recuadro que marca la tecla **C** |
| Preparado antes de grabar | Las diapositivas abiertas en la 1 (portada), con **F** para la pantalla completa |

## Objetivo

Quien mire el video entiende que 16 páginas virtuales comparten 7 marcos
de la RAM, cómo se traduce una dirección, qué guarda la tabla de marcos,
los cinco pasos de un fallo de página y en qué se diferencian FIFO, LRU y
Reloj.

## Material

| Diapositiva | Enlace | Qué muestra |
|---|---|---|
| 1 | [`#1`](teoria.diapositivas.html#1) | Portada ES/EN |
| 2 | [`#2`](teoria.diapositivas.html#2) | 16 páginas en el swap frente a 8 marcos de la RAM, con el marco 7 de E/S |
| 3 | [`#3`](teoria.diapositivas.html#3) | `081h` = página 4, desplazamiento 1; `PA = PFN × 32 + offset` |
| 4 | [`#4`](teoria.diapositivas.html#4) | Las columnas de la tabla de marcos y la captura [`clock-politica.png`](../../docs/img/clock-politica.png) |
| 5 | [`#5`](teoria.diapositivas.html#5) | Los cinco pasos de un fallo de página |
| 6 | [`#6`](teoria.diapositivas.html#6) | FIFO, LRU y Reloj con los resultados del programa 3 |

Los números de la diapositiva 6 son los del
[manual](../../docs/MANUAL.md#8-memoria-virtual-mmu-tabla-de-marcos-y-política),
que la sección 30 de `Verificar.ps1` comprueba.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:15 | Diapositiva 1: portada | Hola, soy Luna Gallego, del equipo «En mi compu sí le daba». En esta cápsula vemos la memoria virtual: cómo un programa usa más memoria de la que hay en la RAM, y qué pasa cuando falta una página. | Mirar a cámara. La portada queda al menos 3 s. |
| 0:15–1:05 | Diapositiva 2: dos memorias | El programa ve una memoria virtual de 512 bytes, de 000h a 1FFh, dividida en dieciséis páginas de 32 bytes. Pero la RAM real tiene la mitad: 256 bytes, en ocho marcos de 32. Y uno de ellos, el marco 7, está reservado para el teclado y el LCD. Quedan siete marcos para dieciséis páginas. Las páginas viven en el disco, en el área de swap, y solo las que se están usando ocupan un marco. Aquí, por ejemplo, las páginas 0, 1, 2, 4 y 10 están en la RAM, y el resto espera en el disco. | → al empezar. Señalar la fila de páginas, la de marcos, el marco 7 y dos flechas. |
| 1:05–1:55 | Diapositiva 3: traducción | Cada dirección virtual tiene nueve bits. Los cuatro altos son el número de página, el VPN, y los cinco bajos, el desplazamiento dentro de la página. Por ejemplo, 081h es la página 4, desplazamiento 1. La MMU busca en qué marco está esa página y calcula la dirección física: marco por 32, más el desplazamiento. Si la página 4 está en el marco 1, la física es 21h. El desplazamiento nunca cambia: solo se cambia la página por el marco. Y todos los accesos pasan por la MMU: búsquedas, operandos, lecturas y escrituras. | → al empezar. Señalar las casillas azules, las ámbar y la fórmula. |
| 1:55–2:45 | Diapositiva 4: la tabla | La MMU usa la tabla de marcos, con una fila por página. P dice si la página está presente. PFN, en qué marco. D, el bit dirty, se pone en uno cuando un STORE la modifica. R, el bit de referencia, dice si se usó hace poco. Y las dos últimas columnas guardan el orden en que entró y su último uso, que necesitan las políticas de reemplazo. En el simulador esta tabla está junto al disco, y al hacer clic en una fila se resalta esa página en el swap y en la RAM. | → al empezar. Recorrer la tabla y señalar la tabla real en la captura. |
| 2:45–3:35 | Diapositiva 5: el fallo | Cuando la página no está, ocurre un fallo de página, en cinco pasos. Uno: la MMU ve P igual a cero; el reloj se detiene y la alerta se pinta en rojo. Dos: se elige un marco, el libre más bajo, o una víctima si no queda ninguno. Tres: si la víctima tiene D en uno, sus 32 bytes vuelven al disco: eso es el write-back. Cuatro: la página nueva se copia del swap al marco. Y cinco: la tabla se actualiza, las cachés olvidan las líneas de ese marco y la instrucción continúa donde estaba. | → al empezar. Señalar cada paso al nombrarlo. |
| 3:35–4:30 | Diapositiva 6: las políticas | ¿Qué víctima se elige? Depende de la política. FIFO saca la que entró primero. LRU, la que se usó hace más tiempo. Y Reloj recorre los marcos con una manecilla: si la página tiene R en uno, le da una segunda oportunidad; sale la primera con R en cero. Con el programa 3, FIFO hace 17 fallos, LRU 15 y Reloj 16. FIFO pierde porque echa la página del código, que se usa en cada búsqueda. En la práctica provocaremos esos fallos en vivo. Gracias por ver. | → al empezar. Señalar los tres paneles y la tabla. Mirar a cámara al final. |

## Antes de grabar

- [ ] El texto leído en voz alta cabe en 4:30 (cronometrar un ensayo).
- [ ] La cámara está arriba a la derecha, dentro del recuadro de la tecla **C**, y la tecla **C** volvió a ocultarlo.
- [ ] Las diapositivas están a pantalla completa (**F**) y en la 1.
- [ ] Las notificaciones del sistema están desactivadas (lista de la [guía](../GUIA-GRABACION.md#2-lista-corta-antes-de-cada-toma)).

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
