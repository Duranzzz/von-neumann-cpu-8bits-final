# Guion · Par 3 · Teoría

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `3` · `teoria` |
| Tarjeta | EF-42 ([#169](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/169)) |
| Expositor | Belén Mejía Medina (`belenmejia07`) |
| Título en español | Cachés L1I, L1D y L2: por qué la localidad acelera |
| Título en inglés | L1I, L1D and L2 caches: why locality pays off |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | Las 6 diapositivas de [`teoria.diapositivas.html`](teoria.diapositivas.html), a pantalla completa |
| Cámara | Arriba a la derecha, dentro del recuadro que marca la tecla **C** |
| Preparado antes de grabar | Las diapositivas abiertas en la 1 (portada), con **F** para la pantalla completa |

## Objetivo

Quien mire el video entiende la localidad temporal y espacial, cómo están
organizadas L1I, L1D y L2 en el simulador, cómo se decide un acierto con la
etiqueta, y qué pasa en una lectura y en una escritura.

## Material

| Diapositiva | Enlace | Qué muestra |
|---|---|---|
| 1 | [`#1`](teoria.diapositivas.html#1) | Portada ES/EN |
| 2 | [`#2`](teoria.diapositivas.html#2) | La pirámide de memoria y los dos tipos de localidad |
| 3 | [`#3`](teoria.diapositivas.html#3) | L1I, L1D y L2 del simulador |
| 4 | [`#4`](teoria.diapositivas.html#4) | `21h` partida en etiqueta y desplazamiento; acierto, fallo y tasa |
| 5 | [`#5`](teoria.diapositivas.html#5) | Los tres casos de lectura y la escritura write-through |
| 6 | [`#6`](teoria.diapositivas.html#6) | Los primeros accesos del programa 6 y los totales |

Los valores de la diapositiva 6 son los de la traza del programa 6 en el
[README](../../README.md#programa-6--recorridos-de-la-caché-l1l2ram-114), que
la sección 43 de `Verificar.ps1` comprueba acceso por acceso.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:15 | Diapositiva 1: portada | Hola, soy Belén Mejía, del equipo «En mi compu sí le daba». En esta cápsula vemos las cachés del simulador, L1I, L1D y L2, y por qué hacen más rápida a la CPU. | Mirar a cámara. La portada queda al menos 3 s. |
| 0:15–1:05 | Diapositiva 2: la pirámide | La memoria se organiza como una pirámide. Arriba, los registros: rapidísimos, pero muy pocos. Abajo, la RAM y el disco: grandes, pero lentos. La caché es una memoria pequeña y rápida en el medio, que guarda una copia de lo que se está usando. Funciona porque los programas tienen localidad. Localidad temporal: lo que se usó se vuelve a usar pronto, como el código de un bucle en cada vuelta. Y localidad espacial: lo que está al lado se usa enseguida. Por eso la caché no trae un byte, sino una línea entera de ocho bytes. | → al empezar. Recorrer la pirámide de arriba abajo y después los dos paneles. |
| 1:05–1:50 | Diapositiva 3: la jerarquía | Nuestro simulador tiene tres cachés. L1I guarda una línea de instrucciones y solo atiende las búsquedas. L1D guarda una línea de datos: las lecturas de LOAD y las escrituras de STORE. Las dos son de ocho bytes. Detrás está L2, de treinta y dos: cuatro líneas, común a las dos L1, totalmente asociativa y con reemplazo LRU, es decir, sale la línea usada hace más tiempo. Las cachés trabajan con la dirección física, después de la MMU, y son inclusivas: lo que está en L1 está también en L2. La entrada y salida no se cachea. | → al empezar. Señalar los tres paneles y las tres viñetas. |
| 1:50–2:35 | Diapositiva 4: etiqueta | ¿Cómo sabe la caché si tiene un dato? Divide la dirección física en dos. Los tres bits bajos son el desplazamiento dentro de la línea; los cinco altos, la etiqueta. Por ejemplo, 21h en binario da etiqueta cuatro y desplazamiento uno: está en la línea 20h, en la posición uno. Hay acierto si la línea es válida y su etiqueta coincide; si no, es un fallo. La tasa de aciertos es los aciertos sobre el total de accesos. | → al empezar. Señalar las casillas azules, las ámbar y la fórmula. |
| 2:35–3:25 | Diapositiva 5: leer y escribir | Al leer hay tres casos. Si L1 acierta, el dato sale de L1. Si L1 falla pero L2 acierta, la línea baja de L2 a L1, y la RAM ni se toca. Si fallan las dos, se traen ocho bytes de la RAM a L2 y de L2 a L1; si L2 estaba llena, sale la línea menos usada, y por inclusión sale también de L1. Al escribir usamos write-through: cada STORE escribe en la RAM, y en las cachés solo si ya tienen la línea. Si no la tienen, no se carga: eso es «sin write-allocate». Así nunca hay líneas sucias. | → al empezar. Señalar los tres pasos y después el panel de escritura. |
| 3:25–4:30 | Diapositiva 6: la traza | Veamos el comienzo del programa 6, que usaremos en la práctica. La primera búsqueda falla en L1I y en L2: la caché arranca vacía. Leer A también falla, y se trae su línea. Pero leer B acierta en L1D, porque B está justo al lado de A: localidad espacial. Escribir en B acierta en L1D y en L2, y además escribe en la RAM. Y en la segunda vuelta, A ya no está en L1D, pero L2 la tiene: localidad temporal, sin ir a la RAM. Al terminar, L1I acierta casi el 84 % de las veces. Para cerrar: la caché funciona por localidad, se organiza en líneas, y al leer busca primero en L1, después en L2 y por último en la RAM. Gracias por ver. | → al empezar. Bajar fila a fila; detenerse en la fila resaltada y en el recuadro final. Mirar a cámara al final. |

## Antes de grabar

- [ ] El texto leído en voz alta cabe en 4:30 (cronometrar un ensayo).
- [ ] La cámara está arriba a la derecha, dentro del recuadro de la tecla **C**, y la tecla **C** volvió a ocultarlo.
- [ ] Las diapositivas están a pantalla completa (**F**) y en la 1.
- [ ] Las notificaciones del sistema están desactivadas (lista de la [guía](../GUIA-GRABACION.md#2-lista-corta-antes-de-cada-toma)).

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
