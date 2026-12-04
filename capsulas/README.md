# Cápsulas con subtítulos ES/EN

Esta carpeta reúne las 16 cápsulas del Examen Final (§4 del enunciado): 8
pares de teoría y práctica. Cada par tiene su carpeta `par-N/` con una ficha,
`capsula.json`, que la galería del portal (EF-37) lee para mostrar cada
video. Los videos no entran en el repositorio: la ficha guarda su enlace.

Las cápsulas se cargan **por tandas**. Una entrada pasa de `reserva` a
`lista` en cuanto su video y sus dos pistas están terminados, sin esperar a
las demás. La teoría y la práctica de un par pueden entrar en PR distintos.

## 1. Lo que pide el enunciado

Son condiciones de entrega del §4. El comprobador revisa las que se pueden
medir:

| Condición | Cómo se cumple | Lo revisa |
|---|---|---|
| Cada video dura **5:00 como máximo** | `duracion_s` ≤ 300 | El comprobador |
| El **expositor se ve** en una esquina | Se graba así (ver la plantilla) | El revisor, al ver el video |
| **Título en español y en inglés** | `titulo.es` y `titulo.en`, y el título en pantalla | El comprobador y el revisor |
| **Subtítulos en español y en inglés** | `<entrada>.es.vtt` y `<entrada>.en.vtt`, sincronizados | El comprobador y el revisor, en el reproductor |

## 2. Qué hay en cada par

```text
capsulas/
  README.md               esta guía
  PLANTILLA-GUION.md      plantilla de guion
  GUIA-GRABACION.md       cómo grabar las 16, por persona
  portadas.html           portadas ES/EN de las 16 cápsulas
  diapositivas.css        estilo de las diapositivas y las portadas
  diapositivas.js         navegación y títulos ES/EN de las 16
  par-N/
    capsula.json          la ficha del par
    teoria.guion.md       guion de la teoría (de la plantilla)
    teoria.diapositivas.html   diapositivas de la teoría, sin conexión
    practica.guion.md     guion de la práctica
    teoria.es.vtt         subtítulos de la teoría en español
    teoria.en.vtt         y en inglés
    practica.es.vtt       subtítulos de la práctica en español
    practica.en.vtt       y en inglés
```

Las fichas empiezan con las dos entradas en `reserva`, así que la galería se
puede probar antes de que exista ningún video. Los 16 guiones, las
diapositivas de las teorías y la [guía de grabación](GUIA-GRABACION.md) son
de EF-63. Las pistas las añade la tarjeta de cada par, sobre el corte final.

| Par | Tema | Teoría | Práctica | Expositor previsto (D-19) |
|---|---|---|---|---|
| 1 | Von Neumann, registros y ciclo de instrucción | EF-40 | EF-40 | Luna |
| 2 | Buses, buffers tri-estado y palabra de control | EF-41 | EF-41 | Leonardo |
| 3 | Cachés L1I, L1D y L2 | EF-42 | EF-42 | Belén |
| 4 | Memoria virtual y fallos de página | EF-43 | EF-43 | Luna |
| 5 | Teclado y LCD mapeados en memoria | EF-44 | EF-44 | Belén |
| 6 | La ISA y el editor CRUD | EF-45 | EF-45 | Leonardo |
| 7 | Kanban y Gitflow · GitHub Projects y Git | EF-46 | EF-47 | Luna (teoría) y Leonardo (práctica) |
| 8 | Computación cuántica y Qiskit | EF-48 | EF-48 | Belén |

El reparto de expositores es el de la sección 14.2 del backlog y sigue
pendiente de D-19. Si cambia, basta con editar `expositor` en la ficha.

## 3. La ficha

Una entrada en `reserva`, tal como queda en este PR:

```json
"teoria": {
  "tarjeta": "EF-40",
  "estado": "reserva",
  "expositor": "Luna Gallego",
  "titulo": { "es": null, "en": null },
  "duracion_s": null,
  "video": null,
  "subtitulos": { "es": "teoria.es.vtt", "en": "teoria.en.vtt" }
}
```

La misma entrada en `lista`, con valores de ejemplo:

```json
"teoria": {
  "tarjeta": "EF-40",
  "estado": "lista",
  "expositor": "Luna Gallego",
  "titulo": {
    "es": "El ciclo de instrucción de Von Neumann",
    "en": "The Von Neumann instruction cycle"
  },
  "duracion_s": 287,
  "video": "https://www.youtube.com/watch?v=XXXXXXXXXXX",
  "subtitulos": { "es": "teoria.es.vtt", "en": "teoria.en.vtt" }
}
```

| Campo | En `reserva` | En `lista` |
|---|---|---|
| `par`, `tema.es`, `tema.en` | Obligatorios. `par` es el N de la carpeta | Igual |
| `tarjeta` | `EF-nn`, la tarjeta del video | Igual |
| `expositor` | El nombre de quien expone | Igual |
| `estado` | `reserva` | `lista` |
| `titulo.es`, `titulo.en` | Texto o `null` | Texto, en los dos idiomas |
| `duracion_s` | Número o `null` | Segundos del corte final, de 1 a 300 |
| `video` | Texto o `null` | Enlace `https://` al video publicado (D-4) |
| `subtitulos.es`, `subtitulos.en` | Siempre `<entrada>.es.vtt` y `<entrada>.en.vtt` | Igual, y los archivos existen |

Dónde se alojan los videos lo decide D-4. Mientras tanto, el comprobador
acepta cualquier enlace `https://`. La recomendación es YouTube, público o
no listado, con las dos pistas también subidas allí.

## 4. Flujo de una cápsula

1. **Guion.** Copia [`PLANTILLA-GUION.md`](PLANTILLA-GUION.md) como
   `par-N/teoria.guion.md` o `par-N/practica.guion.md` y llénala. Fija los
   dos títulos y apunta a 4:30, para tener margen bajo los 5:00.
2. **Grabación.** Graba en esta PC, con el expositor en una esquina y el
   título ES/EN en pantalla al empezar. Las prácticas se graban en vivo
   sobre el libro o el script, sin cortes que oculten un error.
3. **Corte final.** Edita el video y deja la versión definitiva. Los
   subtítulos empiezan **aquí**: cualquier cambio posterior del video obliga
   a rehacer los tiempos.
4. **Pista ES.** Transcribe el corte final en `par-N/<entrada>.es.vtt`, con
   cues de 1 o 2 líneas cortas, de 2 a 7 segundos cada uno.
5. **Pista EN.** Traduce cue a cue en `par-N/<entrada>.en.vtt`. Mantén los
   mismos cues, en el mismo orden y con los mismos tiempos.
6. **Sincronía.** Reproduce el video con cada pista y ajusta los tiempos.
   Los dos archivos deben quedar a 0,5 s como mucho el uno del otro, cue a
   cue.
7. **Publicación.** Sube el video (D-4) y las dos pistas. Comprueba en el
   reproductor que cada pista se ve y se lee bien de principio a fin.
8. **Ficha.** Llena la entrada (títulos, `duracion_s` del corte final y
   `video`) y pásala a `lista`.
9. **Comprobador.** Ejecútalo (apartado 6). Si pasa, abre el PR. En el PR,
   el revisor ve el video entero con cada pista y deja sus comentarios con
   el minuto y el segundo de cada observación.

### De `reserva` a `lista`, paso a paso

- [ ] El video está en su corte final y dura 5:00 o menos.
- [ ] Se ve al expositor en una esquina durante todo el video.
- [ ] El título está en pantalla en español y en inglés.
- [ ] `<entrada>.es.vtt` está transcrito del corte final.
- [ ] `<entrada>.en.vtt` tiene los mismos cues traducidos.
- [ ] Las dos pistas se comprobaron en el reproductor, enteras.
- [ ] El video está publicado y su enlace funciona sin iniciar sesión.
- [ ] En la ficha están `titulo.es`, `titulo.en`, `duracion_s` y `video`, y
      `estado` vale `lista`.
- [ ] `Comprobar-Capsulas.ps1` pasa.

## 5. Formato de las pistas (WebVTT)

```text
WEBVTT

1
00:00:00.500 --> 00:00:04.000
Hola, soy Luna Gallego.
Hoy vemos el ciclo de instrucción.

2
00:00:04.200 --> 00:00:08.600
Empieza con FETCH: el PC pone la dirección en el bus.
```

- **Cabecera:** el archivo empieza con `WEBVTT` y se guarda en UTF-8.
- **Tiempos:** `hh:mm:ss.mmm` (o `mm:ss.mmm`), con un punto antes de los
  milisegundos.
- **Orden:** cada cue tiene texto, empieza después de que acabe el
  anterior y termina antes del final del video.
- **Número de cue:** el de la línea de arriba de los tiempos es opcional,
  pero ayuda a emparejar las dos pistas.
- **Cobertura:** suma la duración de los cues que aparecen en pantalla.
  Deben cubrir al menos el 85 % del video. Los huecos entre cues no cuentan.

## 6. El comprobador

```text
powershell -File build\Comprobar-Capsulas.ps1               # Windows
pwsh ./build/Comprobar-Capsulas.ps1                         # Linux, como en CI
powershell -File build\Comprobar-Capsulas.ps1 -Autoprueba   # muestra y casos rotos
```

**Las 8 fichas.** Revisa las carpetas `par-1` a `par-8`, que el número de
cada ficha sea el de su carpeta, el tema en los dos idiomas y, en cada
entrada, la tarjeta, el expositor, el estado y las rutas de las pistas.

**Las entradas en `lista`.** Además, comprueba lo siguiente:
- los dos títulos;
- el enlace `https://`;
- que la duración sea de 1 a 300 s;
- que las dos pistas existan y sean WebVTT válido;
- que tengan los mismos cues, a 0,5 s como mucho;
- que cubran al menos el 85 % del video por tiempo en pantalla.

Sale con código 1 si algo falla.

**Autoprueba.** `-Autoprueba` crea en una carpeta temporal una ficha de
muestra completa, que debe pasar, y once casos rotos, que deben fallar:
- un video de más de 300 s;
- sin la pista EN;
- un cue desincronizado;
- sin el título EN o sin el título ES;
- cobertura menor del 85 %, incluido un hueco largo entre el primer y el último cue;
- distinto número de cues;
- una pista sin la cabecera WEBVTT;
- un enlace sin https;
- un estado desconocido.

La autoprueba no toca esta carpeta.

El workflow [`capsulas.yml`](../.github/workflows/capsulas.yml) ejecuta las
dos comprobaciones en cada PR que toca `capsulas/`.
