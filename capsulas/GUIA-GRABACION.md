# Guía de grabación de las cápsulas

Esta guía reúne lo necesario para grabar las 16 cápsulas del Final (§4 del
enunciado): cómo preparar la PC, una lista corta para cada toma, dónde va la
cámara y, por persona, qué grabar, en qué orden y con qué guion. Las reglas
de entrega, la ficha y los subtítulos están en la
[guía de las cápsulas](README.md).

Cada guion tiene su tabla de **tiempo, qué se ve, texto literal y acción**,
apunta a **4:30** y deja **5:00** como máximo para el corte final. Las
teorías tienen sus diapositivas, y las prácticas, su receta paso a paso con
los valores que hay que señalar.

## 1. Preparar la PC

Todo se graba en la PC del equipo (HP 250 G10, Windows 11, pantalla de
1366 × 768).

**El libro de las prácticas 1 a 6.** Las prácticas usan funciones del Final:
el CRUD completo, `[BX]`, la política Reloj, la lámpara FAULT y el panel
*Cache path*.
1. Usa el libro de la **v3.0.0** cuando esté publicada, con el
   [enlace directo](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/releases/latest/download/SimuladorCPU8bits.xlsm).
   El libro de v2.3.0 no tiene todo lo que muestran los guiones.
2. Mientras tanto, genera una vista previa desde `develop`, como en la
   [regla de integración del libro](../README.md#regla-de-integración-del-libro):

   ```powershell
   powershell -ExecutionPolicy Bypass -File build\Generar-Simulador.ps1 -Salida "$env:USERPROFILE\Desktop\grabacion\SimuladorCPU8bits.xlsm"
   ```
3. Graba siempre sobre una **copia de grabación**, en una carpeta fuera del
   repositorio (por ejemplo `Escritorio\grabacion\`). **Save** del catálogo
   guarda el libro, y la copia oficial no debe cambiar. Si el archivo viene de
   internet, desbloquéalo antes (manual, apartado 1).
4. Abre **un solo Excel**, maximizado, y habilita el contenido. Cada guion dice
   cómo dejar *Animar datos* y *Velocidad*. Para las vistas: **Ctrl + Inicio**
   lleva a los mandos y a los botones de vista desde cualquier lugar de la
   hoja.
5. Elige los programas en el desplegable **Program:** y pulsa su **Load**: la
   lista del catálogo se desplaza y una fila puede no estar a la vista.
6. **Tiempos.** Las recetas se ensayaron en esta PC con el libro de `develop`,
   a velocidad 10/10, y cada guion da el tiempo de sus pasos. Con *Animar
   datos*, un STEP tarda de 0,2 a 2 s y una instrucción entera, de 7 a 20 s; la
   primera instrucción tras Load, que trae páginas del disco, unos 40 s, y un
   fallo de página con reemplazo, unos 30 s. Por eso algunas recetas
   desmarcan *Animar datos* en los pasos que no son el tema del video.
   Se midieron con Excel en segundo plano: con la ventana a la vista y el
   grabador en marcha pueden alargarse un poco, así que conviene un ensayo
   cronometrado antes de cada práctica.

**Las diapositivas y las portadas** se abren en el navegador, sin conexión,
desde la copia del repositorio. Después del merge también están en el portal,
bajo `capsulas/`.
- [`portadas.html`](portadas.html) tiene la portada ES/EN de las 16
  cápsulas. Cada práctica empieza con la suya: `portadas.html#p3-practica`.
- `par-N/teoria.diapositivas.html` son las diapositivas de cada teoría. La
  primera ya es la portada.
- Teclas: **F** pantalla completa, **→** y **←** para avanzar, y **C** muestra
  u oculta el recuadro de la cámara, arriba a la derecha.

**El grabador.** Cualquiera que grabe la pantalla, la cámara y el micrófono a
la vez (por ejemplo, OBS Studio, o Clipchamp, que trae Windows 11). Conviene
que la cámara quede en una **pista o escena aparte**, para poder moverla de
esquina en el corte (la práctica del par 2 lo necesita). Graba a la
resolución de la pantalla y a 30 fps.

## 2. Lista corta antes de cada toma

**Captura**
- [ ] Notificaciones apagadas (Windows: **No molestar**) y las demás
      aplicaciones cerradas.
- [ ] El grabador toma la pantalla completa, y en la vista previa se lee lo
      que el guion manda señalar.
- [ ] El puntero se ve bien; si el grabador lo permite, resaltado.
- [ ] El libro o el script está en el estado de partida del guion
      («Antes de grabar»).

**Audio**
- [ ] Prueba de 10 s con el micrófono: la voz se oye clara, sin saturar
      (picos cerca de −12 dB) y sin eco.
- [ ] Habitación en silencio y el micrófono siempre a la misma distancia.

**Cámara**
- [ ] En la esquina que indica la [tabla de la cámara](#3-la-cámara-según-lo-que-se-ve),
      con un ancho de alrededor del 20 % de la pantalla.
- [ ] La cara iluminada de frente, sin una ventana detrás.
- [ ] No tapa ningún control ni ningún valor que el guion mande señalar.

**Tiempo**
- [ ] Un ensayo cronometrado: el guion cabe en 4:30.
- [ ] La portada ES/EN queda en pantalla al menos 3 s al empezar.

## 3. La cámara según lo que se ve

| Lo que se ve | Esquina de la cámara | Por qué |
|---|---|---|
| Diapositivas y portadas | Arriba a la derecha, en el recuadro de la tecla **C** | Las diapositivas dejan libre ese recuadro (420 × 236 del lienzo) |
| Vista **CPU** | Abajo a la izquierda, sobre la leyenda de los tri-estado | Abajo a la derecha están RD, WR, IOR, IOW, CLK y RST; arriba, las fases y el log |
| Vista **Demo** | Abajo a la derecha, sobre las líneas más viejas del log | Abajo a la izquierda está la micro-palabra |
| Vista **Disco** (par 1 y par 4) | Abajo a la izquierda, sobre la parte baja del editor | El swap, la tabla de marcos y *Policy* quedan libres |
| Vista **Disco** (par 6) | Abajo a la derecha, sobre la parte baja de la MMU | El editor, el catálogo y la fila de resultado quedan libres |
| Vista **E/S** | Abajo a la izquierda, a la izquierda de **Caps** y **Shift** | Arriba están IOR e IOW, y a la derecha, la consola |
| Cachés y consola (par 3) | Arriba a la derecha, sobre la parte alta de la consola | Las órdenes y sus respuestas salen abajo |
| Navegador y terminal (pares 7 y 8) | Abajo a la derecha | La salida de la terminal y la barra lateral de los PR quedan a la vista |

Si una práctica cambia de vista y la esquina deja de servir, se mueve la
cámara en ese momento: con una escena del grabador o en la edición. El
guion lo indica.

## 4. Por persona

El orden recomendado agrupa la teoría y la práctica de cada par. Así la
práctica retoma lo que dijo la teoría, y la PC se prepara una vez por par.

### Luna Saleth Gallego Martínez · `Luugallego17`

| # | Cápsula | Guion | Qué abrir | Preparado fuera de cámara | Qué tiene que verse al final |
|---:|---|---|---|---|---|
| 1 | Par 1 · Teoría | [`par-1/teoria.guion.md`](par-1/teoria.guion.md) | [`par-1/teoria.diapositivas.html`](par-1/teoria.diapositivas.html) | Diapositivas en la 1, pantalla completa | La suma `ADD AX, BX` en diez pulsos (diapositiva 5) |
| 2 | Par 1 · Práctica | [`par-1/practica.guion.md`](par-1/practica.guion.md) | [`portadas.html#p1-practica`](portadas.html#p1-practica) y la copia del libro | Animar datos **desmarcado** (se marca en el video), Velocidad 10/10, vista Disco | `AX = 08h (8)` en el T 38 y el reloj en `T 59` al llegar a `HLT` |
| 3 | Par 4 · Teoría | [`par-4/teoria.guion.md`](par-4/teoria.guion.md) | [`par-4/teoria.diapositivas.html`](par-4/teoria.diapositivas.html) | Diapositivas en la 1, pantalla completa | FIFO 17, LRU 15 y Reloj 16 fallos con el programa 3 |
| 4 | Par 4 · Práctica | [`par-4/practica.guion.md`](par-4/practica.guion.md) | [`portadas.html#p4-practica`](portadas.html#p4-practica) y la copia del libro | Animar datos marcado (se desmarca y se marca en el video), Velocidad 10/10, vista Disco | El write-back de la página 4 (`080h` = `22` en el swap) y 17 fallos, 10 expulsiones y 1 write-back con FIFO |
| 5 | Par 7 · Teoría | [`par-7/teoria.guion.md`](par-7/teoria.guion.md) | [`par-7/teoria.diapositivas.html`](par-7/teoria.diapositivas.html) | Diapositivas en la 1, pantalla completa | El recorrido real de EF-36 hasta Done (diapositiva 6) |

### Leonardo Durán Cuenca · `Duranzzz`

| # | Cápsula | Guion | Qué abrir | Preparado fuera de cámara | Qué tiene que verse al final |
|---:|---|---|---|---|---|
| 1 | Par 2 · Teoría | [`par-2/teoria.guion.md`](par-2/teoria.guion.md) | [`par-2/teoria.diapositivas.html`](par-2/teoria.diapositivas.html) | Diapositivas en la 1, pantalla completa | Las 32 señales con F1 encendido y la tabla de F1 a F5 |
| 2 | Par 2 · Práctica | [`par-2/practica.guion.md`](par-2/practica.guion.md) | [`portadas.html#p2-practica`](portadas.html#p2-practica) y la copia del libro | Animar datos **desmarcado** (se marca en el video), Velocidad 10/10, vista Disco; la cámara en una escena o pista aparte | F1 a F5 con sus micro-palabras, RD en el T 27, el MDR como único emisor en el T 28 y WR en el T 52 |
| 3 | Par 6 · Teoría | [`par-6/teoria.guion.md`](par-6/teoria.guion.md) | [`par-6/teoria.diapositivas.html`](par-6/teoria.diapositivas.html) | Diapositivas en la 1, pantalla completa | `27h` bit a bit y la suma del arreglo con `[BX]` (51) |
| 4 | Par 6 · Práctica | [`par-6/practica.guion.md`](par-6/practica.guion.md) | [`portadas.html#p6-practica`](portadas.html#p6-practica), la copia del libro y [`par-6/demo-crud.asm`](par-6/demo-crud.asm) en el Bloc de notas | Animar datos **desmarcado**, Velocidad 10/10, ejemplo 1 cargado y el programa copiado | *Demo CRUD* creado, editado, verificado, ejecutado (`AX = 1Bh (27)`) y borrado con confirmación |
| 5 | Par 7 · Práctica | [`par-7/practica.guion.md`](par-7/practica.guion.md) | [`portadas.html#p7-practica`](portadas.html#p7-practica), las 5 pestañas del navegador y PowerShell en el repositorio | `git fetch origin`, sesión iniciada en GitHub y los límites WIP visibles en el tablero | Tres PR de tres autores, cada uno aprobado por otro integrante, y sus ramas, commits y merges en Git |

### Belén Mejía Medina · `belenmejia07`

| # | Cápsula | Guion | Qué abrir | Preparado fuera de cámara | Qué tiene que verse al final |
|---:|---|---|---|---|---|
| 1 | Par 3 · Teoría | [`par-3/teoria.guion.md`](par-3/teoria.guion.md) | [`par-3/teoria.diapositivas.html`](par-3/teoria.diapositivas.html) | Diapositivas en la 1, pantalla completa | Los primeros accesos del programa 6 y sus totales (diapositiva 6) |
| 2 | Par 3 · Práctica | [`par-3/practica.guion.md`](par-3/practica.guion.md) | [`portadas.html#p3-practica`](portadas.html#p3-practica) y la copia del libro | Programa 6 cargado; encuadre de las cachés y la consola con *Ampliar selección*; Animar datos marcado, Velocidad 10/10 | Un MISS de L1D y L2, un HIT de L1D, una escritura en la RAM y un HIT de L2 en la segunda vuelta (L2 `H 4 · M 4 · 50.0 %`) |
| 3 | Par 5 · Teoría | [`par-5/teoria.guion.md`](par-5/teoria.guion.md) | [`par-5/teoria.diapositivas.html`](par-5/teoria.diapositivas.html) | Diapositivas en la 1, pantalla completa | `IN` y `OUT` pulso a pulso con `En_KBD` y `Ld_LCD` |
| 4 | Par 5 · Práctica | [`par-5/practica.guion.md`](par-5/practica.guion.md) | [`portadas.html#p5-practica`](portadas.html#p5-practica) y la copia del libro | Animar datos **desmarcado** (se marca y se desmarca en el video), Velocidad 10/10, vista Disco | La `X` rechazada con la cola llena, la `H` en `E8h` y al final `HOLA CPU` en el LCD |
| 5 | Par 8 · Teoría | [`par-8/teoria.guion.md`](par-8/teoria.guion.md) | [`par-8/teoria.diapositivas.html`](par-8/teoria.diapositivas.html) | Diapositivas en la 1, pantalla completa | La derivación de \|Φ⁺⟩ y la regla de Born |
| 6 | Par 8 · Práctica | [`par-8/practica.guion.md`](par-8/practica.guion.md) | [`portadas.html#p8-practica`](portadas.html#p8-practica) y PowerShell en `cuantica/` | Entorno `.venv` instalado y activado, y un ensayo de `bell.py` | La tabla con 516, 0, 0 y 508, `σ = 16.0`, el veredicto y las dos imágenes |

## 5. Después de grabar

1. Edita el **corte final**: sin pausas largas, con la portada al principio y
   la cámara visible todo el video. Una práctica no corta ningún error.
2. Anota la duración exacta del corte en segundos (`duracion_s`, 300 como
   máximo).
3. Desde aquí sigue el [flujo de una cápsula](README.md#4-flujo-de-una-cápsula):
   la pista ES transcrita del corte final, la EN traducida cue a cue, la
   sincronía, la publicación, la ficha en `lista` y el comprobador. Cada paso
   es de la tarjeta de su par, de EF-40 a EF-48.

## 6. Qué hay en esta carpeta para grabar

| Archivo | Para qué |
|---|---|
| [`portadas.html`](portadas.html) | Las 16 portadas ES/EN (`#p1-teoria` … `#p8-practica`) |
| [`diapositivas.css`](diapositivas.css) y [`diapositivas.js`](diapositivas.js) | El estilo y la navegación comunes, con los títulos ES/EN de las 16 cápsulas |
| `par-N/teoria.diapositivas.html` | Las diapositivas de cada teoría (8) |
| `par-N/teoria.guion.md` y `par-N/practica.guion.md` | Los 16 guiones |
| [`par-6/demo-crud.asm`](par-6/demo-crud.asm) | El programa que la práctica del par 6 pega en el editor |
