# Guion · Par 6 · Práctica

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `6` · `practica` |
| Tarjeta | EF-45 ([#172](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/172)) |
| Expositor | Leonardo Durán Cuenca (`Duranzzz`) |
| Título en español | El editor CRUD en vivo: crear, editar, ejecutar y borrar |
| Título en inglés | The CRUD editor live: create, edit, run and delete |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | La [portada](../portadas.html#p6-practica), el Bloc de notas con [`demo-crud.asm`](demo-crud.asm) y la vista **Disco** de la hoja **Simulador**: editor, catálogo y botones del CRUD |
| Cámara | Abajo a la derecha, sobre la parte baja de la zona de la MMU. No tapa el editor, el catálogo ni la fila de resultado |
| Preparado antes de grabar | Ver abajo |

## Objetivo

Hacer en vivo, sin errores ocultos, el ciclo completo del editor CRUD: crear
un programa nuevo, guardarlo, leerlo del disco, editarlo, verificarlo,
guardarlo otra vez, ejecutarlo con Assemble & Run y borrarlo con
confirmación.

## Antes de grabar

1. Trabajar sobre la **copia de grabación** del libro ([guía](../GUIA-GRABACION.md#1-preparar-la-pc)): **Save** guarda el libro, y la copia oficial no debe cambiar.
2. **Animar datos desmarcado**: aquí importa el editor, y así Assemble & Run termina en unos 17 s. **Velocidad** en 10/10.
3. Vista **Disco**. En **Program:**, elegir *1. Multiplicación por sumas sucesivas* y pulsar su **Load**, para empezar con un editor sin cambios. El título del catálogo dice *11 programs (11 examples, 0 yours)*.
4. Abrir [`demo-crud.asm`](demo-crud.asm) en el Bloc de notas, seleccionar todo (**Ctrl + E** en Windows en español, **Ctrl + A** en inglés) y copiar (**Ctrl + C**). Dejar el Bloc de notas detrás de Excel.
5. Abrir la portada [`portadas.html#p6-practica`](../portadas.html#p6-practica) a pantalla completa (**F**).

**El programa** (12 líneas, sin tabuladores):

```asm
; Demo CRUD: Z = X + Y, leyendo con [BX]
        MOV BX, 80h     ; BX apunta a X
        LOAD AX, [BX]   ; AX = X
        INC BX          ; BX apunta a Y
        LOAD DX, [BX]   ; DX = Y
        ADD AX, DX      ; AX = X + Y
        STORE [Z], AX   ; Z = AX
        HLT
        ORG 80h
X:      DB 7
Y:      DB 5
Z:      DB 0
```

**Resultados esperados** (codificación y micro-operaciones con las tablas
del README §9):

| Versión | Bytes del código | Micro-operaciones | Al llegar a `HLT` |
|---|---|---|---|
| Con `Y: DB 5` | `11 80` `C0` `61` `C3` `36` `28 82` `00` | 13 + 9 + 9 + 9 + 10 + 14 + 7 = 71 | `AX = 0Ch (12)`, `BX = 81h`, `DX = 05h`, `Z` (`082h`) = `0Ch` |
| Con `Y: DB 20` | igual | 71 | `AX = 1Bh (27)`, `DX = 14h (20)`, `Z` = `1Bh` |

Con 2 fallos de página (el código en la página 0 y los datos en la 4).

**Mensajes que se van a ver.** El ciclo entero se comprobó en el libro
(vista previa de `develop`, Excel 16.0 build 20625), pegando
`demo-crud.asm` desde el portapapeles; cada línea quedó en su fila, de
`C13` a `C24`.

| Paso | Fila de resultado del catálogo |
|---|---|
| **New** | `OK editor vacío: escribe el programa, ponle nombre en Save as y pulsa Save` |
| **Save** | `OK Demo CRUD guardado en el catálogo: 12 líneas`; el título pasa a *12 programs (11 examples, 1 yours)* |
| **Open** de *Demo CRUD* | `OK Demo CRUD abierto en el editor: 12 líneas. Verify lo comprueba y Load lo carga.` |
| **Verify** con `INCC` | `ERR linea 4: Instrucción desconocida: INCC`, y la línea 4 del editor en rojo |
| **Verify** corregido | `OK verificación correcta: 12 bytes, sin errores (no se ha cargado nada)` |
| **Save** otra vez | `ASK Demo CRUD ya existe: Confirm lo reemplaza con el editor; Cancel lo deja como estaba` |
| **Confirm** | `OK Demo CRUD guardado en el catálogo: 12 líneas` |
| **Assemble & Run** | `OK 12 bytes ensamblados desde el editor y cargados: RUN`; termina en unos 17 s con `AX = 1Bh (27)`, `BX = 81h`, `DX = 14h` y `Z` = `1Bh` |
| **Delete** | `ASK ¿borrar Demo CRUD? Confirm lo quita del catálogo; Cancel lo deja` |
| **Confirm** | `OK Demo CRUD borrado del catálogo`; el título vuelve a *11 programs (11 examples, 0 yours)* |

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:12 | Portada `#p6-practica` | Hola, soy Leonardo Durán. En esta práctica usamos el editor CRUD del simulador: creamos un programa, lo editamos, lo ejecutamos y lo borramos, todo en vivo. | La portada queda al menos 3 s; después Alt+Tab a Excel. |
| 0:12–0:30 | Vista Disco | A la izquierda está el editor de ensamblador. A la derecha, el catálogo del disco: once programas, todos ejemplos de fábrica. Debajo, los botones del CRUD. | Señalar el editor, el título del catálogo y la fila de botones. |
| 0:30–0:55 | **New** y pegar | Crear: pulso New y el editor queda vacío. Pego un programa corto que preparé: suma dos datos, X e Y, leyéndolos con BX como puntero, y guarda el resultado en Z. | **New**. Clic en la primera celda de *Código* (`C13`) y **Ctrl + V**. Señalar las líneas coloreadas. |
| 0:55–1:20 | **Save** | Le pongo nombre, Demo CRUD, y pulso Save. La fila de resultado sale en verde, y el catálogo ya dice doce programas: el nuestro, con origen user. Save guardó también el libro. | Escribir `Demo CRUD` en **Save as** (celda amarilla), Enter y **Save**. Señalar el resultado verde y el título del catálogo. |
| 1:20–1:50 | **Open** | Leer: elijo otro programa y pulso Open, y el editor cambia. Ahora elijo Demo CRUD en Program y pulso Open otra vez: el programa vuelve, leído del disco. | En **Program:**, elegir *1. Multiplicación por sumas sucesivas* y **Open**. Después, en **Program:**, elegir *Demo CRUD* y **Open**. |
| 1:50–2:30 | Editar y **Verify** | Modificar: cambio Y de 5 a 20. Y para ver el verificador, cometo un error a propósito: escribo INCC en lugar de INC. Pulso Verify, que ensambla sin cargar nada: la línea 4 sale en rojo, «Instrucción desconocida: INCC». Lo corrijo, verifico otra vez, y ahora está en verde. | Cambiar `Y:      DB 5` por `Y:      DB 20`. Cambiar `INC BX` por `INCC BX`. **Verify**: señalar la línea roja y el mensaje. Corregir a `INC BX` y **Verify**: señalar el verde. |
| 2:30–2:50 | **Save** y **Confirm** | Guardo los cambios con el mismo nombre. Como ya existe, avisa en ámbar: Confirm lo reemplaza y Cancel lo deja como estaba. Confirmo. | **Save**. Señalar «Demo CRUD ya existe: Confirm lo reemplaza con el editor…» y pulsar **Confirm**. |
| 2:50–3:30 | **Assemble & Run** | Ejecutar: Assemble and Run ensambla el editor, lo carga en la memoria virtual y lo ejecuta, en un solo clic. Terminó en HLT. En la vista CPU se ve el resultado: AX vale 1Bh, que es 27, 7 más 20. | **Assemble & Run** y esperar el final (unos 17 s). Clic en **CPU** (bajo los mandos) y señalar AX y DX. **Ctrl + Inicio** y **Disco** para volver. |
| 3:30–4:05 | **Delete** y **Confirm** | Borrar: con Demo CRUD elegido, pulso Delete. Tampoco borra a ciegas: pregunta en ámbar, con Confirm y Cancel. Confirmo. El catálogo vuelve a once programas. | En **Program:**, comprobar que está *Demo CRUD*. **Delete**, señalar «¿borrar Demo CRUD? Confirm lo quita del catálogo…», **Confirm** y señalar el título del catálogo. |
| 4:05–4:30 | Vista Disco | Ese es el ciclo completo: crear, leer, modificar, borrar y ejecutar, sin errores y sin salir de la hoja. Gracias por ver. | Mirar a cámara y cortar. |

## Si algo falla

- **New avisa de cambios sin guardar.** Es el aviso normal: pulsar **New** otra vez (o **Confirm**) para vaciar el editor.
- **El pegado no coloca una línea por fila.** Pulsar **New** y escribir las 12 líneas a mano en `C13`:`C24`; el ensamblador no depende de los espacios del principio.
- **Assemble & Run marca un error.** No carga nada: corregir la línea roja y volver a pulsarlo.
- **Algo quedó a medias en el catálogo** (un programa de más o un ejemplo cambiado). **Delete** del sobrante con **Confirm**; si se tocó un ejemplo, **Restore examples** y **Confirm** devuelve los 11 de fábrica sin tocar los programas propios.

## Resultado que tiene que verse

*Demo CRUD* en el catálogo como `user` (12 programas), la línea roja de
`INCC`, el aviso de reemplazo, `AX = 1Bh (27)` tras Assemble & Run, la
pregunta de borrado y el catálogo otra vez con 11 programas.

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Ningún corte oculta un error: el error de `INCC` es a propósito y se ve entero.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
