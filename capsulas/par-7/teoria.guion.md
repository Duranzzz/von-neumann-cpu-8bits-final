# Guion · Par 7 · Teoría

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `7` · `teoria` |
| Tarjeta | EF-46 ([#173](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/173)) |
| Expositor | Luna Saleth Gallego Martínez (`Luugallego17`) |
| Título en español | Kanban y Gitflow: cómo trabajamos en equipo |
| Título en inglés | Kanban and Gitflow: how we work as a team |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | Las 6 diapositivas de [`teoria.diapositivas.html`](teoria.diapositivas.html), a pantalla completa |
| Cámara | Arriba a la derecha, dentro del recuadro que marca la tecla **C** |
| Preparado antes de grabar | Las diapositivas abiertas en la 1 (portada), con **F** para la pantalla completa |

## Objetivo

Quien mire el video entiende las columnas de un tablero Kanban, el límite
WIP, el lead time y el flujo continuo; las ramas de Gitflow; el formato de
un commit semántico, y cómo una revisión de código lleva una tarea a
`develop`.

## Material

| Diapositiva | Enlace | Qué muestra |
|---|---|---|
| 1 | [`#1`](teoria.diapositivas.html#1) | Portada ES/EN |
| 2 | [`#2`](teoria.diapositivas.html#2) | Las cinco columnas del Project 9, con sus límites WIP |
| 3 | [`#3`](teoria.diapositivas.html#3) | Límite WIP, lead time, flujo continuo y la ley de Little |
| 4 | [`#4`](teoria.diapositivas.html#4) | Gitflow: `main`, `develop`, `feature/<usuario>/<tema>` y `release/v3.0.0` |
| 5 | [`#5`](teoria.diapositivas.html#5) | El formato `tipo(ámbito): descripción`, con cuatro commits reales |
| 6 | [`#6`](teoria.diapositivas.html#6) | La revisión de código, con el recorrido real de EF-36 |

**Fuentes.** Las columnas y las reglas son las del README §14 y del flujo del
Project 9. Los límites WIP (3 en *In Progress* y 4 en *In Review / Testing*)
son los que fijó el plan del Final (`tareas.md` §15.5). Los commits y el
recorrido de EF-36 se comprobaron en el historial y en la API de GitHub
el 2026-12-04: `8d01fcc`, `8180af1`, `a21de7d`, `b156a97`, y PR #197 aprobado
por Duranzzz e integrado como `3c4c55f`.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:15 | Diapositiva 1: portada | Hola, soy Luna Gallego, del equipo «En mi compu sí le daba». En esta cápsula vemos cómo organizamos el trabajo del proyecto: el tablero Kanban y el flujo de ramas Gitflow. | Mirar a cámara. La portada queda al menos 3 s. |
| 0:15–1:05 | Diapositiva 2: el tablero | Kanban es un método para hacer visible el trabajo. Cada tarea es una tarjeta, y el tablero tiene una columna por estado. En nuestro proyecto son cinco: Backlog, cuando la tarea está registrada; To Do, cuando está lista y priorizada; In Progress, cuando alguien empezó; In Review o Testing, cuando hay algo que revisar; y Done, cuando cumple sus criterios con evidencia real. Cada tarjeta es una issue de GitHub con descripción, criterios de aceptación y pruebas, además de responsable, prioridad, estimación e hito. Y una regla: ninguna tarjeta se salta una columna. | → al empezar. Recorrer las cinco columnas de izquierda a derecha. |
| 1:05–1:55 | Diapositiva 3: WIP y lead time | Tres ideas sostienen Kanban. La primera, el límite de trabajo en curso, o WIP: cuántas tarjetas puede tener una columna a la vez. En nuestro tablero, tres en progreso y cuatro en revisión. Si una columna está llena, primero se termina algo. La segunda, el lead time: cuánto tarda una tarjeta desde que se pide hasta que llega a Done. Y la tercera, el flujo continuo: las tarjetas avanzan una a una, sin esperar a una entrega grande. La ley de Little lo resume: con menos trabajo a medias, cada tarea se entrega antes. | → al empezar. Señalar los tres paneles y la fórmula. |
| 1:55–2:50 | Diapositiva 4: Gitflow | Para el código usamos Gitflow. La rama main guarda solo las entregas, y develop integra el trabajo terminado. Cada tarea se hace en su propia rama, que sale de develop y lleva el nombre de quien la hace: feature, barra, usuario, barra, tema; o bugfix si es una corrección. Ahí se hacen los commits. Cuando la tarea está lista, vuelve a develop por un pull request. Y para entregar una versión se abre una rama release: se prepara, pasa a main con su etiqueta, como v3.0.0, y vuelve a develop. | → al empezar. Seguir con el puntero la rama feature y después la release. |
| 2:50–3:35 | Diapositiva 5: commits | Cada commit sigue un formato semántico: el tipo, el ámbito entre paréntesis y una descripción. Feat es una función nueva, fix una corrección, docs documentación, y chore tareas de mantenimiento, como preparar una versión. Estos son commits reales del proyecto. Además, cada commit cita su issue, así que desde el historial se llega a la tarjeta, y desde la tarjeta, al código. | → al empezar. Señalar el formato y las cuatro filas. |
| 3:35–4:30 | Diapositiva 6: revisión | El último paso es la revisión de código. Quien hizo la tarea abre el pull request desde su propia cuenta. Otro integrante, el revisor asignado, lo revisa y lo aprueba desde la suya. Recién entonces se integra en develop, y la tarjeta llega a Done. Un ejemplo real: la página cuántica del portal. Belén la hizo en su rama, abrió el pull request 197, Leonardo lo aprobó y se integró el 2 de diciembre. Para cerrar: el tablero muestra el trabajo, las ramas lo aíslan y la revisión lo protege. Gracias por ver. | → al empezar. Señalar los tres pasos y la tabla. Mirar a cámara al final. |

## Antes de grabar

- [ ] El texto leído en voz alta cabe en 4:30 (cronometrar un ensayo).
- [ ] La cámara está arriba a la derecha, dentro del recuadro de la tecla **C**, y la tecla **C** volvió a ocultarlo.
- [ ] Las diapositivas están a pantalla completa (**F**) y en la 1.
- [ ] Las notificaciones del sistema están desactivadas (lista de la [guía](../GUIA-GRABACION.md#2-lista-corta-antes-de-cada-toma)).

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
