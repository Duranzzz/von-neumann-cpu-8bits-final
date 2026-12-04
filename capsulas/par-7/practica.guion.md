# Guion · Par 7 · Práctica

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `7` · `practica` |
| Tarjeta | EF-47 ([#174](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/174)) |
| Expositor | Leonardo Durán Cuenca (`Duranzzz`) |
| Título en español | GitHub Projects y Git en vivo: de la tarjeta al merge |
| Título en inglés | GitHub Projects and Git live: from card to merge |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | La [portada](../portadas.html#p7-practica), el navegador con el Project 9 y tres pull requests, y una terminal de PowerShell en la carpeta del repositorio |
| Cámara | Abajo a la derecha. En las páginas de los PR, desplazar la página para que la barra lateral (*Reviewers*, *Assignees*) quede arriba, fuera de la cámara |
| Preparado antes de grabar | Ver abajo |

## Objetivo

Mostrar el tablero Kanban real del Final y rastrear, para cada integrante,
una operación completa hecha desde su propia cuenta: su rama `feature/`, un
commit semántico, su pull request, la aprobación de otro integrante y el
merge en `develop`.

## Antes de grabar

1. **Navegador.** Iniciar sesión en GitHub (cualquier cuenta del equipo sirve para mirar) y abrir estas pestañas, en orden:
   1. [Project 9](https://github.com/users/Duranzzz/projects/9), en la vista del tablero;
   2. [issue #164](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/164), la tarjeta de la galería;
   3. [PR #184](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/pull/184), de Leonardo;
   4. [PR #196](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/pull/196), de Luna;
   5. [PR #185](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/pull/185), de Belén.
2. **Límites WIP.** Comprobar que el tablero muestra el límite en *In Progress* (3) y en *In Review / Testing* (4). Si no aparecen, Codex los configura en el tablero antes de grabar (EF-63, pendientes).
3. **Terminal.** PowerShell en la carpeta del repositorio, con la fuente a 16 pt o más y la ventana maximizada. Ejecutar antes `git fetch origin`, para tener `origin/develop` al día. Limpiar la pantalla con `cls`.
4. Abrir la portada [`portadas.html#p7-practica`](../portadas.html#p7-practica) a pantalla completa (**F**).

**Las tres cadenas reales** (comprobadas en el historial y en la API de GitHub el 2026-12-04):

| Integrante | Issue | Rama | Commit | PR | Aprobó | Merge en `develop` |
|---|---|---|---|---|---|---|
| Leonardo | [#150](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/150) | `feature/Duranzzz/crud-editor` | `8d01fcc` `feat(catalog): complete the CRUD editor of the program catalog` | [#184](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/pull/184) | belenmejia07, 2026-11-30 | `5fbc5f3` |
| Luna | [#164](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/164) | `feature/Luugallego17/video-gallery` | `572ba14` `feat(portal): build the capsule gallery` | [#196](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/pull/196) | Duranzzz, 2026-12-02 | `9d42ee5` |
| Belén | [#176](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/176) | `feature/belenmejia07/qiskit-bell-state` | `f228300` `feat(quantum): add the Qiskit Bell-state module with tests and CI` | [#185](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/pull/185) | Duranzzz, 2026-11-30 | `7ccb7ae` |

**Lead time de ejemplo:** la issue #164 se creó el 2026-11-30, su *Start
date* es el 2026-12-02 y se cerró ese mismo día.

**Las órdenes de la terminal**, en orden (solo leen el historial):

```powershell
git log --oneline --first-parent origin/develop -6
git branch -r --list "origin/feature/*"
git log -1 --format="%h  %an  %ad%n%s" --date=short 8d01fcc
git log -1 --format="%h  %an  %ad%n%s" --date=short 572ba14
git log -1 --format="%h  %an  %ad%n%s" --date=short f228300
git log --oneline --graph -4 5fbc5f3
```

**Salida esperada** (en esta PC, el 2026-12-04): la primera orden lista los
merges de los PR #201, #198, #196, #197, #194 y #193; la segunda, 60 ramas
`feature/` (19 de Duranzzz, 21 de Luugallego17 y 20 de belenmejia07); las
tres siguientes, cada commit con el nombre de su autor; y la última dibuja
cómo `8d01fcc` y `0464f3c` entran en `develop` por el merge `5fbc5f3`.
Después de nuevos merges, la primera lista empieza por los más recientes.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:12 | Portada `#p7-practica` | Hola, soy Leonardo Durán. En esta práctica recorremos nuestro tablero Kanban en GitHub Projects y seguimos en Git el trabajo real de los tres integrantes, de la tarjeta al merge. | La portada queda al menos 3 s; después Alt+Tab al navegador. |
| 0:12–0:55 | Project 9 | Este es el tablero del Final, el Project 9. Tiene las cinco columnas: Backlog, To Do, In Progress, In Review o Testing, y Done. In Progress admite tres tarjetas a la vez y la revisión, cuatro: son los límites de trabajo en curso. Cada tarjeta es una issue, con responsable, prioridad, estimación e hito. | Recorrer las columnas. Señalar los dos límites WIP y una tarjeta de Done. |
| 0:55–1:25 | Issue #164 | Abro una: la galería de cápsulas, de Luna. Tiene descripción, criterios de aceptación y pruebas. Se creó el 30 de noviembre, empezó el 2 de diciembre y se cerró ese mismo día: ese es su lead time. Y abajo está enlazado el pull request que la cerró. | Pestaña 2. Señalar los criterios, *Start date* en el panel del proyecto y el PR enlazado. |
| 1:25–2:05 | PR #184 | Ahora un pull request de cada integrante. El 184 es mío: el editor CRUD. Sale de mi rama, feature, Duranzzz, crud-editor, y lo abrí desde mi cuenta. Belén lo revisó y lo aprobó desde la suya, y después se integró en develop. | Pestaña 3. Señalar la rama, el autor, «approved these changes» de belenmejia07 y «merged … into develop». |
| 2:05–2:30 | PR #196 | El 196 es de Luna, desde su rama video-gallery. Lo aprobé yo, y está integrado. | Pestaña 4. Señalar autor, rama, aprobación y merge. |
| 2:30–2:55 | PR #185 | Y el 185, de Belén: el módulo cuántico con Qiskit, en su rama qiskit-bell-state. También lo aprobé yo antes de integrarlo. Nadie integra su propio trabajo sin la revisión de otro. | Pestaña 5. Señalar autor, rama, aprobación y merge. |
| 2:55–3:20 | Terminal | Ahora lo mismo en Git. En develop, cada merge es un pull request integrado: el 201, el 198, el 196… | Alt+Tab a la terminal. `git log --oneline --first-parent origin/develop -6`. |
| 3:20–3:40 | Terminal | Las ramas feature llevan el usuario de cada uno: hay de los tres. | `git branch -r --list "origin/feature/*"`. Señalar un nombre de cada integrante. |
| 3:40–4:05 | Terminal | Y cada commit tiene su autor y un mensaje semántico: feat, el ámbito y la descripción. Este es mío, este de Luna y este de Belén. | Las tres órdenes `git log -1 …`, una tras otra. Señalar el autor y `feat(...)` de cada una. |
| 4:05–4:30 | Terminal | Por último, el grafo: mis dos commits entran en develop por el merge del pull request 184. Tarjeta, rama, commit, revisión y merge: todo queda en el historial. Gracias por ver. | `git log --oneline --graph -4 5fbc5f3`. Señalar el merge. Mirar a cámara y cortar. |

## Si algo falla

- **El navegador pide iniciar sesión.** Iniciar sesión antes de grabar; las páginas son públicas, pero el panel del proyecto en la issue se ve mejor con la sesión iniciada.
- **`origin/develop` no muestra los merges recientes.** Falta `git fetch origin`: ejecutarlo antes de grabar, no durante la toma.
- **Una orden de Git sale con error de escritura.** Repetirla con calma; si la terminal quedó en un paginador (`:` abajo), pulsar **q**.
- **La salida no cabe en pantalla.** `cls` antes de cada orden, o bajar el número tras `-6`.

## Resultado que tiene que verse

El tablero con sus cinco columnas y los límites WIP, una tarjeta con sus
fechas, tres PR de tres autores distintos, cada uno aprobado por otro
integrante e integrado en `develop`, y en Git las mismas ramas, commits y
merge.

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Ningún corte oculta un error: la práctica se ve en vivo.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
