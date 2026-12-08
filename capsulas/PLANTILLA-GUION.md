# Guion · Par N · Teoría | Práctica

Copia esta plantilla como `par-N/teoria.guion.md` o `par-N/practica.guion.md`
y reemplaza lo que va entre `< >`. Las reglas del enunciado (§4) están en
la [guía de las cápsulas](README.md).

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `<N>` · `<teoria / practica>` |
| Tarjeta | `<EF-nn>` |
| Expositor | `<nombre>` |
| Título en español | `<título>` |
| Título en inglés | `<title>` |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | `<vista del libro, hoja, script o diapositivas>` |
| Preparado antes de grabar | `<programa cargado, vista elegida, ventana maximizada, etc.>` |

## Objetivo

`<En una o dos frases: qué tiene que entender o ver quien mire el video.>`

## Guion

Cada bloque tiene un tiempo aproximado. La suma no pasa de 4:30.

| Tiempo | En pantalla | Lo que se dice | Notas |
|---|---|---|---|
| 0:00–0:15 | Título ES/EN y expositor en una esquina | Saludo, nombre y tema | El título queda en pantalla al menos 3 s |
| 0:15–`<m:ss>` | `<qué se ve>` | `<texto>` | `<cortes, zoom, puntero>` |
| `<m:ss>`–`<m:ss>` | `<qué se ve>` | `<texto>` | |
| `<m:ss>`–`<m:ss>` | `<qué se ve>` | `<texto>` | |
| `<m:ss>`–4:30 | Resumen | Las dos o tres ideas clave y el cierre | |

**Una práctica se graba en vivo.** Cada paso se ve en la pantalla real del
simulador o del script, y ningún corte oculta un error.

## Antes de grabar

- [ ] El guion cabe en 4:30 leído en voz alta.
- [ ] La cámara del expositor está en una esquina y no tapa lo importante.
- [ ] El título ES/EN está listo para el inicio.
- [ ] El libro o el script está en el estado de partida del guion.
- [ ] Las notificaciones del sistema están desactivadas.

## Después de grabar

- [ ] El corte final dura 5:00 o menos. Anota los segundos exactos para
      `duracion_s`.
- [ ] A partir del corte final: la pista ES transcrita, la EN traducida
      cue a cue y las dos sincronizadas (guía, apartado 4).
- [ ] Las dos pistas se comprobaron enteras en el reproductor.
- [ ] La entrada de `capsula.json` está en `lista` y
      `Comprobar-Capsulas.ps1` pasa.
