# Guion · Par 8 · Práctica

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `8` · `practica` |
| Tarjeta | EF-48 ([#175](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/175)) |
| Expositor | Belén Mejía Medina (`belenmejia07`) |
| Título en español | El estado de Bell en Qiskit: circuito e histograma |
| Título en inglés | The Bell state in Qiskit: circuit and histogram |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | La [portada](../portadas.html#p8-practica), una terminal de PowerShell en `cuantica/` y las dos imágenes que genera `bell.py` |
| Cámara | Abajo a la derecha. La salida de `bell.py` ocupa la parte izquierda de la terminal |
| Preparado antes de grabar | Ver abajo |

## Objetivo

Ejecutar en vivo `python bell.py` en esta PC: ver el circuito de H, CNOT,
barrera y medición, el vector de estado comparado con la teoría, las 1024
mediciones en AerSimulator (516 y 508 con la semilla 2026) y el histograma,
y explicar por qué no salen exactamente 512 y 512.

## Antes de grabar

El módulo está en [`cuantica/`](../../cuantica/README.md). Todo esto se hace
fuera de cámara, en PowerShell y desde la raíz del repositorio:

1. **Entorno, una sola vez.** En esta PC, `py -3.12` no encuentra Python: el
   3.12 instalado es el de uv, que el lanzador registra como
   `Astral/CPython3.12.16`.

   ```powershell
   cd cuantica
   py -V:Astral/CPython3.12.16 -m venv .venv
   .venv\Scripts\python.exe -m pip install -r requirements.txt
   ```

   La instalación necesita internet y tarda unos minutos. `.venv` no entra en
   el repositorio.
2. **Activar el entorno** en la terminal que se va a grabar: `.venv\Scripts\activate`.
   El indicador pasa a `(.venv)`. Si PowerShell bloquea el script, primero
   `Set-ExecutionPolicy -Scope Process Bypass` (solo vale para esa ventana).
3. **Ensayo:** `python bell.py --salida $env:TEMP\bell --sin-png` una vez, para
   que la primera importación de Qiskit no se haga durante la toma.
4. Terminal maximizada, fuente de 16 pt o más, y `cls`.
5. Abrir la portada [`portadas.html#p8-practica`](../portadas.html#p8-practica) a pantalla completa (**F**).

La opción `--salida $env:TEMP\bell` guarda las dos imágenes en una carpeta
temporal, para no tocar las de `cuantica/salida/`, que están en el
repositorio.

**Las órdenes de la toma:**

```powershell
Get-Content .\bell.py -TotalCount 113 | Select-Object -Last 5
python bell.py --salida $env:TEMP\bell
start $env:TEMP\bell\circuito.png
start $env:TEMP\bell\histograma.png
```

La primera muestra las líneas 109 a 113 de `bell.py`, las que arman el
circuito:

```python
    qc = QuantumCircuit(2, 2, name="bell")
    qc.h(0)
    qc.cx(0, 1)
    qc.barrier()
    qc.measure([0, 1], [0, 1])
```

**Salida esperada de `bell.py`** (la del README del módulo, §3, en esta PC
con Python 3.12.16, Qiskit 2.6.2 y qiskit-aer 0.18.4):

| Resultado (q1 q0) | Cuentas | Medido | Teoría | Desviación |
|---|---:|---:|---:|---|
| `00` | 516 | 50.39% | 50% | +0.25 σ |
| `01` | 0 | 0.00% | 0% | nunca (amplitud 0) |
| `10` | 0 | 0.00% | 0% | nunca (amplitud 0) |
| `11` | 508 | 49.61% | 50% | −0.25 σ |

Antes de la tabla, el vector de estado `+0.707107` en `00` y `11` y `0` en
`01` y `10`, que «coincide con la derivación de TEORIA.md §7». Después,
`σ = 16.0 cuentas` y el veredicto «coincide con la derivación (solo 00 y
11, dentro de 3 σ)». El script sale con código 0.

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:12 | Portada `#p8-practica` | Hola, soy Belén Mejía. En esta práctica ejecutamos el estado de Bell con Qiskit: dibujamos el circuito, lo medimos 1024 veces en un simulador y analizamos el histograma. | La portada queda al menos 3 s; después Alt+Tab a la terminal. |
| 0:12–0:35 | Terminal en `cuantica` | Estoy en la carpeta del módulo cuántico, con su entorno virtual activado: ahí están Qiskit y qiskit-aer, con las versiones fijas de requirements.txt. | Señalar el indicador `(.venv)` y la ruta. |
| 0:35–1:10 | Las líneas 109 a 113 | Este es el corazón del script: un circuito de dos qubits y dos bits clásicos. Hadamard en el qubit cero, CNOT del cero al uno, una barrera, y la medición de los dos. Es exactamente la derivación de la teoría. | `Get-Content .\bell.py -TotalCount 113 \| Select-Object -Last 5`. Señalar `h(0)`, `cx(0, 1)` y `measure`. |
| 1:10–1:40 | `python bell.py` | Lo ejecuto. Guardo las imágenes en una carpeta temporal, para no tocar las del repositorio. Primero dibuja el circuito en texto: H, el punto de control y la X de la CNOT, la barrera y las dos mediciones. | `cls` y `python bell.py --salida $env:TEMP\bell`. Esperar a que termine (10 a 20 s). Subir hasta el circuito y señalarlo. |
| 1:40–2:10 | El vector de estado | Antes de medir, calcula el vector de estado ideal: 0,707 en cero cero y en uno uno, que es uno sobre raíz de dos, y cero en los otros dos. Coincide con la derivación de la teoría. | Señalar la línea del vector y «coincide con la derivación». |
| 2:10–2:55 | La tabla de cuentas | Ahora, 1024 disparos en AerSimulator con la semilla 2026. Cero cero salió 516 veces, y uno uno, 508. Cero uno y uno cero no salieron nunca, porque su amplitud es exactamente cero. Eso confirma el entrelazamiento: los dos qubits siempre coinciden. | Señalar las cuatro filas. |
| 2:55–3:35 | σ y el veredicto | ¿Por qué no 512 y 512? Porque cada disparo es aleatorio. Con 1024 disparos y probabilidad un medio, la desviación típica es 16 cuentas. 516 está a cuatro cuentas de 512: un cuarto de sigma, algo completamente normal. El script lo comprueba y da su veredicto: coincide con la teoría. | Señalar `σ = 16.0` y la línea del veredicto. |
| 3:35–4:00 | `circuito.png` | El script también guardó el circuito como imagen, igual al de texto. | `start $env:TEMP\bell\circuito.png`. Volver a la terminal después. |
| 4:00–4:20 | `histograma.png` | Y el histograma: dos barras casi iguales en cero cero y uno uno, y nada en el medio. | `start $env:TEMP\bell\histograma.png`. Señalar las dos barras. |
| 4:20–4:30 | Histograma | El cincuenta por ciento es la probabilidad; 516 y 508 son lo que da una muestra real. Gracias por ver. | Mirar a cámara y cortar. |

## Si algo falla

- **`.venv\Scripts\activate` da un error de directivas.** `Set-ExecutionPolicy -Scope Process Bypass` y volver a activarlo; o, sin activar, usar `.venv\Scripts\python.exe bell.py --salida $env:TEMP\bell`.
- **`ModuleNotFoundError: No module named 'qiskit'`.** El entorno no está activado o no se instaló: repetir los pasos 1 y 2 antes de grabar.
- **Las cuentas no son 516 y 508.** Se ejecutó sin la semilla (`--semilla ninguna`) o con otros disparos: volver a `python bell.py --salida $env:TEMP\bell`. Con otra semilla, la explicación vale igual: las cuentas cambian, pero quedan a menos de 3 σ de 512.
- **`start` no abre la imagen.** Abrir `%TEMP%\bell` en el Explorador y hacer doble clic en cada PNG.

## Resultado que tiene que verse

El circuito H + CNOT + barrera + medición, el vector `0.707107` en `00` y
`11`, la tabla con 516, 0, 0 y 508, `σ = 16.0`, el veredicto de que
coincide con la derivación, y las dos imágenes.

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Ningún corte oculta un error: la práctica se ve en vivo.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
