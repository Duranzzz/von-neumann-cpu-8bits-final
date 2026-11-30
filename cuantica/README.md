**Español** · [English](README_EN.md)

# Estado de Bell con Qiskit

Módulo cuántico del equipo, separado del libro de Excel. Responde al
«Código Práctico en Qiskit» del Examen Final (§5). Prepara el estado de Bell
$\lvert\Phi^+\rangle = (\lvert 00\rangle + \lvert 11\rangle)/\sqrt{2}$, lo mide
1024 veces en `AerSimulator` y compara el resultado con la derivación del
[capítulo de teoría](../docs/cuantica/TEORIA.md) (§7 y §8).

| Archivo | Qué es |
|---|---|
| `bell.py` | El circuito, la ejecución, la comparación con la teoría, los PNG y la explicación |
| `test_bell.py` | Pruebas con pytest y semilla fija |
| `requirements.txt` | Las versiones fijas de Qiskit y de todo lo que instala |
| `salida/circuito.png` | El circuito dibujado |
| `salida/histograma.png` | El histograma de los 1024 disparos con la semilla 2026 |

## 1. Instalación

Hace falta **Python 3.12**. Todo se instala en un entorno virtual dentro de
esta carpeta, así que no toca el resto del sistema.

En Windows (PowerShell), desde la raíz del repositorio:

```powershell
cd cuantica
py -3.12 -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
```

En Linux o macOS:

```bash
cd cuantica
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

La carpeta `.venv` no entra en el repositorio. Para salir del entorno, usa
`deactivate`.

## 2. Ejecución

```text
python bell.py                      # 1024 disparos, semilla 2026, en español
python bell.py --idioma en          # la explicación en inglés
python bell.py --semilla ninguna    # sin semilla: cada ejecución da otras cuentas
python bell.py --disparos 4096      # más disparos
python bell.py --salida otra/carpeta
python bell.py --sin-png            # sin guardar el circuito ni el histograma
```

El script hace cinco cosas, en este orden:
1. Construye el circuito: H en el qubit 0, CNOT del qubit 0 al 1, una barrera
   y la medición de los dos qubits. Lo dibuja en texto y en PNG.
2. Calcula el vector de estado ideal, antes de medir, y lo compara con la
   derivación, con una tolerancia de 1e-9.
3. Ejecuta 1024 disparos en `AerSimulator` e imprime las cuentas y los
   porcentajes.
4. Compara cada resultado con su probabilidad teórica, en desviaciones
   típicas de la binomial.
5. Guarda el histograma y explica el resultado.

Sale con código 0 si el estado coincide y solo aparecen `00` y `11`, cada
uno a menos de 3 σ de 512. Si no, sale con código 1.

## 3. Resultado en esta PC

Salida de `python bell.py` en la PC de referencia del equipo:
- HP 250 G10, con Windows 11 Pro 26200;
- Python 3.12.16, Qiskit 2.6.2 y qiskit-aer 0.18.4;
- un entorno virtual nuevo, instalado solo con `requirements.txt`.

```text
Estado de Bell |Φ⁺⟩ = (|00⟩ + |11⟩)/√2

Circuito (q0 arriba; Qiskit escribe los resultados como q1 q0):
     ┌───┐      ░ ┌─┐
q_0: ┤ H ├──■───░─┤M├───
     └───┘┌─┴─┐ ░ └╥┘┌─┐
q_1: ─────┤ X ├─░──╫─┤M├
          └───┘ ░  ║ └╥┘
c: 2/══════════════╩══╩═
                   0  1
Vector de estado antes de medir (00, 01, 10, 11):
  +0.707107+0.000000j  +0.000000+0.000000j  +0.000000+0.000000j  +0.707107+0.000000j
  coincide con la derivación de TEORIA.md §7 (tolerancia 1e-09)

AerSimulator: 1024 disparos, semilla 2026
  Resultado (q1 q0) | Cuentas | Medido | Teoría | Desviación
                 00 |     516 | 50.39% |    50% | +0.25 σ
                 01 |       0 |  0.00% |     0% | nunca (amplitud 0)
                 10 |       0 |  0.00% |     0% | nunca (amplitud 0)
                 11 |     508 | 49.61% |    50% | -0.25 σ
  σ = √(N·p·(1−p)) = 16.0 cuentas con N = 1024 y p = 1/2

Archivos: salida\circuito.png y salida\histograma.png
```

Tras la tabla, el script imprime la explicación y el veredicto: «coincide
con la derivación (solo 00 y 11, dentro de 3 σ)».

![Circuito de Bell: H en q0, CNOT, barrera y medición](salida/circuito.png)

![Histograma: 516 cuentas de 00 y 508 de 11](salida/histograma.png)

## 4. La ejecución frente a la derivación

La [teoría](../docs/cuantica/TEORIA.md) deriva el estado
$\mathrm{CNOT}\,(H \otimes I)\,\lvert 00\rangle = (\lvert 00\rangle + \lvert 11\rangle)/\sqrt{2}$
y, por la regla de Born, las probabilidades 1/2, 0, 0 y 1/2. Con 1024
disparos, la desviación típica de cada cuenta es
$\sqrt{1024 \cdot \tfrac12 \cdot \tfrac12} = 16$.

| Resultado | Teoría | Esperado | Medido (semilla 2026) | Diferencia |
|---|---|---|---|---|
| `00` | 1/2 | 512 ± 16 | 516 (50,39 %) | +4 cuentas, +0,25 σ |
| `01` | 0 | 0 | 0 | — |
| `10` | 0 | 0 | 0 | — |
| `11` | 1/2 | 512 ± 16 | 508 (49,61 %) | −4 cuentas, −0,25 σ |

- **El vector de estado** coincide con el ideal: 0,707107 = $1/\sqrt{2}$ en
  `00` y `11`, y 0 en `01` y `10`.
- **Las cuentas** se apartan de 512 menos de 1 σ, como se espera en la
  mayoría de las ejecuciones.
- **`01` y `10` no aparecen**, porque su amplitud es exactamente 0 y el
  simulador es ideal. En un procesador real aparecerían unos pocos, por los
  errores de compuerta y de lectura del
  [capítulo de hardware](../docs/cuantica/HARDWARE.md).

**Orden de los bits.** Qiskit escribe los resultados como `q1 q0`, con el
qubit 0 a la derecha, y la teoría como $\lvert q_0 q_1\rangle$. En
$\lvert\Phi^+\rangle$ no cambia nada, porque `00` y `11` se leen igual en los
dos sentidos.

## 5. Pruebas

```text
python -m pytest -v test_bell.py
```

Con la semilla 2026, las pruebas comprueban lo siguiente:
- Solo aparecen `00` y `11`, cada uno entre el 45 % y el 55 %, y el total es
  1024.
- La misma semilla da la misma cuenta.
- El vector de estado coincide con el ideal a menos de 1e-9.
- El circuito tiene una barrera, una H, una CNOT y dos mediciones, una por
  qubit.
- La comparación con la derivación queda dentro de 3 σ, y rechaza un estado
  sin entrelazar.
- `main()` guarda los dos PNG.

**Control negativo.** Si se quita la CNOT, `00` y `01` salen a partes
iguales: 5 de las 7 pruebas fallan y `bell.py` sale con código 1. El
workflow lo comprueba en cada ejecución, sobre una copia sin la CNOT.

## 6. Integración continua

[`.github/workflows/cuantica.yml`](../.github/workflows/cuantica.yml) corre en
Ubuntu con Python 3.12 cuando cambia esta carpeta. Tiene cuatro pasos:
1. Instala `requirements.txt` y ejecuta `pip check`.
2. Pasa las pruebas.
3. Hace el control negativo sin la CNOT.
4. Ejecuta `bell.py` en los dos idiomas.

El circuito y el histograma quedan como artefacto de la ejecución.
