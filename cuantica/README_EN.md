[Español](README.md) · **English**

# Bell state with Qiskit

The team's quantum module, separate from the Excel workbook. It answers the
«Código Práctico en Qiskit» (practical Qiskit code) of the Final exam (§5).
It prepares the Bell state
$\lvert\Phi^+\rangle = (\lvert 00\rangle + \lvert 11\rangle)/\sqrt{2}$,
measures it 1024 times on `AerSimulator` and compares the result with the
derivation in the [theory chapter](../docs/cuantica/TEORIA_EN.md) (§7 and §8).

| File | What it is |
|---|---|
| `bell.py` | The circuit, the run, the comparison with the theory, the PNG files and the explanation |
| `test_bell.py` | pytest tests with a fixed seed |
| `requirements.txt` | The pinned versions of Qiskit and everything it installs |
| `salida/circuito.png` | The drawn circuit |
| `salida/histograma.png` | The histogram of the 1024 shots with seed 2026 |

## 1. Installation

You need **Python 3.12**. Everything goes into a virtual environment inside
this folder, so the rest of the system is left alone.

On Windows (PowerShell), from the repository root:

```powershell
cd cuantica
py -3.12 -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
```

On Linux or macOS:

```bash
cd cuantica
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

The `.venv` folder is not part of the repository. To leave the environment,
run `deactivate`.

## 2. Running it

```text
python bell.py                      # 1024 shots, seed 2026, in Spanish
python bell.py --idioma en          # the explanation in English
python bell.py --semilla ninguna    # no seed: each run gives other counts
python bell.py --disparos 4096      # more shots
python bell.py --salida other/folder
python bell.py --sin-png            # without saving the circuit or the histogram
```

The script does five things, in this order:
1. It builds the circuit: H on qubit 0, CNOT from qubit 0 to qubit 1, a
   barrier and the measurement of both qubits. It draws the circuit as text
   and as PNG.
2. It computes the ideal statevector, before measuring, and compares it with
   the derivation, with a tolerance of 1e-9.
3. It runs 1024 shots on `AerSimulator` and prints the counts and
   percentages.
4. It compares each outcome with its theoretical probability, in standard
   deviations of the binomial.
5. It saves the histogram and explains the result.

It exits with code 0 if the state matches and only `00` and `11` appear,
each within 3 σ of 512. Otherwise it exits with code 1.

## 3. Result on this PC

Output of `python bell.py --idioma en` on the team's reference PC:
- HP 250 G10, with Windows 11 Pro 26200;
- Python 3.12.16, Qiskit 2.6.2 and qiskit-aer 0.18.4;
- a new virtual environment, installed only from `requirements.txt`.

```text
Bell state |Φ⁺⟩ = (|00⟩ + |11⟩)/√2

Circuit (q0 on top; Qiskit writes the results as q1 q0):
     ┌───┐      ░ ┌─┐
q_0: ┤ H ├──■───░─┤M├───
     └───┘┌─┴─┐ ░ └╥┘┌─┐
q_1: ─────┤ X ├─░──╫─┤M├
          └───┘ ░  ║ └╥┘
c: 2/══════════════╩══╩═
                   0  1
Statevector before measuring (00, 01, 10, 11):
  +0.707107+0.000000j  +0.000000+0.000000j  +0.000000+0.000000j  +0.707107+0.000000j
  matches the derivation in TEORIA_EN.md §7 (tolerance 1e-09)

AerSimulator: 1024 shots, seed 2026
  Outcome (q1 q0) | Counts | Measured | Theory | Deviation
               00 |     516 | 50.39% |    50% | +0.25 σ
               01 |       0 |  0.00% |     0% | never (amplitude 0)
               10 |       0 |  0.00% |     0% | never (amplitude 0)
               11 |     508 | 49.61% |    50% | -0.25 σ
  σ = √(N·p·(1−p)) = 16.0 counts with N = 1024 and p = 1/2

Files: salida\circuito.png and salida\histograma.png
```

After the table, the script prints the explanation and the verdict:
«matches the derivation (only 00 and 11, within 3 σ)». The PNG files in the
repository come from the Spanish run, so the histogram title is in Spanish.

![Bell circuit: H on q0, CNOT, barrier and measurement](salida/circuito.png)

![Histogram: 516 counts of 00 and 508 of 11](salida/histograma.png)

## 4. The run against the derivation

The [theory](../docs/cuantica/TEORIA_EN.md) derives the state
$\mathrm{CNOT}\,(H \otimes I)\,\lvert 00\rangle = (\lvert 00\rangle + \lvert 11\rangle)/\sqrt{2}$
and, by the Born rule, the probabilities 1/2, 0, 0 and 1/2. With 1024
shots, the standard deviation of each count is
$\sqrt{1024 \cdot \tfrac12 \cdot \tfrac12} = 16$.

| Outcome | Theory | Expected | Measured (seed 2026) | Difference |
|---|---|---|---|---|
| `00` | 1/2 | 512 ± 16 | 516 (50.39 %) | +4 counts, +0.25 σ |
| `01` | 0 | 0 | 0 | — |
| `10` | 0 | 0 | 0 | — |
| `11` | 1/2 | 512 ± 16 | 508 (49.61 %) | −4 counts, −0.25 σ |

- **The statevector** matches the ideal one: 0.707107 = $1/\sqrt{2}$ on `00`
  and `11`, and 0 on `01` and `10`.
- **The counts** stay less than 1 σ away from 512, as expected in most runs.
- **`01` and `10` do not appear**, because their amplitude is exactly 0 and
  the simulator is ideal. A real processor would show a few, because of the
  gate and readout errors in the
  [hardware chapter](../docs/cuantica/HARDWARE_EN.md).

**Bit order.** Qiskit writes the outcomes as `q1 q0`, with qubit 0 on the
right, and the theory writes $\lvert q_0 q_1\rangle$. For
$\lvert\Phi^+\rangle$ nothing changes, because `00` and `11` read the same
both ways.

## 5. Tests

```text
python -m pytest -v test_bell.py
```

With seed 2026, the tests check the following:
- Only `00` and `11` appear, each between 45 % and 55 %, and the total is
  1024.
- The same seed gives the same counts.
- The statevector matches the ideal one within 1e-9.
- The circuit has a barrier, one H, one CNOT and two measurements, one per
  qubit.
- The comparison with the derivation stays within 3 σ, and it rejects a
  state that is not entangled.
- `main()` saves both PNG files.

**Negative check.** Without the CNOT, `00` and `01` come out in equal
shares: 5 of the 7 tests fail and `bell.py` exits with code 1. The workflow
checks this on every run, on a copy without the CNOT.

## 6. Continuous integration

[`.github/workflows/cuantica.yml`](../.github/workflows/cuantica.yml) runs on
Ubuntu with Python 3.12 whenever this folder changes. It has four steps:
1. It installs `requirements.txt` and runs `pip check`.
2. It runs the tests.
3. It runs the negative check without the CNOT.
4. It runs `bell.py` in both languages.

The circuit and the histogram are kept as an artifact of the run.
