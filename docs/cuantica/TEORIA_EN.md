# Quantum computing · Theory

[Español](TEORIA.md) · **English**

This chapter belongs to the quantum module of the team «En mi compu sí le
daba», together with the [hardware chapter](HARDWARE_EN.md) and the Qiskit
script `cuantica/bell.py`. It explains, with its mathematics, everything that
script does: prepare the Bell state $\lvert\Phi^+\rangle$ with an H gate and a
CNOT, measure both qubits and repeat the experiment 1024 times.

## Contents

1. [From bit to qubit](#1-from-bit-to-qubit)
2. [The Bloch sphere](#2-the-bloch-sphere)
3. [Several qubits: 2ⁿ amplitudes](#3-several-qubits-2ⁿ-amplitudes)
4. [Quantum gates](#4-quantum-gates)
5. [Measurement](#5-measurement)
6. [Entanglement and Bell states](#6-entanglement-and-bell-states)
7. [Deriving |Φ⁺⟩ step by step](#7-deriving-φ-step-by-step)
8. [From the circuit to the script](#8-from-the-circuit-to-the-script)
9. [Sources](#9-sources)

## 1. From bit to qubit

A classical bit, like each bit of the simulator's AX–DX registers, is 0 or 1.
A **qubit** is a two-level quantum system. Its state is a unit vector in
$\mathbb{C}^2$:

$$
\lvert\psi\rangle = \alpha\lvert 0\rangle + \beta\lvert 1\rangle,
\qquad \alpha, \beta \in \mathbb{C}, \qquad \lvert\alpha\rvert^2 + \lvert\beta\rvert^2 = 1
$$

with the **computational basis**

```math
\lvert 0\rangle = \begin{pmatrix} 1 \\ 0 \end{pmatrix}, \qquad
\lvert 1\rangle = \begin{pmatrix} 0 \\ 1 \end{pmatrix}.
```

The amplitudes $\alpha$ and $\beta$ cannot be observed directly. A
measurement gives 0 with probability $\lvert\alpha\rvert^2$ and 1 with
probability $\lvert\beta\rvert^2$ (section 5). A qubit with both $\alpha$ and
$\beta$ nonzero is in **superposition**: not «0 and 1 at once» in a classical
sense, but a vector that has not produced a result yet.

## 2. The Bloch sphere

Since $\lvert\alpha\rvert^2 + \lvert\beta\rvert^2 = 1$ and a global phase
$e^{i\gamma}$ changes no probability, every one-qubit state can be written
with two real angles:

$$
\lvert\psi\rangle = \cos\frac{\theta}{2}\,\lvert 0\rangle + e^{i\varphi}\sin\frac{\theta}{2}\,\lvert 1\rangle,
\qquad 0 \le \theta \le \pi, \quad 0 \le \varphi < 2\pi .
$$

Each state is a point on the surface of a sphere of radius 1, with Cartesian
coordinates $(\sin\theta\cos\varphi,\ \sin\theta\sin\varphi,\ \cos\theta)$:

- **North pole** ($\theta = 0$): $\lvert 0\rangle$. **South pole**
  ($\theta = \pi$): $\lvert 1\rangle$.
- **Equator, x axis**: $\lvert\pm\rangle = (\lvert 0\rangle \pm \lvert 1\rangle)/\sqrt{2}$.
- **Equator, y axis**: $\lvert\pm i\rangle = (\lvert 0\rangle \pm i\lvert 1\rangle)/\sqrt{2}$.

One-qubit gates are rotations of this sphere: X turns π about the x axis, Z
turns π about the z axis, and H takes the z axis to the x axis.

## 3. Several qubits: 2ⁿ amplitudes

The state of two independent qubits is the **tensor product** of their
states:

$$
(a\lvert 0\rangle + b\lvert 1\rangle) \otimes (c\lvert 0\rangle + d\lvert 1\rangle)
= ac\lvert 00\rangle + ad\lvert 01\rangle + bc\lvert 10\rangle + bd\lvert 11\rangle .
$$

In general, $n$ qubits have a state vector with $2^n$ complex amplitudes:

$$
\lvert\psi\rangle = \sum_{x=0}^{2^n-1} c_x \lvert x\rangle, \qquad \sum_x \lvert c_x\rvert^2 = 1 .
$$

Two qubits have 4 amplitudes. Eight qubits have 256, as many as the bytes of
the simulator's RAM, but here they are 256 complex numbers that evolve
together. That exponential growth is why simulating qubits on a classical
machine becomes impossible beyond a few dozen.

**Bit order in Qiskit.** This chapter writes $\lvert q_0\, q_1\rangle$, with
qubit 0 on the left, as textbooks do. Qiskit prints results the other way
round, $q_1 q_0$: qubit 0 is the rightmost bit. The Bell state leaves no room
for confusion, because its two outcomes, `00` and `11`, read the same in both
orders.

## 4. Quantum gates

An $n$-qubit gate is a $2^n \times 2^n$ **unitary** matrix $U$:

$$
U^\dagger U = U U^\dagger = I .
$$

That is why every gate is **reversible**: $U^\dagger$ undoes it and no
information is lost. This is a difference from the simulator's ALU, where
`AND AX, BX` gives no way to recover the previous value of AX.

| Gate | Effect | Equivalent to |
|---|---|---|
| X (Pauli-X) | $\lvert 0\rangle \leftrightarrow \lvert 1\rangle$ | Quantum NOT; rotation of π about x |
| Y (Pauli-Y) | $\lvert 0\rangle \to i\lvert 1\rangle$, $\lvert 1\rangle \to -i\lvert 0\rangle$ | Rotation of π about y |
| Z (Pauli-Z) | $\lvert 1\rangle \to -\lvert 1\rangle$ | Phase flip; rotation of π about z |
| H (Hadamard) | $\lvert 0\rangle \to \lvert +\rangle$, $\lvert 1\rangle \to \lvert -\rangle$ | Creates superposition |
| S | $\lvert 1\rangle \to i\lvert 1\rangle$ | $S^2 = Z$ |
| T | $\lvert 1\rangle \to e^{i\pi/4}\lvert 1\rangle$ | $T^2 = S$ |
| CNOT | Flips the target when the control is 1 | Reversible XOR |

Their matrices, in the computational basis:

```math
X = \begin{pmatrix} 0 & 1 \\ 1 & 0 \end{pmatrix},\quad
Y = \begin{pmatrix} 0 & -i \\ i & 0 \end{pmatrix},\quad
Z = \begin{pmatrix} 1 & 0 \\ 0 & -1 \end{pmatrix},\quad
H = \frac{1}{\sqrt{2}}\begin{pmatrix} 1 & 1 \\ 1 & -1 \end{pmatrix},
```

```math
S = \begin{pmatrix} 1 & 0 \\ 0 & i \end{pmatrix},\qquad
T = \begin{pmatrix} 1 & 0 \\ 0 & e^{i\pi/4} \end{pmatrix},\qquad
\mathrm{CNOT} = \begin{pmatrix} 1&0&0&0 \\ 0&1&0&0 \\ 0&0&0&1 \\ 0&0&1&0 \end{pmatrix}.
```

The CNOT is written with the first qubit as control, in the basis
$\lvert 00\rangle, \lvert 01\rangle, \lvert 10\rangle, \lvert 11\rangle$: it
leaves $\lvert 00\rangle$ and $\lvert 01\rangle$ unchanged and swaps
$\lvert 10\rangle$ with $\lvert 11\rangle$.

**Checking that H is unitary.** H is real and symmetric, so $H^\dagger = H$,
and

```math
H^\dagger H = H^2 = \frac{1}{2}\begin{pmatrix} 1+1 & 1-1 \\ 1-1 & 1+1 \end{pmatrix}
= \begin{pmatrix} 1 & 0 \\ 0 & 1 \end{pmatrix} = I .
```

Applying H twice returns the initial state. The same holds for X, Y, Z and
CNOT: each one is its own inverse.

## 5. Measurement

Measuring in the computational basis gives outcome $x$ with the probability
set by the **Born rule**:

$$
P(x) = \lvert\langle x \vert \psi\rangle\rvert^2 = \lvert c_x\rvert^2 .
$$

Measurement is **destructive**: after outcome $x$, the state **collapses** to
$\lvert x\rangle$ and the other amplitudes are lost. That is why a single shot
does not reveal the probabilities. The experiment is prepared and measured
many times, and the frequencies estimate $P(x)$.

With $N$ shots and a true probability $p$, the count of an outcome follows a
binomial distribution. Its standard deviation is $\sqrt{N p (1-p)}$. For
$N = 1024$ and $p = 1/2$:

$$
\sqrt{1024 \cdot \tfrac{1}{2} \cdot \tfrac{1}{2}} = 16 ,
$$

so about $512 \pm 16$ counts are expected, roughly between 48 % and 52 %.
That is why the exam asks for P(00) ≈ 50 % and not exactly 50 %.

## 6. Entanglement and Bell states

A two-qubit state is **entangled** when it cannot be written as the tensor
product of two one-qubit states. The four **Bell states** are the maximal
examples:

$$
\lvert\Phi^\pm\rangle = \frac{\lvert 00\rangle \pm \lvert 11\rangle}{\sqrt{2}},\qquad
\lvert\Psi^\pm\rangle = \frac{\lvert 01\rangle \pm \lvert 10\rangle}{\sqrt{2}} .
$$

**$\lvert\Phi^+\rangle$ is not a product.** If it were, section 3 would
require $ac = 1/\sqrt{2}$, $ad = 0$, $bc = 0$ and $bd = 1/\sqrt{2}$. From
$ad = 0$, either $a = 0$ (and then $ac = 0$) or $d = 0$ (and then $bd = 0$).
Both cases contradict the conditions. No pair of independent qubits gives
that state.

Physically, the two outcomes always agree when measured (`00` or `11`), even
though each one alone is completely random. That correlation cannot send
information: neither side can choose which outcome the other one gets.

## 7. Deriving |Φ⁺⟩ step by step

The circuit starts in $\lvert 00\rangle$, applies H to qubit 0 and then a
CNOT with qubit 0 as control and qubit 1 as target:

$$
\lvert\Phi^+\rangle = \mathrm{CNOT}\,(H \otimes I)\,\lvert 00\rangle .
$$

**Step 1, Hadamard on qubit 0:**

$$
(H \otimes I)\lvert 00\rangle = H\lvert 0\rangle \otimes \lvert 0\rangle
= \frac{\lvert 0\rangle + \lvert 1\rangle}{\sqrt{2}} \otimes \lvert 0\rangle
= \frac{\lvert 00\rangle + \lvert 10\rangle}{\sqrt{2}} .
$$

**Step 2, CNOT:** $\lvert 00\rangle$ is unchanged, because the control is 0,
and $\lvert 10\rangle$ becomes $\lvert 11\rangle$, because the control is 1:

$$
\mathrm{CNOT}\,\frac{\lvert 00\rangle + \lvert 10\rangle}{\sqrt{2}}
= \frac{\lvert 00\rangle + \lvert 11\rangle}{\sqrt{2}} = \lvert\Phi^+\rangle .
$$

**The same computation with matrices,** in the basis
$(\lvert 00\rangle, \lvert 01\rangle, \lvert 10\rangle, \lvert 11\rangle)$:

```math
H \otimes I = \frac{1}{\sqrt{2}}
\begin{pmatrix} 1&0&1&0 \\ 0&1&0&1 \\ 1&0&-1&0 \\ 0&1&0&-1 \end{pmatrix},
\qquad
(H \otimes I)\begin{pmatrix} 1\\ 0\\ 0\\ 0 \end{pmatrix} = \frac{1}{\sqrt{2}}\begin{pmatrix} 1\\ 0\\ 1\\ 0 \end{pmatrix},
\qquad
\mathrm{CNOT}\,\frac{1}{\sqrt{2}}\begin{pmatrix} 1\\ 0\\ 1\\ 0 \end{pmatrix} = \frac{1}{\sqrt{2}}\begin{pmatrix} 1\\ 0\\ 0\\ 1 \end{pmatrix}.
```

**Probabilities,** by the Born rule:

| Outcome | Amplitude | Probability |
|---|---|---|
| `00` | $1/\sqrt{2}$ | 1/2 |
| `01` | 0 | 0 |
| `10` | 0 | 0 |
| `11` | $1/\sqrt{2}$ | 1/2 |

`01` and `10` have an amplitude of exactly 0: in an ideal simulation they
never appear, however many shots are taken. On a real processor a few do
appear, because of the gate and readout errors described in the
[hardware chapter](HARDWARE_EN.md).

## 8. From the circuit to the script

Each step of the derivation is a line of `cuantica/bell.py`:

| Step | Qiskit | What it does |
|---|---|---|
| Initial state | `QuantumCircuit(2, 2)` | Two qubits in $\lvert 0\rangle$ and two classical bits for the results |
| Step 1 | `qc.h(0)` | Hadamard on qubit 0 |
| Step 2 | `qc.cx(0, 1)` | CNOT, with qubit 0 as control |
| Barrier | `qc.barrier()` | Separates preparation from measurement. It is not a physical operation: it keeps the compiler from mixing both parts and tidies the drawing |
| Measurement | `qc.measure([0, 1], [0, 1])` | Measures each qubit into its classical bit |
| 1024 shots | `AerSimulator()` with `shots=1024` | Repeats the experiment 1024 times on an ideal simulator |

The expected result is about 512 counts of `00`, about 512 of `11` and none
of `01` or `10`. With a fixed seed the counts are always the same, so the
module's automated test can check them.

## 9. Sources

- M. A. Nielsen and I. L. Chuang, *Quantum Computation and Quantum
  Information*, 10th anniversary edition, Cambridge University Press, 2010.
  Chapters 1, 2 and 4: qubits, postulates, gates and measurement.
- Qiskit documentation (IBM Quantum): `QuantumCircuit`, `AerSimulator`, the
  bit order of results, and circuit and histogram visualization.
- SIS-131 Final Exam statement (§5): the required fundamentals and script.
