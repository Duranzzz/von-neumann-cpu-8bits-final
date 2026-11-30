# Computación cuántica · Teoría

**Español** · [English](TEORIA_EN.md)

Este capítulo forma parte del módulo cuántico del equipo «En mi compu sí le
daba», junto al [capítulo de hardware](HARDWARE.md) y al script de Qiskit
`cuantica/bell.py`. Explica, con su matemática, todo lo que ese script hace:
preparar el estado de Bell $\lvert\Phi^+\rangle$ con una compuerta H y una
CNOT, medir los dos qubits y repetir el experimento 1024 veces.

## Contenido

1. [Del bit al qubit](#1-del-bit-al-qubit)
2. [La esfera de Bloch](#2-la-esfera-de-bloch)
3. [Varios qubits: 2ⁿ amplitudes](#3-varios-qubits-2ⁿ-amplitudes)
4. [Compuertas cuánticas](#4-compuertas-cuánticas)
5. [Medición](#5-medición)
6. [Entrelazamiento y estados de Bell](#6-entrelazamiento-y-estados-de-bell)
7. [Derivación de |Φ⁺⟩ paso a paso](#7-derivación-de-φ-paso-a-paso)
8. [Del circuito al script](#8-del-circuito-al-script)
9. [Fuentes](#9-fuentes)

## 1. Del bit al qubit

Un bit clásico, como cada bit de los registros AX–DX del simulador, vale 0 o
1. Un **qubit** es un sistema cuántico de dos niveles. Su estado es un vector
unitario de $\mathbb{C}^2$:

$$
\lvert\psi\rangle = \alpha\lvert 0\rangle + \beta\lvert 1\rangle,
\qquad \alpha, \beta \in \mathbb{C}, \qquad \lvert\alpha\rvert^2 + \lvert\beta\rvert^2 = 1
$$

con la **base computacional**

```math
\lvert 0\rangle = \begin{pmatrix} 1 \\ 0 \end{pmatrix}, \qquad
\lvert 1\rangle = \begin{pmatrix} 0 \\ 1 \end{pmatrix}.
```

Las amplitudes $\alpha$ y $\beta$ no se observan directamente. Al medir se
obtiene 0 con probabilidad $\lvert\alpha\rvert^2$ y 1 con probabilidad
$\lvert\beta\rvert^2$ (apartado 5). Un qubit con $\alpha$ y $\beta$ distintos
de cero está en **superposición**: no es «0 y 1 a la vez» en sentido clásico,
sino un vector que todavía no ha dado un resultado.

## 2. La esfera de Bloch

Como $\lvert\alpha\rvert^2 + \lvert\beta\rvert^2 = 1$ y la fase global
$e^{i\gamma}$ no cambia ninguna probabilidad, todo estado de un qubit puede
escribirse con dos ángulos reales:

$$
\lvert\psi\rangle = \cos\frac{\theta}{2}\,\lvert 0\rangle + e^{i\varphi}\sin\frac{\theta}{2}\,\lvert 1\rangle,
\qquad 0 \le \theta \le \pi, \quad 0 \le \varphi < 2\pi .
$$

Cada estado es un punto de la superficie de una esfera de radio 1, con
coordenadas cartesianas
$(\sin\theta\cos\varphi,\ \sin\theta\sin\varphi,\ \cos\theta)$:

- **Polo norte** ($\theta = 0$): $\lvert 0\rangle$. **Polo sur**
  ($\theta = \pi$): $\lvert 1\rangle$.
- **Ecuador, eje x**: $\lvert\pm\rangle = (\lvert 0\rangle \pm \lvert 1\rangle)/\sqrt{2}$.
- **Ecuador, eje y**: $\lvert\pm i\rangle = (\lvert 0\rangle \pm i\lvert 1\rangle)/\sqrt{2}$.

Las compuertas de un qubit son rotaciones de esta esfera: X gira π alrededor
del eje x, Z gira π alrededor del eje z, y H lleva el eje z al eje x.

## 3. Varios qubits: 2ⁿ amplitudes

El estado de dos qubits independientes es el **producto tensorial** de sus
estados:

$$
(a\lvert 0\rangle + b\lvert 1\rangle) \otimes (c\lvert 0\rangle + d\lvert 1\rangle)
= ac\lvert 00\rangle + ad\lvert 01\rangle + bc\lvert 10\rangle + bd\lvert 11\rangle .
$$

En general, $n$ qubits tienen un vector de estado con $2^n$ amplitudes
complejas:

$$
\lvert\psi\rangle = \sum_{x=0}^{2^n-1} c_x \lvert x\rangle, \qquad \sum_x \lvert c_x\rvert^2 = 1 .
$$

Con 2 qubits son 4 amplitudes; con 8 qubits, 256, tantas como bytes tiene la
RAM del simulador, pero aquí son 256 números complejos que evolucionan a la
vez. Ese crecimiento exponencial es la razón por la que simular qubits en una
máquina clásica se vuelve imposible a partir de unas pocas decenas.

**Orden de los bits en Qiskit.** En este capítulo se escribe
$\lvert q_0\, q_1\rangle$, con el qubit 0 a la izquierda, como en los libros.
Qiskit imprime los resultados al revés, $q_1 q_0$: el qubit 0 es el bit de la
derecha. En el estado de Bell no hay confusión posible, porque sus dos
resultados, `00` y `11`, se leen igual en los dos órdenes.

## 4. Compuertas cuánticas

Una compuerta de $n$ qubits es una matriz **unitaria** $U$ de
$2^n \times 2^n$:

$$
U^\dagger U = U U^\dagger = I .
$$

Por eso toda compuerta es **reversible**: $U^\dagger$ la deshace y no se
pierde información. Es una diferencia con la ALU del simulador, donde
`AND AX, BX` no permite recuperar el valor anterior de AX.

| Compuerta | Efecto | Equivale a |
|---|---|---|
| X (Pauli-X) | $\lvert 0\rangle \leftrightarrow \lvert 1\rangle$ | NOT cuántico; giro de π en x |
| Y (Pauli-Y) | $\lvert 0\rangle \to i\lvert 1\rangle$, $\lvert 1\rangle \to -i\lvert 0\rangle$ | Giro de π en y |
| Z (Pauli-Z) | $\lvert 1\rangle \to -\lvert 1\rangle$ | Cambio de fase; giro de π en z |
| H (Hadamard) | $\lvert 0\rangle \to \lvert +\rangle$, $\lvert 1\rangle \to \lvert -\rangle$ | Crea superposición |
| S | $\lvert 1\rangle \to i\lvert 1\rangle$ | $S^2 = Z$ |
| T | $\lvert 1\rangle \to e^{i\pi/4}\lvert 1\rangle$ | $T^2 = S$ |
| CNOT | Invierte el objetivo si el control es 1 | XOR reversible |

Sus matrices, en la base computacional:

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

La CNOT está escrita con el primer qubit como control, en la base
$\lvert 00\rangle, \lvert 01\rangle, \lvert 10\rangle, \lvert 11\rangle$:
deja igual $\lvert 00\rangle$ y $\lvert 01\rangle$ e intercambia
$\lvert 10\rangle$ con $\lvert 11\rangle$.

**Comprobación de que H es unitaria.** H es real y simétrica, así que
$H^\dagger = H$, y

```math
H^\dagger H = H^2 = \frac{1}{2}\begin{pmatrix} 1+1 & 1-1 \\ 1-1 & 1+1 \end{pmatrix}
= \begin{pmatrix} 1 & 0 \\ 0 & 1 \end{pmatrix} = I .
```

Aplicar H dos veces devuelve el estado inicial. Lo mismo vale para X, Y, Z y
CNOT: todas son su propia inversa.

## 5. Medición

Medir en la base computacional da el resultado $x$ con la probabilidad que
dicta la **regla de Born**:

$$
P(x) = \lvert\langle x \vert \psi\rangle\rvert^2 = \lvert c_x\rvert^2 .
$$

La medición es **destructiva**: tras obtener $x$, el estado **colapsa** a
$\lvert x\rangle$ y las demás amplitudes se pierden. Por eso un solo disparo
(*shot*) no revela las probabilidades. El experimento se prepara y se mide
muchas veces, y las frecuencias estiman $P(x)$.

Con $N$ disparos y una probabilidad real $p$, la cuenta de un resultado sigue
una distribución binomial. Su desviación típica es $\sqrt{N p (1-p)}$. Para
$N = 1024$ y $p = 1/2$:

$$
\sqrt{1024 \cdot \tfrac{1}{2} \cdot \tfrac{1}{2}} = 16 ,
$$

así que lo esperable son unas $512 \pm 16$ cuentas, entre el 48 % y el 52 %
aproximadamente. Por eso el enunciado pide P(00) ≈ 50 % y no exactamente 50 %.

## 6. Entrelazamiento y estados de Bell

Un estado de dos qubits está **entrelazado** si no se puede escribir como el
producto tensorial de dos estados de un qubit. Los cuatro **estados de Bell**
son los ejemplos máximos:

$$
\lvert\Phi^\pm\rangle = \frac{\lvert 00\rangle \pm \lvert 11\rangle}{\sqrt{2}},\qquad
\lvert\Psi^\pm\rangle = \frac{\lvert 01\rangle \pm \lvert 10\rangle}{\sqrt{2}} .
$$

**$\lvert\Phi^+\rangle$ no es un producto.** Si lo fuera, por el apartado 3
habría que tener $ac = 1/\sqrt{2}$, $ad = 0$, $bc = 0$ y $bd = 1/\sqrt{2}$. De
$ad = 0$, o $a = 0$ (y entonces $ac = 0$) o $d = 0$ (y entonces $bd = 0$). Las
dos salidas contradicen las condiciones. Ningún par de qubits independientes
da ese estado.

La consecuencia física es que, al medir, los dos resultados siempre coinciden
(`00` o `11`), aunque cada uno por separado es completamente aleatorio. Esa
correlación no permite enviar información: ninguno de los dos puede elegir
qué resultado obtiene el otro.

## 7. Derivación de |Φ⁺⟩ paso a paso

El circuito empieza en $\lvert 00\rangle$, aplica H al qubit 0 y después una
CNOT con el qubit 0 como control y el qubit 1 como objetivo:

$$
\lvert\Phi^+\rangle = \mathrm{CNOT}\,(H \otimes I)\,\lvert 00\rangle .
$$

**Paso 1, Hadamard en el qubit 0:**

$$
(H \otimes I)\lvert 00\rangle = H\lvert 0\rangle \otimes \lvert 0\rangle
= \frac{\lvert 0\rangle + \lvert 1\rangle}{\sqrt{2}} \otimes \lvert 0\rangle
= \frac{\lvert 00\rangle + \lvert 10\rangle}{\sqrt{2}} .
$$

**Paso 2, CNOT:** $\lvert 00\rangle$ no cambia, porque el control vale 0, y
$\lvert 10\rangle$ pasa a $\lvert 11\rangle$, porque el control vale 1:

$$
\mathrm{CNOT}\,\frac{\lvert 00\rangle + \lvert 10\rangle}{\sqrt{2}}
= \frac{\lvert 00\rangle + \lvert 11\rangle}{\sqrt{2}} = \lvert\Phi^+\rangle .
$$

**La misma cuenta con matrices,** en la base
$(\lvert 00\rangle, \lvert 01\rangle, \lvert 10\rangle, \lvert 11\rangle)$:

```math
H \otimes I = \frac{1}{\sqrt{2}}
\begin{pmatrix} 1&0&1&0 \\ 0&1&0&1 \\ 1&0&-1&0 \\ 0&1&0&-1 \end{pmatrix},
\qquad
(H \otimes I)\begin{pmatrix} 1\\ 0\\ 0\\ 0 \end{pmatrix} = \frac{1}{\sqrt{2}}\begin{pmatrix} 1\\ 0\\ 1\\ 0 \end{pmatrix},
\qquad
\mathrm{CNOT}\,\frac{1}{\sqrt{2}}\begin{pmatrix} 1\\ 0\\ 1\\ 0 \end{pmatrix} = \frac{1}{\sqrt{2}}\begin{pmatrix} 1\\ 0\\ 0\\ 1 \end{pmatrix}.
```

**Probabilidades,** por la regla de Born:

| Resultado | Amplitud | Probabilidad |
|---|---|---|
| `00` | $1/\sqrt{2}$ | 1/2 |
| `01` | 0 | 0 |
| `10` | 0 | 0 |
| `11` | $1/\sqrt{2}$ | 1/2 |

`01` y `10` tienen amplitud exactamente 0: en una simulación ideal no
aparecen nunca, por muchos disparos que se hagan. En un procesador real sí
aparecen unos pocos, por los errores de compuerta y de lectura que explica el
[capítulo de hardware](HARDWARE.md).

## 8. Del circuito al script

Cada paso de la derivación es una línea de `cuantica/bell.py`:

| Paso | Qiskit | Qué hace |
|---|---|---|
| Estado inicial | `QuantumCircuit(2, 2)` | Dos qubits en $\lvert 0\rangle$ y dos bits clásicos para los resultados |
| Paso 1 | `qc.h(0)` | Hadamard en el qubit 0 |
| Paso 2 | `qc.cx(0, 1)` | CNOT, con el qubit 0 como control |
| Barrera | `qc.barrier()` | Separa la preparación de la medición. No es una operación física: evita que el compilador mezcle las dos partes y ordena el dibujo |
| Medición | `qc.measure([0, 1], [0, 1])` | Mide cada qubit y guarda el resultado en su bit clásico |
| 1024 disparos | `AerSimulator()` con `shots=1024` | Repite el experimento 1024 veces en un simulador ideal |

El resultado esperado son unas 512 cuentas de `00`, unas 512 de `11` y
ninguna de `01` ni de `10`. Con una semilla fija, la cuenta es siempre la
misma y la prueba automática del módulo puede comprobarla.

## 9. Fuentes

- M. A. Nielsen e I. L. Chuang, *Quantum Computation and Quantum
  Information*, edición del décimo aniversario, Cambridge University Press,
  2010. Capítulos 1, 2 y 4: qubits, postulados, compuertas y medición.
- Documentación de Qiskit (IBM Quantum): `QuantumCircuit`, `AerSimulator`,
  el orden de los bits en los resultados y la visualización de circuitos e
  histogramas.
- Enunciado del Examen Final de SIS-131 (§5): los fundamentos y el script
  que se piden.
