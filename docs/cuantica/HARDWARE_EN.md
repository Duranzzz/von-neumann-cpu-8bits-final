# Quantum computing · Hardware and hybrid architecture

[Español](HARDWARE.md) · **English**

This chapter belongs to the quantum module of the team «En mi compu sí le
daba», together with the [theory chapter](TEORIA_EN.md) and the Qiskit script
`cuantica/bell.py`. The theory treats qubits as ideal vectors. This chapter
shows how they are built, why they last so little, why they must be cooled
almost to absolute zero and how a classical computer drives them. It ends by
comparing them with our Von Neumann simulator.

## Contents

1. [What a physical qubit needs](#1-what-a-physical-qubit-needs)
2. [Superconducting transmons](#2-superconducting-transmons)
3. [Trapped ions](#3-trapped-ions)
4. [Coherence: T₁, T₂ and decoherence](#4-coherence-t₁-t₂-and-decoherence)
5. [Dilution refrigeration](#5-dilution-refrigeration)
6. [Hybrid architecture: host CPU and QPU](#6-hybrid-architecture-host-cpu-and-qpu)
7. [Comparison with our Von Neumann simulator](#7-comparison-with-our-von-neumann-simulator)
8. [Sources](#8-sources)

## 1. What a physical qubit needs

DiVincenzo's criteria (2000) summarize what a technology must offer to work as
a quantum computer:

1. Well-defined qubits, in a growing number.
2. A way to initialize them in a known state, such as $\lvert 0\rangle$.
3. Coherence times much longer than a gate.
4. A universal set of gates: one-qubit gates and at least one two-qubit gate,
   such as CNOT.
5. A way to measure each qubit.

The two most mature technologies, superconducting transmons and trapped ions,
meet them in almost opposite ways.

## 2. Superconducting transmons

- **What they are.** A transmon is an electrical circuit: a capacitor in
  parallel with a **Josephson junction**, two layers of superconducting
  aluminum separated by an insulator a few nanometers thick. The junction
  makes the energy levels unevenly spaced. That is why the first two,
  $\lvert 0\rangle$ and $\lvert 1\rangle$, can be driven without exciting the
  third.
- **How they are driven.** With microwave pulses of about 4 to 8 GHz that
  last tens of nanoseconds. The shape, phase and duration of the pulse set the
  rotation on the Bloch sphere.
- **How they are read.** Each qubit is coupled to a resonator. The
  resonator's frequency shifts slightly with the qubit's state, so a readout
  pulse reveals the result without driving the qubit directly (dispersive
  readout).
- **Strengths:** they are made with lithography, like a chip, and their gates
  are very fast.
- **Limits:** short coherence, connectivity only to neighbors on the chip,
  and the need to run at about 10–15 mK.

## 3. Trapped ions

- **What they are.** Ionized atoms, such as ¹⁷¹Yb⁺ or ⁴⁰Ca⁺, held in vacuum by
  electric fields (a Paul trap) and lined up in a chain. The qubit is two
  energy levels of the ion itself. Every ion of a species is identical, so
  there is no fabrication variation.
- **How they are driven.** With lasers or microwaves. Two-qubit gates use the
  shared vibrations of the chain, for example the Mølmer–Sørensen gate.
- **How they are read.** By fluorescence: under a laser, an ion in one state
  glows and in the other stays dark, and a camera detects it.
- **Strengths:** very long coherence, high fidelities, and all-to-all
  connectivity within the chain.
- **Limits:** slower gates (microseconds) and the difficulty of scaling to
  long chains. The trap needs ultra-high vacuum, and the ions are cooled by
  laser; no dilution refrigerator is needed.

### Comparison

Typical orders of magnitude, from the reviews in section 8. A given machine
may be above or below them.

| | Transmons | Trapped ions |
|---|---|---|
| Physical qubit | Superconducting circuit with a Josephson junction | Energy levels of an ion |
| Control | Microwave pulses (4–8 GHz) | Lasers or microwaves |
| One-qubit gate | Tens of ns | Microseconds |
| Two-qubit gate | Tens to hundreds of ns | Tens to hundreds of μs |
| Coherence (T₂) | Tens to hundreds of μs | Seconds or more |
| Connectivity | Neighbors on the chip | All-to-all within the chain |
| Operating temperature | 10–15 mK (dilution) | Trap in ultra-high vacuum; ions laser-cooled |
| Scaling | Lithography: many qubits per chip | Long chains are hard; linked modules |

What matters is neither coherence alone nor speed alone, but **how many gates
fit before the information is lost**: roughly $T_2 / t_{\text{gate}}$. For
both technologies that figure is in the thousands to hundreds of thousands.

## 4. Coherence: T₁, T₂ and decoherence

A real qubit is not isolated: it interacts with its environment, and that
degrades its state. This process is called **decoherence**. Two times measure
it:

- **$T_1$, energy relaxation.** A qubit in $\lvert 1\rangle$ falls
  spontaneously to $\lvert 0\rangle$, giving energy to the environment. The
  probability of still being in $\lvert 1\rangle$ decays as $e^{-t/T_1}$.
- **$T_2$, dephasing.** A superposition
  $(\lvert 0\rangle + e^{i\varphi}\lvert 1\rangle)/\sqrt{2}$ gradually loses
  the information of its phase $\varphi$ because of environmental
  fluctuations. On the Bloch sphere, the vector shrinks toward the z axis.
  It always holds that $T_2 \le 2T_1$.

**Sources of decoherence** in transmons: microscopic defects in the
materials, thermal photons in the cables, magnetic flux noise and
quasiparticles. In ions: laser and magnetic field noise, and heating of the
chain's motion.

**Consequences.** The circuit must finish before the information degrades.
Current processors have errors of the order of $10^{-3}$ per gate. That is
why a real processor shows a few counts of `01` and `10` in the Bell
experiment, which do not exist in the ideal simulation. Long circuits will
need **quantum error correction**: encoding one logical qubit in many
physical qubits.

## 5. Dilution refrigeration

A 5 GHz transmon needs a temperature at which thermal energy is much smaller
than the energy of its transition. The comparison is the ratio
$hf / k_B T$:

$$
\frac{hf}{k_B T} = \frac{(6.626\times10^{-34}\ \mathrm{J\,s})(5\times10^{9}\ \mathrm{Hz})}{(1.381\times10^{-23}\ \mathrm{J/K})(0.010\ \mathrm{K})} \approx 24 .
$$

At 10 mK, the fraction of qubits excited by heat is of the order of
$e^{-24} \approx 4\times10^{-11}$, practically zero. At 4 K, the temperature of
liquid helium, the ratio would be 0.06 and the qubit would be almost random
between 0 and 1. That is why liquid helium is not enough.

A **dilution refrigerator** reaches 10–15 mK by mixing two helium isotopes,
³He and ⁴He. As ³He crosses from a concentrated phase into a dilute one, it
absorbs heat continuously. The machine is a cylinder of plates at lower and
lower temperatures:

| Stage | Approximate temperature | What is there |
|---|---|---|
| Pulse tube, first stage | ~50 K | Filters and cable thermalization |
| Pulse tube, second stage | ~4 K | HEMT readout amplifiers |
| Still | ~1 K | ³He distillation |
| Cold plate | ~100 mK | Attenuators |
| Mixing chamber | 10–15 mK | The qubit chip and the parametric amplifiers |

The lines going down to the chip carry **attenuators** at every stage, so the
thermal noise of the room-temperature electronics does not reach the qubits.

## 6. Hybrid architecture: host CPU and QPU

A quantum processor (QPU) does not work alone. It is a **coprocessor** driven
by a classical computer, and everything that is not a gate is classical work:

1. **The host CPU,** an ordinary Von Neumann computer, receives the circuit,
   for example the one in `bell.py`. It **transpiles** it to the machine's
   native gates and connectivity, and turns it into a **pulse schedule**.
2. **The control electronics** at room temperature (FPGAs, digital-to-analog
   converters and mixers) generate the microwave pulses with the exact shape
   and timing.
3. **The pulses travel down** the refrigerator's coaxial cables to the QPU at
   10–15 mK and perform the gates.
4. **The readout travels up,** amplified. An analog-to-digital converter and
   the FPGA turn it into bits.
5. **The CPU repeats** the cycle for the 1024 shots and builds the histogram.

```mermaid
flowchart LR
    subgraph Room["Room temperature"]
        CPU["Host CPU<br/>transpiles the circuit"] --> CTRL["Control electronics<br/>FPGA · DAC · mixers"]
        ADC["ADC + FPGA<br/>pulse → bit"] --> CPU
    end
    subgraph Cryostat["Dilution refrigerator"]
        ATT["Attenuators and filters<br/>50 K → 10 mK"] --> QPU["QPU · 10–15 mK<br/>qubits + resonators"]
        QPU --> AMP["Amplifiers<br/>parametric (10 mK) · HEMT (4 K)"]
    end
    CTRL -- "microwave pulses" --> ATT
    AMP -- "readout signal" --> ADC
    CPU --> HIST["Histogram<br/>1024 shots"]
```

When a circuit has to branch on a mid-circuit measurement, the round trip
QPU → FPGA → QPU must fit in the coherence time. That is why this logic runs
in the FPGA, next to the cryostat, and not in the CPU.

## 7. Comparison with our Von Neumann simulator

Our simulator models a classical 8-bit CPU. The table compares it, component
by component, with a QPU, using the names on the workbook's map:

| Aspect | Von Neumann simulator (Excel) | QPU |
|---|---|---|
| Unit of information | Bit: 8 per register (AX, BX, CX, DX) | Qubit: two complex amplitudes |
| State | Deterministic: each bit is 0 or 1 | $2^n$ amplitudes in superposition |
| Reading a value | The MDR reads RAM without changing it | Measuring collapses the state and destroys the superposition |
| Copying | `MOV`, `LOAD` and `STORE` copy values | No-cloning theorem: an unknown state cannot be copied |
| Program | Instructions in RAM; Fetch → Decode → Execute → Store cycle with PC and IR | Circuit compiled to pulses; the QPU has no program counter or program memory |
| Control | The Sequencer issues the 32-bit control word, one per clock cycle (CLK) | The control electronics issue microwave pulses with nanosecond precision |
| Operations | Irreversible ALU: `AND` or `CMP` lose information | Reversible unitary gates |
| Memory | L1I, L1D, L2, 256 B RAM and 512 B swap, with an MMU | No persistent memory: qubits degrade within $T_1$ and $T_2$ |
| Interconnect | Data, address and control buses with tri-state buffers | Couplers between neighboring qubits, and coaxial control and readout lines |
| Errors | None at random: same input, same result | About $10^{-3}$ per gate; error correction is needed |
| Temperature | Room temperature | 10–15 mK |

The comparison leads to the central idea of the hybrid architecture. A useful
quantum computer is, for now, a Von Neumann machine like the one we simulate,
with a QPU as an accelerator for part of the computation. The program, the
control, the memory and the interpretation of results remain classical.

## 8. Sources

- D. P. DiVincenzo, «The Physical Implementation of Quantum Computation»,
  *Fortschritte der Physik* 48, 771–783 (2000).
- P. Krantz *et al.*, «A quantum engineer's guide to superconducting
  qubits», *Applied Physics Reviews* 6, 021318 (2019).
- M. Kjaergaard *et al.*, «Superconducting Qubits: Current State of Play»,
  *Annual Review of Condensed Matter Physics* 11, 369–395 (2020).
- C. D. Bruzewicz *et al.*, «Trapped-ion quantum computing: Progress and
  challenges», *Applied Physics Reviews* 6, 021314 (2019).
- M. A. Nielsen and I. L. Chuang, *Quantum Computation and Quantum
  Information*, Cambridge University Press, 2010, chapter 7.
- SIS-131 Final Exam statement (§5): the required hardware architecture.
