# Computación cuántica · Hardware y arquitectura híbrida

**Español** · [English](HARDWARE_EN.md)

Este capítulo forma parte del módulo cuántico del equipo «En mi compu sí le
daba», junto al [capítulo de teoría](TEORIA.md) y al script de Qiskit
`cuantica/bell.py`. La teoría trata los qubits como vectores ideales. Aquí se
ve cómo se construyen, por qué duran poco, por qué hay que enfriarlos casi al
cero absoluto y cómo un computador clásico los gobierna. Al final se comparan
con nuestro simulador Von Neumann.

## Contenido

1. [Qué necesita un qubit físico](#1-qué-necesita-un-qubit-físico)
2. [Transmones superconductores](#2-transmones-superconductores)
3. [Iones atrapados](#3-iones-atrapados)
4. [Coherencia: T₁, T₂ y decoherencia](#4-coherencia-t₁-t₂-y-decoherencia)
5. [Refrigeración criogénica por dilución](#5-refrigeración-criogénica-por-dilución)
6. [Arquitectura híbrida: CPU anfitriona y QPU](#6-arquitectura-híbrida-cpu-anfitriona-y-qpu)
7. [Comparativa con nuestro simulador Von Neumann](#7-comparativa-con-nuestro-simulador-von-neumann)
8. [Fuentes](#8-fuentes)

## 1. Qué necesita un qubit físico

Los criterios de DiVincenzo (2000) resumen lo que debe ofrecer una tecnología
para servir como computador cuántico:

1. Qubits bien definidos y en número creciente.
2. Poder inicializarlos en un estado conocido, como $\lvert 0\rangle$.
3. Tiempos de coherencia mucho más largos que la duración de una compuerta.
4. Un conjunto universal de compuertas: las de un qubit y al menos una de dos,
   como CNOT.
5. Medir cada qubit.

Las dos tecnologías más maduras, los transmones superconductores y los iones
atrapados, los cumplen de formas casi opuestas.

## 2. Transmones superconductores

- **Qué son.** Un transmón es un circuito eléctrico: un condensador en
  paralelo con una **unión Josephson**, dos capas de aluminio
  superconductor separadas por un aislante de nanómetros. La unión hace que
  los niveles de energía no estén igualmente espaciados. Por eso los dos
  primeros, $\lvert 0\rangle$ y $\lvert 1\rangle$, se pueden controlar sin
  excitar el tercero.
- **Cómo se controlan.** Con pulsos de microondas de unos 4 a 8 GHz, que
  duran decenas de nanosegundos. La forma, la fase y la duración del pulso
  deciden la rotación en la esfera de Bloch.
- **Cómo se leen.** Cada qubit se acopla a un resonador. La frecuencia del
  resonador cambia un poco según el estado del qubit, así que un pulso de
  lectura revela el resultado sin tocar directamente el qubit (lectura
  dispersiva).
- **Ventajas:** se fabrican con litografía, como un chip, y las compuertas son
  muy rápidas.
- **Limitaciones:** coherencia corta, conectividad solo con los vecinos del
  chip, y la necesidad de operar a unos 10–15 mK.

## 3. Iones atrapados

- **Qué son.** Átomos ionizados, por ejemplo ¹⁷¹Yb⁺ o ⁴⁰Ca⁺, suspendidos en
  vacío por campos eléctricos (trampa de Paul) y alineados en una cadena. El
  qubit son dos niveles de energía del propio ion. Todos los iones de una
  especie son idénticos: no hay variaciones de fabricación.
- **Cómo se controlan.** Con láseres o microondas. Las compuertas de dos
  qubits usan las vibraciones compartidas de la cadena, por ejemplo la
  compuerta de Mølmer–Sørensen.
- **Cómo se leen.** Por fluorescencia: con un láser, el ion en un estado
  brilla y en el otro queda oscuro, y una cámara lo detecta.
- **Ventajas:** coherencia muy larga, fidelidades altas y conectividad de
  todos con todos dentro de la cadena.
- **Limitaciones:** compuertas más lentas (microsegundos) y dificultad para
  escalar a cadenas largas. La trampa necesita ultra alto vacío, y los iones
  se enfrían con láser; no hace falta un refrigerador de dilución.

### Comparación

Órdenes de magnitud típicos, según las revisiones de la sección 8. Cada
equipo concreto puede estar por encima o por debajo.

| | Transmones | Iones atrapados |
|---|---|---|
| Qubit físico | Circuito superconductor con unión Josephson | Niveles de energía de un ion |
| Control | Pulsos de microondas (4–8 GHz) | Láseres o microondas |
| Compuerta de 1 qubit | Decenas de ns | Microsegundos |
| Compuerta de 2 qubits | Decenas a cientos de ns | Decenas a cientos de μs |
| Coherencia (T₂) | Decenas a cientos de μs | Segundos o más |
| Conectividad | Vecinos del chip | Todos con todos en la cadena |
| Temperatura de trabajo | 10–15 mK (dilución) | Trampa en ultra alto vacío; iones enfriados con láser |
| Escalado | Litografía: muchos qubits por chip | Cadenas largas difíciles; módulos enlazados |

Lo que cuenta no es solo la coherencia ni solo la velocidad, sino **cuántas
compuertas caben antes de perder la información**: aproximadamente
$T_2 / t_{\text{compuerta}}$. En las dos tecnologías esa cifra ronda los miles
a cientos de miles.

## 4. Coherencia: T₁, T₂ y decoherencia

Un qubit real no está aislado: interactúa con su entorno, y eso degrada su
estado. A ese proceso se le llama **decoherencia**. Se mide con dos tiempos:

- **$T_1$, relajación de energía.** Un qubit en $\lvert 1\rangle$ cae
  espontáneamente a $\lvert 0\rangle$ cediendo energía al entorno. La
  probabilidad de seguir en $\lvert 1\rangle$ decae como $e^{-t/T_1}$.
- **$T_2$, pérdida de fase.** Una superposición
  $(\lvert 0\rangle + e^{i\varphi}\lvert 1\rangle)/\sqrt{2}$ va perdiendo la
  información de su fase $\varphi$ por fluctuaciones del entorno. En la esfera
  de Bloch, el vector se encoge hacia el eje z. Siempre se cumple
  $T_2 \le 2T_1$.

**Fuentes de decoherencia** en los transmones: defectos microscópicos en los
materiales, fotones térmicos en los cables, ruido de flujo magnético y
cuasipartículas. En los iones: ruido de los láseres y de los campos
magnéticos, y el calentamiento del movimiento de la cadena.

**Consecuencias.** El circuito tiene que terminar antes de que la información
se degrade. Los procesadores actuales tienen errores del orden de
$10^{-3}$ por compuerta. Por eso en un procesador real aparecen unas pocas
cuentas de `01` y `10` en el experimento de Bell, que en la simulación ideal
no existen. Para circuitos largos hará falta **corrección de errores
cuánticos**: codificar un qubit lógico en muchos qubits físicos.

## 5. Refrigeración criogénica por dilución

Un transmón de 5 GHz necesita una temperatura a la que la energía térmica sea
mucho menor que la energía de su transición. La comparación es el cociente
$hf / k_B T$:

$$
\frac{hf}{k_B T} = \frac{(6{,}626\times10^{-34}\ \mathrm{J\,s})(5\times10^{9}\ \mathrm{Hz})}{(1{,}381\times10^{-23}\ \mathrm{J/K})(0{,}010\ \mathrm{K})} \approx 24 .
$$

A 10 mK la fracción de qubits excitados por el calor es del orden de
$e^{-24} \approx 4\times10^{-11}$, prácticamente nula. A 4 K, la temperatura
del helio líquido, el cociente sería de 0,06 y el qubit estaría casi al azar
entre 0 y 1. Por eso no basta con helio líquido.

Un **refrigerador de dilución** llega a 10–15 mK mezclando dos isótopos de
helio, ³He y ⁴He. El ³He, al pasar de una fase concentrada a una diluida,
absorbe calor de forma continua. El aparato es un cilindro con placas a
temperaturas cada vez más bajas:

| Etapa | Temperatura aproximada | Qué hay |
|---|---|---|
| Primera etapa del pulse tube | ~50 K | Filtros y anclaje de cables |
| Segunda etapa del pulse tube | ~4 K | Amplificadores HEMT de lectura |
| Still | ~1 K | Destilación del ³He |
| Placa fría | ~100 mK | Atenuadores |
| Cámara de mezcla | 10–15 mK | El chip de qubits y los amplificadores paramétricos |

Las líneas que bajan hasta el chip llevan **atenuadores** en cada etapa. Así
el ruido térmico de la electrónica a temperatura ambiente no llega a los
qubits.

## 6. Arquitectura híbrida: CPU anfitriona y QPU

Un procesador cuántico (QPU) no funciona solo. Es un **coprocesador** que
gobierna un computador clásico, y todo lo que no son las compuertas es
trabajo clásico:

1. **La CPU anfitriona,** un computador Von Neumann normal, recibe el
   circuito, por ejemplo el de `bell.py`. Lo **transpila** a las compuertas
   nativas del equipo y a su conectividad, y lo convierte en un **programa de
   pulsos**.
2. **La electrónica de control** a temperatura ambiente (FPGA, convertidores
   digital-analógicos y mezcladores) genera los pulsos de microondas con la
   forma y el instante exactos.
3. **Los pulsos bajan** por los cables coaxiales del refrigerador hasta la
   QPU, a 10–15 mK, y ejecutan las compuertas.
4. **La lectura sube** amplificada. Un convertidor analógico-digital y la
   FPGA la convierten en bits.
5. **La CPU repite** el ciclo los 1024 disparos y arma el histograma.

```mermaid
flowchart LR
    subgraph Ambiente["Temperatura ambiente"]
        CPU["CPU anfitriona<br/>transpila el circuito"] --> CTRL["Electrónica de control<br/>FPGA · DAC · mezcladores"]
        ADC["ADC + FPGA<br/>pulso → bit"] --> CPU
    end
    subgraph Criostato["Refrigerador de dilución"]
        ATT["Atenuadores y filtros<br/>50 K → 10 mK"] --> QPU["QPU · 10–15 mK<br/>qubits + resonadores"]
        QPU --> AMP["Amplificadores<br/>paramétrico (10 mK) · HEMT (4 K)"]
    end
    CTRL -- "pulsos de microondas" --> ATT
    AMP -- "señal de lectura" --> ADC
    CPU --> HIST["Histograma<br/>1024 disparos"]
```

Cuando un circuito necesita decidir según una medición intermedia, la vuelta
QPU → FPGA → QPU tiene que caber en el tiempo de coherencia. Por eso esa
lógica corre en la FPGA, cerca del criostato, y no en la CPU.

## 7. Comparativa con nuestro simulador Von Neumann

Nuestro simulador modela una CPU clásica de 8 bits. La tabla la compara
componente por componente con una QPU, usando los nombres del mapa del libro:

| Aspecto | Simulador Von Neumann (Excel) | QPU |
|---|---|---|
| Unidad de información | Bit: 8 por registro (AX, BX, CX, DX) | Qubit: dos amplitudes complejas |
| Estado | Determinista: cada bit vale 0 o 1 | $2^n$ amplitudes en superposición |
| Leer un dato | El MDR lee la RAM sin alterarla | Medir colapsa el estado y destruye la superposición |
| Copiar | `MOV`, `LOAD` y `STORE` copian valores | Teorema de no clonación: no se puede copiar un estado desconocido |
| Programa | Instrucciones en RAM; ciclo Fetch → Decode → Execute → Store con PC e IR | Circuito compilado a pulsos; la QPU no tiene contador de programa ni memoria de programa |
| Control | El Sequencer emite la micro-palabra de 32 bits, una por ciclo de reloj (CLK) | La electrónica de control emite pulsos de microondas con precisión de nanosegundos |
| Operaciones | ALU irreversible: `AND` o `CMP` pierden información | Compuertas unitarias reversibles |
| Memoria | Jerarquía L1I, L1D, L2, RAM de 256 B y swap de 512 B, con MMU | Sin memoria persistente: los qubits se degradan en $T_1$ y $T_2$ |
| Interconexión | Buses de datos, direcciones y control con buffers tri-estado | Acopladores entre qubits vecinos y líneas coaxiales de control y lectura |
| Errores | Ninguno aleatorio: misma entrada, mismo resultado | Errores de aproximadamente $10^{-3}$ por compuerta; hace falta corrección de errores |
| Temperatura | Ambiente | 10–15 mK |

La comparación lleva a la idea central de la arquitectura híbrida. Un
computador cuántico útil es, por ahora, una máquina Von Neumann como la que
simulamos, con una QPU como acelerador para una parte del cálculo. El
programa, el control, la memoria y la interpretación de los resultados
siguen siendo clásicos.

## 8. Fuentes

- D. P. DiVincenzo, «The Physical Implementation of Quantum Computation»,
  *Fortschritte der Physik* 48, 771–783 (2000).
- P. Krantz *et al.*, «A quantum engineer's guide to superconducting
  qubits», *Applied Physics Reviews* 6, 021318 (2019).
- M. Kjaergaard *et al.*, «Superconducting Qubits: Current State of Play»,
  *Annual Review of Condensed Matter Physics* 11, 369–395 (2020).
- C. D. Bruzewicz *et al.*, «Trapped-ion quantum computing: Progress and
  challenges», *Applied Physics Reviews* 6, 021314 (2019).
- M. A. Nielsen e I. L. Chuang, *Quantum Computation and Quantum
  Information*, Cambridge University Press, 2010, capítulo 7.
- Enunciado del Examen Final de SIS-131 (§5): la arquitectura de hardware que
  se pide.
