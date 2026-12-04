# Guion · Par 8 · Teoría

## Datos

| Campo | Valor |
|---|---|
| Par y entrada | `8` · `teoria` |
| Tarjeta | EF-48 ([#175](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/issues/175)) |
| Expositor | Belén Mejía Medina (`belenmejia07`) |
| Título en español | Qubits, entrelazamiento y el hardware que los sostiene |
| Título en inglés | Qubits, entanglement and the hardware behind them |
| Duración objetivo | 4:30 (máximo 5:00 en el corte final) |
| Lo que se ve | Las 7 diapositivas de [`teoria.diapositivas.html`](teoria.diapositivas.html), a pantalla completa |
| Cámara | Arriba a la derecha, dentro del recuadro que marca la tecla **C** |
| Preparado antes de grabar | Las diapositivas abiertas en la 1 (portada), con **F** para la pantalla completa |

## Objetivo

Quien mire el video entiende qué es un qubit y la superposición, qué hacen
X, H y CNOT, cómo se obtiene el estado de Bell y por qué está entrelazado,
qué da la medición, y qué hardware y qué temperatura hacen falta.

## Material

| Diapositiva | Enlace | Qué muestra |
|---|---|---|
| 1 | [`#1`](teoria.diapositivas.html#1) | Portada ES/EN |
| 2 | [`#2`](teoria.diapositivas.html#2) | El qubit, la esfera de Bloch y la superposición |
| 3 | [`#3`](teoria.diapositivas.html#3) | Las matrices de X, H y CNOT |
| 4 | [`#4`](teoria.diapositivas.html#4) | La derivación de \|Φ⁺⟩ en dos pasos |
| 5 | [`#5`](teoria.diapositivas.html#5) | La regla de Born y lo esperado con 1024 disparos |
| 6 | [`#6`](teoria.diapositivas.html#6) | Transmones, iones, T₁ y T₂, y el refrigerador de dilución |
| 7 | [`#7`](teoria.diapositivas.html#7) | La arquitectura híbrida y la comparación con el simulador |

Todo sale de los capítulos del módulo: [teoría](../../docs/cuantica/TEORIA.md)
(§1, §4, §6 y §7) y [hardware](../../docs/cuantica/HARDWARE.md) (§2 a §7).

## Guion

| Tiempo | Qué se ve | Texto literal | Acción |
|---|---|---|---|
| 0:00–0:14 | Diapositiva 1: portada | Hola, soy Belén Mejía, del equipo «En mi compu sí le daba». En esta cápsula vemos qué es un qubit, cómo se entrelazan dos qubits y qué hardware hace falta para lograrlo. | Mirar a cámara. La portada queda al menos 3 s. |
| 0:14–0:55 | Diapositiva 2: el qubit | Un bit clásico, como los de los registros de nuestro simulador, vale cero o uno. Un qubit es distinto: su estado es un vector con dos amplitudes complejas, alfa y beta, cuyos cuadrados suman uno. Se puede dibujar como un punto en la esfera de Bloch: el polo norte es cero, el polo sur es uno, y cualquier otro punto es una superposición. Ojo: superposición no es «cero y uno a la vez» en sentido clásico; es un estado que todavía no dio un resultado. Y con n qubits hay dos a la n amplitudes. | → al empezar. Señalar los polos, el vector y la fórmula. |
| 0:55–1:40 | Diapositiva 3: compuertas | Las compuertas cuánticas son matrices unitarias, y por eso todas se pueden deshacer, a diferencia de un AND de la ALU, que pierde información. La X de Pauli es el NOT cuántico: cambia cero por uno. La Hadamard crea superposición: lleva el cero a una mezcla igual de cero y uno. Y la CNOT actúa sobre dos qubits: invierte el segundo solo si el primero vale uno. | → al empezar. Señalar las tres matrices y el recuadro final. |
| 1:40–2:25 | Diapositiva 4: Bell | Con esas dos compuertas preparamos el estado de Bell. Empezamos en cero cero. Primero, Hadamard en el primer qubit: queda cero cero más uno cero, dividido entre raíz de dos. Después, la CNOT: el término cero cero no cambia, porque el control vale cero, y el uno cero pasa a uno uno. Resultado: cero cero más uno uno, sobre raíz de dos. Este estado está entrelazado: no se puede escribir como dos qubits independientes. Al medirlos, los dos dan siempre lo mismo. | → al empezar. Señalar la fórmula de arriba, el paso 1 y el paso 2. |
| 2:25–3:05 | Diapositiva 5: medir | Y al medir, ¿qué sale? La regla de Born dice que la probabilidad es la amplitud al cuadrado: un medio para cero cero, un medio para uno uno, y cero para cero uno y uno cero. Medir destruye la superposición, así que un solo disparo da cero cero o uno uno, al azar. Por eso se repite: con 1024 disparos esperamos 512 de cada uno, con una desviación típica de 16. | → al empezar. Señalar las filas resaltadas y la línea de los 1024 disparos. |
| 3:05–3:50 | Diapositiva 6: hardware | Construir un qubit real es difícil. Los transmones son circuitos superconductores controlados con microondas; los iones atrapados son átomos suspendidos en vacío y controlados con láser. Ninguno está aislado del todo: la decoherencia les hace perder energía, en un tiempo T1, y fase, en T2. Por eso los transmones trabajan a 10 o 15 milikelvin, dentro de un refrigerador de dilución: a esa temperatura casi ningún qubit se excita por el calor. | → al empezar. Señalar los tres paneles y el de la refrigeración. |
| 3:50–4:30 | Diapositiva 7: arquitectura híbrida | Y una QPU no trabaja sola: una CPU clásica, una máquina Von Neumann como la de nuestro simulador, convierte el circuito en pulsos, los envía, lee los resultados y repite los disparos. En resumen: un qubit es un vector, H y CNOT crean el entrelazamiento, y medir convierte amplitudes en estadística. En la práctica lo ejecutamos con Qiskit. Gracias por ver. | → al empezar. Señalar los tres pasos y la tabla. Mirar a cámara al final. |

## Antes de grabar

- [ ] El texto leído en voz alta cabe en 4:30 (cronometrar un ensayo).
- [ ] La cámara está arriba a la derecha, dentro del recuadro de la tecla **C**, y la tecla **C** volvió a ocultarlo.
- [ ] Las diapositivas están a pantalla completa (**F**) y en la 1.
- [ ] Las notificaciones del sistema están desactivadas (lista de la [guía](../GUIA-GRABACION.md#2-lista-corta-antes-de-cada-toma)).

## Después de grabar

- [ ] El corte final dura 5:00 o menos; anotar los segundos para `duracion_s`.
- [ ] Los subtítulos se hacen sobre el corte final ([guía de las cápsulas](../README.md#4-flujo-de-una-cápsula), pasos 4 a 9).
