"""Estado de Bell |Φ⁺⟩ con Qiskit (Examen Final de SIS-131, §5).

Prepara |Φ⁺⟩ = (|00⟩ + |11⟩)/√2 con una Hadamard en el qubit 0 y una CNOT
del qubit 0 al 1, pone una barrera y mide los dos qubits. Después:

1. dibuja el circuito en texto y en PNG;
2. comprueba el vector de estado ideal (antes de medir) contra la
   derivación del capítulo de teoría (docs/cuantica/TEORIA.md, §7);
3. ejecuta 1024 disparos en AerSimulator, con una semilla configurable, e
   imprime las cuentas y los porcentajes;
4. compara cada resultado con la probabilidad de la derivación (1/2, 0, 0,
   1/2) y con la desviación típica de la binomial (16 cuentas en 1024);
5. guarda el histograma en PNG y explica el resultado en español o inglés.

Uso:
    python bell.py                      # 1024 disparos, semilla 2026, en español
    python bell.py --idioma en          # la explicación en inglés
    python bell.py --semilla ninguna    # sin semilla: cada ejecución cambia
    python bell.py --disparos 4096 --salida otra/carpeta

Sale con código 0 si el vector de estado coincide con el ideal y la
ejecución solo da 00 y 11; con 1 si no.
"""

from __future__ import annotations

import argparse
import math
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")  # sin ventanas: solo archivos PNG

import numpy as np  # noqa: E402
from qiskit import QuantumCircuit, transpile  # noqa: E402
from qiskit.quantum_info import Statevector  # noqa: E402
from qiskit.visualization import plot_histogram  # noqa: E402
from qiskit_aer import AerSimulator  # noqa: E402

DISPAROS = 1024
SEMILLA = 2026
TOLERANCIA = 1e-9
CARPETA_SALIDA = Path(__file__).resolve().parent / "salida"

# La derivación de TEORIA.md §7, en el orden de la base |q1 q0⟩ de Qiskit
# (00, 01, 10, 11): para |Φ⁺⟩ el orden no cambia nada.
ESTADO_IDEAL = np.array([1, 0, 0, 1], dtype=complex) / math.sqrt(2)
PROBABILIDAD_TEORICA = {"00": 0.5, "01": 0.0, "10": 0.0, "11": 0.5}

TEXTOS = {
    "es": {
        "titulo": "Estado de Bell |Φ⁺⟩ = (|00⟩ + |11⟩)/√2",
        "circuito": "Circuito (q0 arriba; Qiskit escribe los resultados como q1 q0):",
        "estado": "Vector de estado antes de medir (00, 01, 10, 11):",
        "estado_ok": "coincide con la derivación de TEORIA.md §7 (tolerancia {tol:g})",
        "estado_mal": "NO coincide con la derivación de TEORIA.md §7 (diferencia máxima {dif:.3g})",
        "ejecucion": "AerSimulator: {disparos} disparos, semilla {semilla}",
        "sin_semilla": "sin semilla",
        "tabla": "Resultado (q1 q0) | Cuentas | Medido | Teoría | Desviación",
        "desvio": "{z:+.2f} σ",
        "imposible": "nunca (amplitud 0)",
        "sobra": "¡error!: la amplitud es 0",
        "sigma": "σ = √(N·p·(1−p)) = {sigma:.1f} cuentas con N = {disparos} y p = 1/2",
        "archivos": "Archivos: {circuito} y {histograma}",
        "histograma": "Bell |Φ⁺⟩: {disparos} disparos en AerSimulator",
        "explicacion": (
            "La Hadamard deja el qubit 0 en (|0⟩ + |1⟩)/√2 y la CNOT invierte el qubit 1 "
            "cuando el qubit 0 vale 1: el par queda entrelazado en |Φ⁺⟩. Al medir, los dos "
            "qubits siempre coinciden. Cada disparo da 00 o 11 al azar, con probabilidad 1/2 "
            "cada uno (regla de Born), y 01 y 10 no salen nunca porque su amplitud es "
            "exactamente 0. Las cuentas reales se apartan de 512 lo que dicta la binomial: "
            "unas {sigma:.0f} cuentas (1 σ)."
        ),
        "veredicto_ok": "Resultado: coincide con la derivación (solo 00 y 11, dentro de 3 σ).",
        "veredicto_mal": "Resultado: NO coincide con la derivación.",
    },
    "en": {
        "titulo": "Bell state |Φ⁺⟩ = (|00⟩ + |11⟩)/√2",
        "circuito": "Circuit (q0 on top; Qiskit writes the results as q1 q0):",
        "estado": "Statevector before measuring (00, 01, 10, 11):",
        "estado_ok": "matches the derivation in TEORIA_EN.md §7 (tolerance {tol:g})",
        "estado_mal": "does NOT match the derivation in TEORIA_EN.md §7 (largest difference {dif:.3g})",
        "ejecucion": "AerSimulator: {disparos} shots, seed {semilla}",
        "sin_semilla": "no seed",
        "tabla": "Outcome (q1 q0) | Counts | Measured | Theory | Deviation",
        "desvio": "{z:+.2f} σ",
        "imposible": "never (amplitude 0)",
        "sobra": "error!: the amplitude is 0",
        "sigma": "σ = √(N·p·(1−p)) = {sigma:.1f} counts with N = {disparos} and p = 1/2",
        "archivos": "Files: {circuito} and {histograma}",
        "histograma": "Bell |Φ⁺⟩: {disparos} shots on AerSimulator",
        "explicacion": (
            "The Hadamard puts qubit 0 in (|0⟩ + |1⟩)/√2 and the CNOT flips qubit 1 when "
            "qubit 0 is 1: the pair ends up entangled in |Φ⁺⟩. When measured, both qubits always "
            "agree. Each shot gives 00 or 11 at random, each with probability 1/2 (Born rule), "
            "and 01 and 10 never appear because their amplitude is exactly 0. The real counts "
            "move away from 512 as much as the binomial says: about {sigma:.0f} counts (1 σ)."
        ),
        "veredicto_ok": "Result: matches the derivation (only 00 and 11, within 3 σ).",
        "veredicto_mal": "Result: does NOT match the derivation.",
    },
}


def construir_circuito() -> QuantumCircuit:
    """H en el qubit 0, CNOT del 0 al 1, barrera y medición de los dos."""
    qc = QuantumCircuit(2, 2, name="bell")
    qc.h(0)
    qc.cx(0, 1)
    qc.barrier()
    qc.measure([0, 1], [0, 1])
    return qc


def estado_antes_de_medir(qc: QuantumCircuit) -> Statevector:
    """El vector de estado ideal del circuito sin la barrera ni las mediciones."""
    return Statevector.from_instruction(qc.remove_final_measurements(inplace=False))


def diferencia_con_ideal(estado: Statevector) -> float:
    """La mayor diferencia, componente a componente, con la derivación."""
    return float(np.max(np.abs(np.asarray(estado.data) - ESTADO_IDEAL)))


def ejecutar(qc: QuantumCircuit, disparos: int = DISPAROS, semilla: int | None = SEMILLA) -> dict[str, int]:
    """Ejecuta el circuito en AerSimulator y devuelve las cuentas de 00, 01, 10 y 11."""
    simulador = AerSimulator(seed_simulator=semilla) if semilla is not None else AerSimulator()
    trabajo = simulador.run(transpile(qc, simulador), shots=disparos)
    cuentas = trabajo.result().get_counts()
    return {resultado: int(cuentas.get(resultado, 0)) for resultado in PROBABILIDAD_TEORICA}


def comparar(cuentas: dict[str, int], disparos: int) -> list[dict[str, float | str | int]]:
    """Cada resultado frente a su probabilidad teórica, en desviaciones típicas."""
    filas = []
    for resultado, p in PROBABILIDAD_TEORICA.items():
        n = cuentas.get(resultado, 0)
        sigma = math.sqrt(disparos * p * (1 - p))
        z = (n - disparos * p) / sigma if sigma > 0 else (0.0 if n == 0 else math.inf)
        filas.append({"resultado": resultado, "cuentas": n, "medido": n / disparos, "teoria": p, "z": z})
    return filas


def coincide(cuentas: dict[str, int], disparos: int) -> bool:
    """Solo 00 y 11, el total completo y cada cuenta a menos de 3 σ de N/2."""
    if sum(cuentas.values()) != disparos or cuentas.get("01", 0) or cuentas.get("10", 0):
        return False
    return all(abs(f["z"]) <= 3 for f in comparar(cuentas, disparos))


def guardar_figuras(qc: QuantumCircuit, cuentas: dict[str, int], disparos: int, carpeta: Path, idioma: str) -> tuple[Path, Path]:
    """El circuito y el histograma en PNG."""
    import matplotlib.pyplot as plt

    carpeta.mkdir(parents=True, exist_ok=True)
    ruta_circuito = carpeta / "circuito.png"
    ruta_histograma = carpeta / "histograma.png"
    figura = qc.draw(output="mpl")
    figura.savefig(ruta_circuito, dpi=150, bbox_inches="tight")
    plt.close(figura)
    figura = plot_histogram(cuentas, title=TEXTOS[idioma]["histograma"].format(disparos=disparos))
    figura.savefig(ruta_histograma, dpi=150, bbox_inches="tight")
    plt.close(figura)
    return ruta_circuito, ruta_histograma


def _corta(ruta: Path) -> str:
    """La ruta relativa a la carpeta actual, si cuelga de ella."""
    try:
        return str(ruta.resolve().relative_to(Path.cwd().resolve()))
    except ValueError:
        return str(ruta)


def _semilla(texto: str) -> int | None:
    if texto.lower() in ("ninguna", "none", "no"):
        return None
    return int(texto)


def main(argumentos: list[str] | None = None) -> int:
    analizador = argparse.ArgumentParser(description="Estado de Bell |Φ⁺⟩ con Qiskit y AerSimulator.")
    analizador.add_argument("--disparos", type=int, default=DISPAROS, help="disparos (shots); 1024 por defecto")
    analizador.add_argument("--semilla", type=_semilla, default=SEMILLA, help="semilla del simulador (2026), o «ninguna»")
    analizador.add_argument("--idioma", choices=("es", "en"), default="es", help="idioma de la explicación")
    analizador.add_argument("--salida", type=Path, default=CARPETA_SALIDA, help="carpeta de los PNG")
    analizador.add_argument("--sin-png", action="store_true", help="no guarda el circuito ni el histograma")
    args = analizador.parse_args(argumentos)
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")  # los símbolos del circuito, también en Windows
    t = TEXTOS[args.idioma]

    qc = construir_circuito()
    print(t["titulo"])
    print()
    print(t["circuito"])
    print(qc.draw(output="text"))

    estado = estado_antes_de_medir(qc)
    dif = diferencia_con_ideal(estado)
    print(t["estado"])
    print("  " + "  ".join(f"{a.real:+.6f}{a.imag:+.6f}j" for a in estado.data))
    estado_ok = dif <= TOLERANCIA
    print("  " + (t["estado_ok"].format(tol=TOLERANCIA) if estado_ok else t["estado_mal"].format(dif=dif)))
    print()

    cuentas = ejecutar(qc, args.disparos, args.semilla)
    semilla = args.semilla if args.semilla is not None else t["sin_semilla"]
    print(t["ejecucion"].format(disparos=args.disparos, semilla=semilla))
    print("  " + t["tabla"])
    ancho = len(t["tabla"].split(" | ")[0])
    for f in comparar(cuentas, args.disparos):
        if f["teoria"] > 0:
            desvio = t["desvio"].format(z=f["z"])
        else:
            desvio = t["imposible"] if f["cuentas"] == 0 else t["sobra"]
        print(f"  {f['resultado']:>{ancho}} | {f['cuentas']:7d} | {f['medido']:6.2%} | {f['teoria']:6.0%} | {desvio}")
    sigma = math.sqrt(args.disparos * 0.25)
    print("  " + t["sigma"].format(sigma=sigma, disparos=args.disparos))
    print()

    if not args.sin_png:
        circuito, histograma = guardar_figuras(qc, cuentas, args.disparos, args.salida, args.idioma)
        print(t["archivos"].format(circuito=_corta(circuito), histograma=_corta(histograma)))
        print()

    print(t["explicacion"].format(sigma=sigma))
    correcto = estado_ok and coincide(cuentas, args.disparos)
    print(t["veredicto_ok"] if correcto else t["veredicto_mal"])
    return 0 if correcto else 1


if __name__ == "__main__":
    sys.exit(main())
