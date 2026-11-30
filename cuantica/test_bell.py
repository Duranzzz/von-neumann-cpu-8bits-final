"""Pruebas del estado de Bell (pytest, semilla fija).

    python -m pytest -v cuantica/test_bell.py

Si se quita la CNOT de bell.py, fallan: el estado deja de ser |Φ⁺⟩ y
aparecen 01 y 10.
"""

from __future__ import annotations

import math
import sys
from pathlib import Path

import numpy as np
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
import bell  # noqa: E402

SEMILLA = 2026


@pytest.fixture(scope="module")
def circuito():
    return bell.construir_circuito()


@pytest.fixture(scope="module")
def cuentas(circuito):
    return bell.ejecutar(circuito, disparos=1024, semilla=SEMILLA)


def test_solo_00_y_11_cerca_del_50_por_ciento(cuentas):
    assert sum(cuentas.values()) == 1024
    assert cuentas["01"] == 0 and cuentas["10"] == 0
    for resultado in ("00", "11"):
        assert 0.45 <= cuentas[resultado] / 1024 <= 0.55, (resultado, cuentas)


def test_la_semilla_hace_la_cuenta_reproducible(circuito, cuentas):
    assert bell.ejecutar(circuito, disparos=1024, semilla=SEMILLA) == cuentas


def test_vector_de_estado_ideal(circuito):
    estado = bell.estado_antes_de_medir(circuito)
    esperado = np.array([1, 0, 0, 1], dtype=complex) / math.sqrt(2)
    assert np.allclose(estado.data, esperado, rtol=0, atol=1e-9)
    assert bell.diferencia_con_ideal(estado) <= 1e-9


def test_barrera_y_dos_mediciones(circuito):
    operaciones = circuito.count_ops()
    assert operaciones.get("barrier", 0) == 1
    assert operaciones.get("measure", 0) == 2
    assert operaciones.get("h", 0) == 1 and operaciones.get("cx", 0) == 1
    medidos = [circuito.find_bit(q).index for inst in circuito.data if inst.operation.name == "measure" for q in inst.qubits]
    assert sorted(medidos) == [0, 1]


def test_comparacion_con_la_derivacion(cuentas):
    filas = {f["resultado"]: f for f in bell.comparar(cuentas, 1024)}
    assert filas["00"]["teoria"] == 0.5 and filas["11"]["teoria"] == 0.5
    assert abs(filas["00"]["z"]) <= 3 and abs(filas["11"]["z"]) <= 3
    assert bell.coincide(cuentas, 1024)


def test_la_comparacion_detecta_un_estado_sin_entrelazar():
    # lo que daría el circuito sin CNOT: 00 y 10 a partes iguales
    assert not bell.coincide({"00": 512, "01": 0, "10": 512, "11": 0}, 1024)


def test_main_guarda_los_png(tmp_path):
    assert bell.main(["--salida", str(tmp_path), "--idioma", "en"]) == 0
    for nombre in ("circuito.png", "histograma.png"):
        archivo = tmp_path / nombre
        assert archivo.is_file() and archivo.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
