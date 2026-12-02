# -*- coding: utf-8 -*-
"""Pruebas unitarias para es_primo (TDD)."""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src" / "python"))

from es_primo import es_primo


def test_menores_que_dos():
    assert es_primo(0) is False
    assert es_primo(1) is False


def test_dos_es_primo():
    assert es_primo(2) is True


def test_pares_no_son_primos():
    assert es_primo(4) is False
    assert es_primo(10) is False


def test_primos_conocidos():
    for p in (3, 5, 7, 11, 13, 17, 19, 23):
        assert es_primo(p) is True


def test_compuestos_conocidos():
    for c in (9, 15, 21, 25, 27, 35):
        assert es_primo(c) is False
