# -*- coding: utf-8 -*-
"""Funcion que determina si un numero es primo (TDD)."""


def es_primo(n: int) -> bool:
    """Devuelve True si n es un numero primo."""
    if n < 2:
        return False
    if n == 2:
        return True
    if n % 2 == 0:
        return False
    i = 3
    while i * i <= n:
        if n % i == 0:
            return False
        i += 2
    return True
