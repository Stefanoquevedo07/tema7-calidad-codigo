# -*- coding: utf-8 -*-
"""Codigo DESPUES de la refactorizacion (codigo limpio)."""

from math import pi


def area_rectangulo(base: float, altura: float) -> float:
    """Calcula el area de un rectangulo."""
    return base * altura


def area_circulo(radio: float) -> float:
    """Calcula el area de un circulo."""
    return pi * radio * radio


def area_triangulo(base: float, altura: float) -> float:
    """Calcula el area de un triangulo."""
    return (base * altura) / 2


def main() -> None:
    print("Area rectangulo:", area_rectangulo(5, 3))
    print("Area circulo:", round(area_circulo(4), 2))
    print("Area triangulo:", area_triangulo(6, 4))


if __name__ == "__main__":
    main()
