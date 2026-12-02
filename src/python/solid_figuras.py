# -*- coding: utf-8 -*-
"""Aplicacion de principios SOLID: SRP y OCP en figuras geometricas."""


from abc import ABC, abstractmethod
from math import pi, tan


class Figura(ABC):
    """Abstraccion: toda figura sabe calcular su area."""

    @abstractmethod
    def area(self) -> float:
        raise NotImplementedError


class Rectangulo(Figura):
    def __init__(self, base: float, altura: float):
        self.base = base
        self.altura = altura

    def area(self) -> float:
        return self.base * self.altura


class Circulo(Figura):
    def __init__(self, radio: float):
        self.radio = radio

    def area(self) -> float:
        return pi * self.radio * self.radio


class Triangulo(Figura):
    def __init__(self, base: float, altura: float):
        self.base = base
        self.altura = altura

    def area(self) -> float:
        return (self.base * self.altura) / 2


class CalculadoraArea:
    """Responsabilidad unica: sumar areas de figuras."""

    def total(self, figuras: list[Figura]) -> float:
        return sum(f.area() for f in figuras)


# Nueva figura sin modificar codigo existente (OCP)
class Pentagono(Figura):
    def __init__(self, lado: float):
        self.lado = lado

    def area(self) -> float:
        return (5 * self.lado ** 2) / (4 * tan(pi / 5))


def main() -> None:
    figuras = [Rectangulo(5, 3), Circulo(4), Triangulo(6, 4)]
    calc = CalculadoraArea()
    print("Area total:", round(calc.total(figuras), 2))
    # agregar nueva figura sin modificar codigo existente
    figuras.append(Pentagono(5))
    print("Area total con pentagono:", round(calc.total(figuras), 2))


if __name__ == "__main__":
    main()
