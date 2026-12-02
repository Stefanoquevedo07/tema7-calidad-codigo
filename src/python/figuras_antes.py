# -*- coding: utf-8 -*-
"""Codigo ANTES de la refactorizacion (ejemplo de codigo sucio)."""


def calc(a, b, t):
    if t == 1:
        return a * b
    elif t == 2:
        return 3.14 * a * a
    elif t == 3:
        return (a * b) / 2
    else:
        return 0


# uso
print("Area rectangulo:", calc(5, 3, 1))
print("Area circulo:", calc(4, 0, 2))
print("Area triangulo:", calc(6, 4, 3))
print("Area desconocida:", calc(1, 2, 9))
