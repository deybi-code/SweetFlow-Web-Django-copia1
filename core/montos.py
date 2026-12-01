"""
SW-702 / SCRUM-156 - Utilidades de montos con Decimal.

El backend (Spring Boot) calcula los montos con BigDecimal. Si en Django se
convierten a `float`, aparecen errores binarios (0.1 + 0.2 = 0.30000000000000004)
que se arrastran a las sumas del arqueo y a los archivos exportados.
Estas funciones puras (sin Django ni red) mantienen la aritmética en Decimal
y redondean solo al final, a 2 decimales (S/ 0.00), con ROUND_HALF_UP,
igual que el RoundingMode.HALF_UP habitual de BigDecimal.
"""

from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

CERO = Decimal("0.00")
CENTIMO = Decimal("0.01")


def a_decimal(valor):
    """
    Convierte lo que llegue de la API (Decimal, int, float, texto) a Decimal.
    Devuelve None si el valor falta o no es un número válido.

    Un float se pasa por str() y no directo a Decimal(): así 0.1 queda como
    Decimal("0.1") y no como 0.1000000000000000055511151231257827...
    """
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, Decimal):
        return valor if valor.is_finite() else None
    try:
        numero = Decimal(str(valor).strip())
    except InvalidOperation:
        return None
    return numero if numero.is_finite() else None


def a_monto(valor):
    """Igual que a_decimal, pero devuelve Decimal('0') cuando falta o es inválido."""
    numero = a_decimal(valor)
    return numero if numero is not None else Decimal("0")


def redondear(valor):
    """Redondea a 2 decimales (S/ 0.00) con ROUND_HALF_UP."""
    return Decimal(valor).quantize(CENTIMO, rounding=ROUND_HALF_UP)
