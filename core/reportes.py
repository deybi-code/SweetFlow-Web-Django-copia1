"""
SCRUM-131 - Reportes básicos de ventas (dashboard con gráficos).

Funciones puras (sin Django ni red) que calculan rangos de fechas y agregan
los pedidos que ya devuelve la API en GET /pedidos/agenda, para alimentar
los gráficos de Chart.js.
"""

import calendar
from collections import OrderedDict
from datetime import date, timedelta

RANGOS_VALIDOS = ("semana", "mes")
RANGO_PERSONALIZADO = "personalizado"


def calcular_rango(rango: str, hoy: date | None = None) -> tuple[date, date]:
    """Devuelve (inicio, fin) inclusivos para 'semana' (lun-dom) o 'mes' actual."""
    hoy = hoy or date.today()
    if rango == "mes":
        ultimo = calendar.monthrange(hoy.year, hoy.month)[1]
        return hoy.replace(day=1), hoy.replace(day=ultimo)
    # Por defecto: semana actual, de lunes a domingo.
    inicio = hoy - timedelta(days=hoy.weekday())
    return inicio, inicio + timedelta(days=6)


def calcular_rango_anterior(rango: str, inicio: date) -> tuple[date, date]:
    """Devuelve el periodo inmediatamente anterior con la misma duración."""
    fin_anterior = inicio - timedelta(days=1)
    if rango == "mes":
        return fin_anterior.replace(day=1), fin_anterior
    inicio_anterior = inicio - timedelta(days=7)
    return inicio_anterior, inicio_anterior + timedelta(days=6)


def calcular_rango_anterior_personalizado(inicio: date, fin: date) -> tuple[date, date]:
    """Devuelve el periodo inmediatamente anterior con la misma cantidad de días."""
    duracion = fin - inicio + timedelta(days=1)
    return inicio - duracion, inicio - timedelta(days=1)


def _a_float(valor) -> float:
    try:
        return float(valor or 0)
    except (TypeError, ValueError):
        return 0.0


def agregar_pedidos(pedidos: list, inicio: date, fin: date) -> dict:
    """
    Agrega los pedidos del rango para los gráficos:
      - barras: monto total vendido por día de entrega.
      - pastel: cantidad de pedidos por estado.
    """
    por_dia = OrderedDict()
    dia = inicio
    while dia <= fin:
        por_dia[dia.isoformat()] = 0.0
        dia += timedelta(days=1)

    por_estado = {}
    total_ventas = 0.0
    total_pedidos = 0

    for pedido in pedidos:
        fecha = str(pedido.get("fechaEntrega") or "")[:10]
        if fecha not in por_dia:
            continue  # fuera del rango o sin fecha válida
        monto = _a_float(pedido.get("montoTotal"))
        por_dia[fecha] += monto
        estado = str(pedido.get("estado") or "Sin estado").strip()
        por_estado[estado] = por_estado.get(estado, 0) + 1
        total_ventas += monto
        total_pedidos += 1

    return {
        "inicio": inicio.isoformat(),
        "fin": fin.isoformat(),
        "barras": {
            "labels": list(por_dia.keys()),
            "valores": [round(v, 2) for v in por_dia.values()],
        },
        "pastel": {
            "labels": list(por_estado.keys()),
            "valores": list(por_estado.values()),
        },
        "totalVentas": round(total_ventas, 2),
        "totalPedidos": total_pedidos,
    }
