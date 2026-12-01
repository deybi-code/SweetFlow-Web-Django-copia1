"""
SCRUM-132 (SW-303) - Reporte de cierre diario / arqueo de caja.

Funciones puras (sin Django ni red) que consolidan los pedidos de un día:
  - SCRUM-141: validan que los montos coincidan entre lo cobrado como
    adelanto (SW-201) y lo cobrado como liquidación (SW-301).
  - SCRUM-140: arman las tablas de resumen que muestra la vista de arqueo
    y el PDF imprimible.

SCRUM-156 (SW-702): todos los montos se calculan con Decimal (equivalente al
BigDecimal del backend) y solo se redondean al final a 2 decimales, para que
la pantalla, el PDF y el Excel muestren exactamente las mismas cifras.
"""

from collections import OrderedDict

from .montos import CENTIMO, CERO, a_decimal, a_monto, redondear

TOLERANCIA = CENTIMO  # diferencia máxima aceptada por redondeo (S/ 0.01)


def analizar_pedido(pedido: dict) -> dict:
    """
    Descompone un pedido en adelanto / liquidación / saldo y valida que
    adelanto + liquidación + saldo pendiente == monto total.
    """
    total = a_monto(pedido.get("montoTotal"))
    adelanto = a_monto(pedido.get("montoAdelanto"))
    saldo_api = a_decimal(pedido.get("saldoPendiente"))
    pagado_api = a_decimal(pedido.get("montoPagado"))

    if pagado_api is not None:
        liquidacion = pagado_api
        saldo = saldo_api if saldo_api is not None else max(total - adelanto - liquidacion, CERO)
    elif saldo_api is not None:
        saldo = saldo_api
        liquidacion = max(total - adelanto - saldo, CERO)
    else:
        # La API no informa pagos ni saldo: se asume que solo hay adelanto.
        saldo = max(total - adelanto, CERO)
        liquidacion = CERO

    diferencia = redondear(total - (adelanto + liquidacion + saldo))
    cuadra = abs(diferencia) <= TOLERANCIA

    return {
        "id": pedido.get("idPedido"),
        "cliente": pedido.get("nombreCliente") or "Cliente",
        "estado": pedido.get("estado") or "Sin estado",
        "metodo": (pedido.get("metodoPago") or "").strip().upper() or "—",
        "total": redondear(total),
        "adelanto": redondear(adelanto),
        "liquidacion": redondear(liquidacion),
        "saldo": redondear(saldo),
        "cobrado": redondear(adelanto + liquidacion),
        "diferencia": diferencia,
        "cuadra": cuadra,
    }


def construir_arqueo(pedidos: list, fecha: str) -> dict:
    """Arqueo de los pedidos cuya fecha de entrega es `fecha` (YYYY-MM-DD)."""
    detalle = []
    for pedido in pedidos:
        if str(pedido.get("fechaEntrega") or "")[:10] != fecha:
            continue
        detalle.append(analizar_pedido(pedido))

    total_adelantos = redondear(sum((p["adelanto"] for p in detalle), CERO))
    total_liquidaciones = redondear(sum((p["liquidacion"] for p in detalle), CERO))
    total_cobrado = redondear(total_adelantos + total_liquidaciones)
    total_pedidos_monto = redondear(sum((p["total"] for p in detalle), CERO))
    total_saldo = redondear(sum((p["saldo"] for p in detalle), CERO))

    por_metodo = OrderedDict()
    for p in detalle:
        if p["liquidacion"] > 0:
            por_metodo[p["metodo"]] = redondear(por_metodo.get(p["metodo"], CERO) + p["liquidacion"])

    descuadres = [p for p in detalle if not p["cuadra"]]
    # Control global: lo cobrado + lo pendiente debe igualar el total de pedidos.
    dif_global = redondear(total_pedidos_monto - (total_cobrado + total_saldo))

    return {
        "fecha": fecha,
        "pedidos": detalle,
        "cantidad": len(detalle),
        "totalAdelantos": total_adelantos,
        "totalLiquidaciones": total_liquidaciones,
        "totalCobrado": total_cobrado,
        "totalPedidos": total_pedidos_monto,
        "totalSaldo": total_saldo,
        "porMetodo": [{"metodo": m, "monto": v} for m, v in por_metodo.items()],
        "descuadres": descuadres,
        "difGlobal": dif_global,
        "cuadra": not descuadres and abs(dif_global) <= TOLERANCIA,
    }
