"""
SCRUM-132 / SW-702 - Exportación de reportes a Excel (.xlsx) con openpyxl.

  - Arqueo de caja (cierre diario, SW-303): resumen, métodos de pago y detalle.
  - Reportes de ventas (dashboard, SW-601): resumen, ventas por día y estados.

SCRUM-156 - Precisión de BigDecimal: los montos llegan como Decimal (ver
services.listar_pedidos(decimal=True)) y se escriben en las celdas como
NÚMEROS (no texto) con el formato de moneda `"S/" #,##0.00`. Nunca pasan
por float; el único redondeo es a 2 decimales (ROUND_HALF_UP) al escribir.
"""

from collections import OrderedDict
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .montos import CERO, a_decimal, a_monto

# Formato de moneda de Excel: el valor sigue siendo numérico, solo cambia cómo se ve.
FORMATO_MONEDA = '"S/" #,##0.00'
FORMATO_ENTERO = "0"

# Paleta corporativa (static/css/colors.css), en hexadecimal sin "#".
COLOR_PRIMARY = "E8637A"
COLOR_PRIMARY_DARK = "C94960"
COLOR_LIGHT = "F7D6DC"
COLOR_CREAM = "FFF8F2"
COLOR_ERROR = "D64550"
COLOR_BORDER = "E8D9CF"

_LADO = Side(style="thin", color=COLOR_BORDER)
BORDE = Border(left=_LADO, right=_LADO, top=_LADO, bottom=_LADO)
RELLENO_CABECERA = PatternFill("solid", fgColor=COLOR_PRIMARY)
RELLENO_TOTAL = PatternFill("solid", fgColor=COLOR_LIGHT)
RELLENO_ERROR = PatternFill("solid", fgColor="FDEEEE")
FUENTE_CABECERA = Font(bold=True, color="FFFFFF")
FUENTE_TITULO = Font(bold=True, size=14, color=COLOR_PRIMARY_DARK)
FUENTE_SUBTITULO = Font(bold=True, size=11, color=COLOR_PRIMARY_DARK)
FUENTE_NEGRITA = Font(bold=True)
FUENTE_ERROR = Font(color=COLOR_ERROR, bold=True)


def _redondear(valor) -> Decimal:
    """Redondea a 2 decimales (mitad hacia arriba) solo al momento de escribir."""
    return a_monto(valor).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _texto_seguro(valor) -> str:
    """
    Evita la inyección de fórmulas: si un texto que viene de la API empieza
    con = + - @, Excel lo ejecutaría como fórmula; se le antepone una comilla.
    """
    texto = "" if valor is None else str(valor)
    if texto[:1] in ("=", "+", "-", "@"):
        return "'" + texto
    return texto


def _escribir_titulo(hoja, titulo: str, subtitulo: str) -> int:
    hoja["A1"] = titulo
    hoja["A1"].font = FUENTE_TITULO
    hoja["A2"] = subtitulo
    hoja["A2"].font = Font(italic=True, color="7A6F65")
    return 4  # primera fila libre


def _escribir_tabla(hoja, fila: int, cabecera: list, filas: list, formatos: list, resaltar=None) -> int:
    """
    Escribe una tabla con cabecera. `formatos` tiene un number_format (o None)
    por columna. `resaltar` es una función opcional que recibe el índice de la
    fila de datos y devuelve True si debe pintarse como error. Devuelve la
    siguiente fila libre.
    """
    for col, titulo in enumerate(cabecera, start=1):
        celda = hoja.cell(row=fila, column=col, value=titulo)
        celda.fill = RELLENO_CABECERA
        celda.font = FUENTE_CABECERA
        celda.border = BORDE
        celda.alignment = Alignment(horizontal="center", vertical="center")
    fila += 1

    for indice, datos in enumerate(filas):
        for col, valor in enumerate(datos, start=1):
            celda = hoja.cell(row=fila, column=col, value=valor)
            celda.border = BORDE
            if formatos[col - 1]:
                celda.number_format = formatos[col - 1]
                celda.alignment = Alignment(horizontal="right")
            if resaltar and resaltar(indice):
                celda.fill = RELLENO_ERROR
                celda.font = FUENTE_ERROR
        fila += 1
    return fila


def _fila_total(hoja, fila: int, etiqueta: str, valor, formato: str):
    a = hoja.cell(row=fila, column=1, value=etiqueta)
    b = hoja.cell(row=fila, column=2, value=valor)
    for celda in (a, b):
        celda.fill = RELLENO_TOTAL
        celda.font = FUENTE_NEGRITA
        celda.border = BORDE
    b.number_format = formato
    b.alignment = Alignment(horizontal="right")


def _ajustar_columnas(hoja, minimo: int = 12, maximo: int = 45):
    anchos = {}
    for fila in hoja.iter_rows():
        for celda in fila:
            if celda.value is None or celda.row <= 2:
                continue
            largo = len(str(celda.value)) + 2
            anchos[celda.column] = max(anchos.get(celda.column, minimo), largo)
    for columna, ancho in anchos.items():
        hoja.column_dimensions[get_column_letter(columna)].width = min(ancho, maximo)


def _a_bytes(libro: Workbook) -> BytesIO:
    buffer = BytesIO()
    libro.save(buffer)
    buffer.seek(0)
    return buffer


def _formatear_fecha(iso: str) -> str:
    try:
        anio, mes, dia = str(iso)[:10].split("-")
        return f"{dia}/{mes}/{anio}"
    except ValueError:
        return str(iso)


# ----------------------------------------------------------------------
# Arqueo de caja (SW-303)
# ----------------------------------------------------------------------
def generar_arqueo_excel(arqueo: dict) -> BytesIO:
    """Excel del cierre diario a partir del dict que arma arqueo.construir_arqueo()."""
    libro = Workbook()

    # --- Hoja 1: resumen del día ---
    hoja = libro.active
    hoja.title = "Resumen"
    fila = _escribir_titulo(
        hoja,
        "SweetFlow — Arqueo de caja",
        f"Balance del {_formatear_fecha(arqueo['fecha'])} · Pedidos con entrega en esa fecha",
    )
    resumen = [
        ("Adelantos cobrados", _redondear(arqueo["totalAdelantos"])),
        ("Liquidaciones cobradas", _redondear(arqueo["totalLiquidaciones"])),
    ]
    fila = _escribir_tabla(
        hoja, fila, ["Concepto", "Monto"],
        [("Pedidos del día", arqueo["cantidad"])] + resumen,
        [None, None],
    )
    # La cantidad de pedidos es un entero, no una moneda.
    hoja.cell(row=5, column=2).number_format = FORMATO_ENTERO
    hoja.cell(row=5, column=2).alignment = Alignment(horizontal="right")
    for f in (6, 7):
        hoja.cell(row=f, column=2).number_format = FORMATO_MONEDA
        hoja.cell(row=f, column=2).alignment = Alignment(horizontal="right")

    _fila_total(hoja, fila, "TOTAL COBRADO", _redondear(arqueo["totalCobrado"]), FORMATO_MONEDA)
    fila += 1
    for etiqueta, clave in (
        ("Saldo pendiente de cobro", "totalSaldo"),
        ("Total de los pedidos", "totalPedidos"),
    ):
        a = hoja.cell(row=fila, column=1, value=etiqueta)
        b = hoja.cell(row=fila, column=2, value=_redondear(arqueo[clave]))
        a.border = b.border = BORDE
        b.number_format = FORMATO_MONEDA
        b.alignment = Alignment(horizontal="right")
        fila += 1

    fila += 1
    if arqueo["cuadra"]:
        estado = "Los montos coinciden: adelantos + liquidaciones + saldo pendiente = total de los pedidos."
        hoja.cell(row=fila, column=1, value=estado).font = Font(bold=True, color="4CAF7D")
    else:
        estado = (
            f"Descuadre detectado: {len(arqueo['descuadres'])} pedido(s) no cuadran. "
            f"Diferencia global: S/ {_redondear(arqueo['difGlobal'])}"
        )
        hoja.cell(row=fila, column=1, value=estado).font = FUENTE_ERROR
    _ajustar_columnas(hoja)
    hoja.column_dimensions["A"].width = 40

    # --- Hoja 2: liquidaciones por método de pago ---
    hoja = libro.create_sheet("Por método de pago")
    fila = _escribir_titulo(hoja, "Liquidaciones por método de pago", f"Fecha: {_formatear_fecha(arqueo['fecha'])}")
    filas = [(_texto_seguro(m["metodo"]), _redondear(m["monto"])) for m in arqueo["porMetodo"]]
    if not filas:
        filas = [("Sin liquidaciones registradas", Decimal("0.00"))]
    _escribir_tabla(hoja, fila, ["Método", "Monto"], filas, [None, FORMATO_MONEDA])
    _ajustar_columnas(hoja)

    # --- Hoja 3: detalle por pedido ---
    hoja = libro.create_sheet("Detalle por pedido")
    fila = _escribir_titulo(hoja, "Detalle por pedido", f"Fecha: {_formatear_fecha(arqueo['fecha'])}")
    pedidos = arqueo["pedidos"]
    filas = [
        (
            _texto_seguro(p["id"]),
            _texto_seguro(p["cliente"]),
            _texto_seguro(p["estado"]),
            _redondear(p["total"]),
            _redondear(p["adelanto"]),
            _redondear(p["liquidacion"]),
            _redondear(p["saldo"]),
            "Cuadra" if p["cuadra"] else f"Dif. S/ {_redondear(p['diferencia'])}",
        )
        for p in pedidos
    ]
    if not filas:
        filas = [("—", "No hay pedidos con entrega en esta fecha", "", None, None, None, None, "")]
    _escribir_tabla(
        hoja, fila,
        ["N.°", "Cliente", "Estado", "Total", "Adelanto", "Liquidación", "Saldo", "Validación"],
        filas,
        [None, None, None, FORMATO_MONEDA, FORMATO_MONEDA, FORMATO_MONEDA, FORMATO_MONEDA, None],
        resaltar=lambda i: i < len(pedidos) and not pedidos[i]["cuadra"],
    )
    hoja.freeze_panes = hoja.cell(row=fila + 1, column=1)
    _ajustar_columnas(hoja)

    return _a_bytes(libro)

# ----------------------------------------------------------------------
# Reportes de ventas / dashboard (SW-601)
# ----------------------------------------------------------------------
def agregar_pedidos_decimal(pedidos: list, inicio: date, fin: date) -> dict:
    """
    Igual que reportes.agregar_pedidos, pero con Decimal y sin redondear
    los acumulados (solo se redondea al escribir el Excel).
    """
    por_dia = OrderedDict()
    dia = inicio
    while dia <= fin:
        por_dia[dia.isoformat()] = {"monto": CERO, "pedidos": 0}
        dia += timedelta(days=1)

    por_estado = OrderedDict()
    total_ventas = CERO
    total_pedidos = 0

    for pedido in pedidos:
        fecha = str(pedido.get("fechaEntrega") or "")[:10]
        if fecha not in por_dia:
            continue  # fuera del rango o sin fecha válida
        monto = a_monto(pedido.get("montoTotal"))
        por_dia[fecha]["monto"] += monto
        por_dia[fecha]["pedidos"] += 1
        estado = str(pedido.get("estado") or "Sin estado").strip()
        por_estado[estado] = por_estado.get(estado, 0) + 1
        total_ventas += monto
        total_pedidos += 1

    return {
        "inicio": inicio.isoformat(),
        "fin": fin.isoformat(),
        "porDia": por_dia,
        "porEstado": por_estado,
        "totalVentas": total_ventas,
        "totalPedidos": total_pedidos,
    }


def generar_reportes_excel(datos: dict, rango: str) -> BytesIO:
    """Excel del dashboard a partir del dict de agregar_pedidos_decimal()."""
    libro = Workbook()
    etiqueta_rango = {
        "semana": "Semana actual",
        "mes": "Mes actual",
        "personalizado": "Rango personalizado",
    }.get(rango, "Rango seleccionado")
    subtitulo = (
        f"{etiqueta_rango}: del {_formatear_fecha(datos['inicio'])} al {_formatear_fecha(datos['fin'])}"
        " · pedidos agrupados por fecha de entrega"
    )

    # --- Hoja 1: resumen ---
    hoja = libro.active
    hoja.title = "Resumen"
    fila = _escribir_titulo(hoja, "SweetFlow — Reportes de ventas", subtitulo)
    fila = _escribir_tabla(
        hoja, fila, ["Indicador", "Valor"],
        [
            ("Ventas del periodo", _redondear(datos["totalVentas"])),
            ("Pedidos", datos["totalPedidos"]),
        ],
        [None, None],
    )
    hoja.cell(row=5, column=2).number_format = FORMATO_MONEDA
    hoja.cell(row=6, column=2).number_format = FORMATO_ENTERO
    for f in (5, 6):
        hoja.cell(row=f, column=2).alignment = Alignment(horizontal="right")
    _ajustar_columnas(hoja)
    hoja.column_dimensions["A"].width = 28

    # --- Hoja 2: ventas por día ---
    hoja = libro.create_sheet("Ventas por día")
    fila = _escribir_titulo(hoja, "Ventas por día (S/)", subtitulo)
    filas = [
        (_formatear_fecha(dia), valores["pedidos"], _redondear(valores["monto"]))
        for dia, valores in datos["porDia"].items()
    ]
    fin_tabla = _escribir_tabla(
        hoja, fila, ["Fecha de entrega", "Pedidos", "Ventas"], filas,
        [None, FORMATO_ENTERO, FORMATO_MONEDA],
    )
    a = hoja.cell(row=fin_tabla, column=1, value="TOTAL")
    b = hoja.cell(row=fin_tabla, column=2, value=datos["totalPedidos"])
    c = hoja.cell(row=fin_tabla, column=3, value=_redondear(datos["totalVentas"]))
    for celda in (a, b, c):
        celda.fill = RELLENO_TOTAL
        celda.font = FUENTE_NEGRITA
        celda.border = BORDE
    b.number_format = FORMATO_ENTERO
    c.number_format = FORMATO_MONEDA
    _ajustar_columnas(hoja)

    # --- Hoja 3: pedidos por estado ---
    hoja = libro.create_sheet("Pedidos por estado")
    fila = _escribir_titulo(hoja, "Pedidos por estado", subtitulo)
    filas = [(_texto_seguro(estado), cantidad) for estado, cantidad in datos["porEstado"].items()]
    if not filas:
        filas = [("Sin pedidos en este periodo", 0)]
    _escribir_tabla(hoja, fila, ["Estado", "Pedidos"], filas, [None, FORMATO_ENTERO])
    _ajustar_columnas(hoja)

    return _a_bytes(libro)
