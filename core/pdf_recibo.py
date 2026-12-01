"""
SCRUM-119 - Renderizado del recibo de pago en PDF usando ReportLab,
aplicando la paleta de colores corporativa de SweetFlow (ver
static/css/colors.css).

Se arma en Django, sin depender de un endpoint nuevo en Spring Boot:
recibe los datos del pedido ya conocidos por el navegador (el mismo
resumen/comprobante que se muestra en el modal del calendario) y los
usa para generar el PDF, evitando otra llamada a la API.
"""

from datetime import datetime
from io import BytesIO
from pathlib import Path
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    HRFlowable,
    Image,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from .montos import a_decimal, redondear

# Paleta de colores corporativa (static/css/colors.css)
SF_PRIMARY = colors.HexColor("#E8637A")
SF_PRIMARY_DARK = colors.HexColor("#C94960")
SF_SECONDARY = colors.HexColor("#7A5C46")
SF_CREAM = colors.HexColor("#FFF8F2")
SF_LIGHT = colors.HexColor("#F7D6DC")
SF_SUCCESS = colors.HexColor("#4CAF7D")
SF_WHITE = colors.white
LOGO_PATH = Path(__file__).resolve().parent.parent / "static" / "images" / "vizios-logo-centered.png"

MESES = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
]


def _formatear_fecha(valor_iso):
    """Convierte 'YYYY-MM-DD' a '30 de septiembre de 2026'. Si no se puede, devuelve el original."""
    if not valor_iso:
        return "—"
    try:
        fecha = datetime.strptime(valor_iso[:10], "%Y-%m-%d")
        return f"{fecha.day} de {MESES[fecha.month - 1]} de {fecha.year}"
    except (ValueError, IndexError):
        return valor_iso


def _formatear_monto(valor):
    # SCRUM-156 - Se formatea con Decimal (ROUND_HALF_UP), no con float,
    # para no perder precisión al mostrar S/ 0.00.
    numero = a_decimal(valor)
    if numero is None:
        return "S/ 0.00"
    return f"S/ {redondear(numero):.2f}"


def _logo_pdf(ancho, alto):
    logo = Image(str(LOGO_PATH), width=ancho, height=alto)
    logo.hAlign = "CENTER"
    return logo


def generar_recibo_pdf(datos: dict) -> BytesIO:
    """
    Genera el PDF del recibo de pago a partir de un dict con los datos
    del pedido (ya validados/con defaults aplicados por la vista).
    Devuelve un BytesIO listo para servir como HttpResponse.
    """
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        topMargin=0,
        bottomMargin=18 * mm,
        leftMargin=22 * mm,
        rightMargin=22 * mm,
        title=f"Recibo de pago - Pedido {datos.get('pedido_id', '')}",
    )

    styles = getSampleStyleSheet()
    estilo_marca = ParagraphStyle(
        "SFMarca", parent=styles["Title"], textColor=SF_WHITE,
        fontSize=22, leading=26, alignment=TA_CENTER, spaceAfter=2,
    )
    estilo_tagline = ParagraphStyle(
        "SFTagline", parent=styles["Normal"], textColor=SF_LIGHT,
        fontSize=9.5, alignment=TA_CENTER,
    )
    estilo_titulo_recibo = ParagraphStyle(
        "SFTituloRecibo", parent=styles["Heading2"], textColor=SF_PRIMARY_DARK,
        fontSize=14, spaceBefore=14, spaceAfter=4,
    )
    estilo_subtexto = ParagraphStyle(
        "SFSubtexto", parent=styles["Normal"], textColor=SF_SECONDARY,
        fontSize=9.5, spaceAfter=14,
    )
    estilo_etiqueta = ParagraphStyle(
        "SFEtiqueta", parent=styles["Normal"], textColor=SF_SECONDARY, fontSize=9,
    )
    estilo_valor = ParagraphStyle(
        "SFValor", parent=styles["Normal"], textColor=colors.HexColor("#2B2118"),
        fontSize=11, leading=14,
    )
    estilo_footer = ParagraphStyle(
        "SFFooter", parent=styles["Normal"], textColor=SF_SECONDARY,
        fontSize=8, alignment=TA_CENTER,
    )

    elementos = []

    # --- Encabezado de marca --------------------------------------------
    tabla_header = Table(
        [[
            _logo_pdf(22 * mm, 22 * mm),
            [
                Paragraph("SweetFlow", estilo_marca),
                Paragraph("Catering &amp; Pastelería Fina", estilo_tagline),
            ],
        ]],
        colWidths=[34 * mm, 132 * mm],
    )
    tabla_header.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), SF_PRIMARY),
        ("BACKGROUND", (0, 0), (0, 0), SF_WHITE),
        ("BOX", (0, 0), (0, 0), 1, SF_LIGHT),
        ("ALIGN", (0, 0), (0, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING", (0, 0), (0, 0), 0),
        ("RIGHTPADDING", (0, 0), (0, 0), 0),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
    ]))
    elementos.append(tabla_header)
    elementos.append(Spacer(1, 0))

    # Envoltura con margen (el header va a sangre completa, el resto respeta márgenes)
    def con_margen(flowable):
        t = Table([[flowable]], colWidths=[166 * mm])
        t.setStyle(TableStyle([
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 0),
            ("TOPPADDING", (0, 0), (-1, -1), 0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ]))
        return t

    elementos.append(Spacer(1, 8 * mm))
    elementos.append(Paragraph(f"Recibo de pago N.° {datos.get('pedido_id', '—')}", estilo_titulo_recibo))
    elementos.append(Paragraph(f"Emitido el {datos.get('emitido_el')}", estilo_subtexto))

    # --- Datos del cliente / pedido --------------------------------------
    filas_info = [
        [Paragraph("CLIENTE", estilo_etiqueta), Paragraph("TELÉFONO", estilo_etiqueta)],
        [Paragraph(datos.get("cliente", "—"), estilo_valor), Paragraph(datos.get("telefono", "—"), estilo_valor)],
        [Paragraph("PRODUCTO", estilo_etiqueta), Paragraph("ESTADO DEL PEDIDO", estilo_etiqueta)],
        [Paragraph(datos.get("producto", "—"), estilo_valor), Paragraph(datos.get("estado", "—"), estilo_valor)],
        [Paragraph("FECHA DE ENTREGA", estilo_etiqueta), Paragraph("HORARIO", estilo_etiqueta)],
        [Paragraph(_formatear_fecha(datos.get("fecha_entrega")), estilo_valor), Paragraph(datos.get("franja", "—"), estilo_valor)],
    ]
    tabla_info = Table(filas_info, colWidths=[83 * mm, 83 * mm])
    tabla_info.setStyle(TableStyle([
        ("BOTTOMPADDING", (0, 0), (-1, -2), 2),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 10),
        ("BOTTOMPADDING", (0, 3), (-1, 3), 10),
        ("BOTTOMPADDING", (0, 5), (-1, 5), 4),
    ]))
    elementos.append(tabla_info)
    elementos.append(Spacer(1, 6 * mm))
    elementos.append(HRFlowable(width="100%", color=SF_LIGHT, thickness=1))
    elementos.append(Spacer(1, 6 * mm))

    productos = datos.get("productos") or []
    if productos:
        elementos.append(Paragraph("Productos del pedido", estilo_titulo_recibo))
        filas_productos = [[
            Paragraph("PRODUCTO", estilo_etiqueta),
            Paragraph("CANT.", estilo_etiqueta),
            Paragraph("PRECIO UNITARIO", estilo_etiqueta),
            Paragraph("EXTRAS", estilo_etiqueta),
            Paragraph("SUBTOTAL", estilo_etiqueta),
        ]]
        for producto in productos:
            if not isinstance(producto, dict):
                continue
            nombre = escape(str(producto.get("nombre") or "Producto"))
            if producto.get("esDemo") is True:
                nombre = f"[DEMO] {nombre}"
            cantidad = producto.get("cantidad", "")
            precio_unitario = producto.get("precioUnitario", "")
            costo_extras = producto.get("costoExtras")
            subtotal = producto.get("subtotal")
            if subtotal in (None, "") and cantidad not in (None, "") and precio_unitario not in (None, ""):
                try:
                    subtotal = (
                        a_decimal(cantidad) * a_decimal(precio_unitario)
                        + (a_decimal(costo_extras) or 0)
                    )
                except TypeError:
                    subtotal = None
            filas_productos.append([
                Paragraph(nombre, estilo_valor),
                Paragraph(escape(str(cantidad)) if cantidad != "" else "—", estilo_valor),
                Paragraph(_formatear_monto(precio_unitario) if precio_unitario != "" else "—", estilo_valor),
                Paragraph(_formatear_monto(costo_extras) if costo_extras not in (None, "") else "—", estilo_valor),
                Paragraph(_formatear_monto(subtotal) if subtotal not in (None, "") else "—", estilo_valor),
            ])

        if len(filas_productos) > 1:
            tabla_productos = Table(
                filas_productos,
                colWidths=[55 * mm, 16 * mm, 31 * mm, 29 * mm, 35 * mm],
                repeatRows=1,
            )
            tabla_productos.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), SF_CREAM),
                ("TEXTCOLOR", (0, 0), (-1, 0), SF_SECONDARY),
                ("GRID", (0, 0), (-1, -1), 0.4, SF_LIGHT),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]))
            elementos.append(tabla_productos)
            elementos.append(Spacer(1, 6 * mm))

    # --- Resumen de pago ---------------------------------------------------
    filas_pago = [
        [Paragraph("Método de pago", estilo_etiqueta), Paragraph(datos.get("metodo_pago", "—"), estilo_valor)],
        [Paragraph("Monto total del pedido", estilo_etiqueta), Paragraph(_formatear_monto(datos.get("monto_total")), estilo_valor)],
        [Paragraph("Monto pagado", estilo_etiqueta), Paragraph(_formatear_monto(datos.get("monto_pagado")), estilo_valor)],
    ]
    tabla_pago = Table(filas_pago, colWidths=[83 * mm, 83 * mm])
    tabla_pago.setStyle(TableStyle([
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("ALIGN", (1, 0), (1, -1), "RIGHT"),
    ]))
    elementos.append(tabla_pago)

    # Saldo pendiente destacado
    saldo = datos.get("saldo_pendiente", 0)
    try:
        saldo_es_cero = float(saldo) <= 0
    except (TypeError, ValueError):
        saldo_es_cero = False

    color_saldo = SF_SUCCESS if saldo_es_cero else SF_PRIMARY_DARK
    fondo_saldo = colors.HexColor("#E7F6EE") if saldo_es_cero else SF_LIGHT

    tabla_saldo = Table(
        [[Paragraph("SALDO PENDIENTE", ParagraphStyle(
            "SFSaldoLabel", parent=estilo_etiqueta, textColor=color_saldo, fontSize=10)),
          Paragraph(_formatear_monto(saldo), ParagraphStyle(
              "SFSaldoValor", parent=estilo_valor, textColor=color_saldo,
              fontSize=16, alignment=TA_RIGHT))]],
        colWidths=[83 * mm, 83 * mm],
    )
    tabla_saldo.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), fondo_saldo),
        ("BOX", (0, 0), (-1, -1), 1, color_saldo),
        ("TOPPADDING", (0, 0), (-1, -1), 10),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    elementos.append(tabla_saldo)

    if saldo_es_cero:
        elementos.append(Spacer(1, 8 * mm))
        elementos.append(Paragraph(
            "Este pedido está completamente liquidado.",
            ParagraphStyle("SFOk", parent=estilo_subtexto, textColor=SF_SUCCESS, fontSize=10),
        ))

    elementos.append(Spacer(1, 14 * mm))
    elementos.append(HRFlowable(width="100%", color=SF_LIGHT, thickness=1))
    elementos.append(Spacer(1, 4 * mm))
    elementos.append(Paragraph(
        "Gracias por confiar en SweetFlow — Vizio's Catering &amp; Pastelería Fina.",
        estilo_footer,
    ))
    elementos.append(Paragraph(
        "Este documento es un comprobante interno de pago, no reemplaza una boleta o factura electrónica.",
        estilo_footer,
    ))

    doc.build(elementos)
    buffer.seek(0)
    return buffer
