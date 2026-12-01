"""
SCRUM-140 - PDF imprimible del balance diario (arqueo de caja) con ReportLab
y la paleta corporativa de SweetFlow. Reutiliza los colores de pdf_recibo.
"""

from datetime import datetime
from io import BytesIO

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .pdf_recibo import (
    SF_CREAM, SF_LIGHT, SF_PRIMARY, SF_PRIMARY_DARK, SF_SECONDARY, SF_SUCCESS,
    _formatear_fecha, _formatear_monto, _logo_pdf,
)

ROJO = colors.HexColor("#D64550")


def _tabla(filas, anchos, cabecera=True, alinear_derecha_desde=1):
    t = Table(filas, colWidths=anchos, repeatRows=1 if cabecera else 0)
    estilo = [
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("ALIGN", (alinear_derecha_desde, 0), (-1, -1), "RIGHT"),
        ("GRID", (0, 0), (-1, -1), 0.4, SF_LIGHT),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]
    if cabecera:
        estilo += [
            ("BACKGROUND", (0, 0), (-1, 0), SF_PRIMARY),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ]
    t.setStyle(TableStyle(estilo))
    return t


def generar_arqueo_pdf(arqueo: dict) -> BytesIO:
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=A4, topMargin=15 * mm, bottomMargin=15 * mm,
        leftMargin=18 * mm, rightMargin=18 * mm,
        title=f"Arqueo de caja - {arqueo['fecha']}",
    )
    st = getSampleStyleSheet()
    titulo = ParagraphStyle("t", parent=st["Title"], textColor=SF_PRIMARY_DARK, fontSize=18, alignment=TA_CENTER)
    sub = ParagraphStyle("s", parent=st["Normal"], textColor=SF_SECONDARY, fontSize=9.5, alignment=TA_CENTER, spaceAfter=10)
    h2 = ParagraphStyle("h", parent=st["Heading2"], textColor=SF_PRIMARY_DARK, fontSize=12, spaceBefore=12, spaceAfter=4)
    pie = ParagraphStyle("p", parent=st["Normal"], textColor=SF_SECONDARY, fontSize=8, alignment=TA_CENTER)

    encabezado = Table(
        [[_logo_pdf(22 * mm, 22 * mm), Paragraph("SweetFlow — Arqueo de caja", titulo)]],
        colWidths=[30 * mm, 142 * mm],
    )
    encabezado.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), colors.white),
        ("BACKGROUND", (1, 0), (1, 0), SF_CREAM),
        ("BOX", (0, 0), (0, 0), 1, SF_LIGHT),
        ("BOX", (1, 0), (1, 0), 1, SF_PRIMARY),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    el = [
        encabezado,
        Spacer(1, 5 * mm),
        Paragraph(
            f"Balance del {_formatear_fecha(arqueo['fecha'])} · Emitido el "
            f"{datetime.now().strftime('%d/%m/%Y %H:%M')}", sub),
    ]

    # Estado de la validación (SCRUM-141)
    if arqueo["cuadra"]:
        msg, color = "OK: los montos coinciden: adelantos + liquidaciones + saldo = total de pedidos.", SF_SUCCESS
    else:
        msg, color = f"ATENCION: hay {len(arqueo['descuadres'])} pedido(s) con descuadre. Revisar el detalle.", ROJO
    el.append(Paragraph(msg, ParagraphStyle("v", parent=st["Normal"], textColor=color, fontSize=10)))

    el.append(Paragraph("Resumen del día", h2))
    resumen = [
        ["Concepto", "Monto"],
        ["Pedidos del día", str(arqueo["cantidad"])],
        ["Adelantos cobrados", _formatear_monto(arqueo["totalAdelantos"])],
        ["Liquidaciones cobradas", _formatear_monto(arqueo["totalLiquidaciones"])],
        ["TOTAL COBRADO", _formatear_monto(arqueo["totalCobrado"])],
        ["Saldo pendiente de cobro", _formatear_monto(arqueo["totalSaldo"])],
        ["Total de los pedidos", _formatear_monto(arqueo["totalPedidos"])],
    ]
    t = _tabla(resumen, [110 * mm, 62 * mm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 4), (-1, 4), SF_LIGHT),
        ("FONTNAME", (0, 4), (-1, 4), "Helvetica-Bold"),
    ]))
    el.append(t)

    el.append(Paragraph("Liquidaciones por método de pago", h2))
    filas = [["Método", "Monto"]] + [[m["metodo"], _formatear_monto(m["monto"])] for m in arqueo["porMetodo"]]
    if len(filas) == 1:
        filas.append(["Sin liquidaciones registradas", _formatear_monto(0)])
    el.append(_tabla(filas, [110 * mm, 62 * mm]))

    el.append(Paragraph("Detalle por pedido", h2))
    filas = [["N.°", "Cliente", "Total", "Adelanto", "Liquid.", "Saldo", "Cuadra"]]
    for p in arqueo["pedidos"]:
        filas.append([
            str(p["id"]), p["cliente"][:22], f"{p['total']:.2f}", f"{p['adelanto']:.2f}",
            f"{p['liquidacion']:.2f}", f"{p['saldo']:.2f}", "Sí" if p["cuadra"] else "NO",
        ])
    if len(filas) == 1:
        filas.append(["—", "Sin pedidos para esta fecha", "", "", "", "", ""])
    td = _tabla(filas, [14 * mm, 52 * mm, 24 * mm, 24 * mm, 24 * mm, 22 * mm, 14 * mm], alinear_derecha_desde=2)
    for i, p in enumerate(arqueo["pedidos"], start=1):
        if not p["cuadra"]:
            td.setStyle(TableStyle([("TEXTCOLOR", (0, i), (-1, i), ROJO)]))
    el.append(td)

    el += [Spacer(1, 10 * mm),
           Paragraph("Documento interno de control de caja. No reemplaza boleta ni factura electrónica.", pie)]
    doc.build(el)
    buffer.seek(0)
    return buffer
