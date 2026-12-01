import base64
import json
import logging
import random
from datetime import datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO

from PIL import Image, ImageDraw, ImageFont, ImageOps, UnidentifiedImageError
from django.contrib import messages
from django.core.exceptions import ValidationError
from django.http import HttpResponse, JsonResponse
from django.shortcuts import redirect, render
from django.urls import reverse
from django.utils import timezone
from django.views.decorators.http import require_POST

from .forms import LoginForm, PedidoForm, ProductoForm, RegistroPagoForm, ReprogramarPedidoForm
from .arqueo import construir_arqueo
from .export_excel import (
    agregar_pedidos_decimal,
    generar_arqueo_excel,
    generar_reportes_excel,
)
from .models import PedidoDetalle, ProductoImagen
from .pdf_arqueo import generar_arqueo_pdf
from .pdf_recibo import generar_recibo_pdf
from .reportes import (
    RANGOS_VALIDOS,
    RANGO_PERSONALIZADO,
    agregar_pedidos,
    calcular_rango,
    calcular_rango_anterior,
    calcular_rango_anterior_personalizado,
)
from .services import (
    ApiClientError,
    actualizar_producto,
    actualizar_estado_pedido,
    crear_producto,
    listar_pedidos,
    listar_productos,
    login as api_login,
    logout as api_logout,
    obtener_comprobante,
    registrar_pago,
    registrar_pedido,
    reprogramar_pedido,
)

logger = logging.getLogger(__name__)

# SW-702 - Tipo MIME de los archivos .xlsx que se descargan.
XLSX_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX_PRODUCT_IMAGE_BYTES = 5 * 1024 * 1024
MAX_PRODUCT_IMAGE_PIXELS = 20_000_000
MAX_PRODUCT_ID_LENGTH = 100
PRODUCT_IMAGE_CONTENT_TYPES = {
    "JPEG": "image/jpeg",
    "PNG": "image/png",
    "WEBP": "image/webp",
}

ESTADO_COLOR_MAP = {
    "REGISTRADO": "#E8637A",
    "EN_PREPARACION": "#E8A33D",
    "LISTO": "#4CAF7D",
    "ENTREGADO": "#7A6F65",
    "ENTREGADA": "#7A6F65",
    "PAGADO": "#4CAF7D",
    "PAGADA": "#4CAF7D",
}

ESTADO_LABEL_MAP = {
    "REGISTRADO": "Pendiente",
    "EN_PREPARACION": "En preparación",
    "LISTO": "Listo para Entrega",
    "ENTREGADO": "Entregado",
    "ENTREGADA": "Entregado",
    "PAGADO": "Pagado",
    "PAGADA": "Pagado",
    "LIQUIDADO": "Pagado",
    "LIQUIDADA": "Pagado",
}

ESTADOS_PAGADOS = {"PAGADO", "PAGADA", "LIQUIDADO", "LIQUIDADA"}
ESTADOS_EDITABLES = {
    "REGISTRADO": "Pendiente",
    "EN_PREPARACION": "En Preparación",
    "LISTO": "Listo para Entrega",
    "ENTREGADO": "Entregado",
}

DEFAULT_ESTADO_COLOR = "#7A6F65"
MAX_PRODUCTOS_PEDIDOS_EN_SESION = 50


def _firma_pedido(pedido):
    nombre = " ".join(str(pedido.get("nombreCliente") or "").casefold().split())
    if not nombre:
        return ""
    telefono = "".join(caracter for caracter in str(pedido.get("telefonoCliente") or "") if caracter.isdigit())
    fecha = str(pedido.get("fechaEntrega") or "")[:10]
    horario = str(pedido.get("franjaHoraria") or "")[:5]
    return "|".join((nombre, telefono, fecha, horario))


def _guardar_productos_pedido(request, pedido_id, pedido, productos):
    if not productos:
        return

    pedido_id_texto = str(pedido_id or "")
    firma = _firma_pedido(pedido)
    if pedido_id_texto:
        PedidoDetalle.objects.update_or_create(
            pedido_id=pedido_id_texto,
            defaults={"firma": firma, "productos": productos},
        )

    registros = request.session.get("productos_por_pedido", [])
    if not isinstance(registros, list):
        registros = []
    firma_unica = (
        pedido_id_texto
        and firma
        and sum(
            isinstance(registro, dict) and registro.get("firma") == firma
            for registro in registros
        ) == 1
    )
    registros = [
        registro
        for registro in registros
        if isinstance(registro, dict)
        and not (
            pedido_id_texto
            and (
                registro.get("id") == pedido_id_texto
                or (firma_unica and registro.get("firma") == firma)
            )
        )
    ]
    registros.append(
        {
            "id": pedido_id_texto,
            "firma": firma,
            "productos": productos,
        }
    )
    request.session["productos_por_pedido"] = registros[-MAX_PRODUCTOS_PEDIDOS_EN_SESION:]


def _productos_guardados_para_pedido(request, pedido):
    registros = request.session.get("productos_por_pedido", [])
    if not isinstance(registros, list):
        registros = []
    pedido_id = str(pedido.get("idPedido") or "")
    firma = _firma_pedido(pedido)

    for registro in reversed(registros):
        if not isinstance(registro, dict):
            continue
        if pedido_id and registro.get("id") == pedido_id:
            productos = registro.get("productos")
            return productos if isinstance(productos, list) else []

    if pedido_id:
        detalle = PedidoDetalle.objects.filter(pedido_id=pedido_id).first()
        if detalle and isinstance(detalle.productos, list) and detalle.productos:
            return detalle.productos

    coincidencias = [
        registro
        for registro in registros
        if isinstance(registro, dict) and firma and registro.get("firma") == firma
    ]
    if len(coincidencias) == 1:
        productos = coincidencias[0].get("productos")
        return productos if isinstance(productos, list) else []

    if firma:
        detalles = PedidoDetalle.objects.filter(firma=firma)
        if detalles.count() == 1:
            detalle = detalles.first()
            if detalle and isinstance(detalle.productos, list):
                return detalle.productos
    return []


def _normalizar_estado(estado_raw):
    if not estado_raw:
        return ""
    texto = str(estado_raw).strip().upper().replace(" ", "_")
    reemplazos = {"Á": "A", "É": "E", "Í": "I", "Ó": "O", "Ú": "U"}
    for origen, destino in reemplazos.items():
        texto = texto.replace(origen, destino)
    texto = {
        "PENDIENTE": "REGISTRADO",
        "LISTO_PARA_ENTREGA": "LISTO",
    }.get(texto, texto)
    return texto


def _productos_del_pedido(pedido):
    productos_raw = next(
        (
            pedido.get(campo)
            for campo in (
                "productos",
                "productosPedido",
                "pedidoProductos",
                "detalles",
                "detalleProductos",
                "detallesPedido",
                "detallePedido",
                "items",
            )
            if isinstance(pedido.get(campo), (list, str)) and pedido.get(campo)
        ),
        [],
    )
    if isinstance(productos_raw, str):
        try:
            productos_decodificados = json.loads(productos_raw)
        except json.JSONDecodeError:
            productos_decodificados = None
        productos = productos_decodificados if isinstance(productos_decodificados, list) else [productos_raw]
    else:
        productos = productos_raw

    resultado = []
    for item in productos:
        if isinstance(item, str):
            nombre = item.strip()
            cantidad = None
            precio_unitario = None
            costo_extras = None
            subtotal = None
        elif isinstance(item, dict):
            producto = item.get("producto")
            producto = producto if isinstance(producto, dict) else {}
            nombre = (
                item.get("nombre")
                or item.get("nombreProducto")
                or item.get("productoNombre")
                or producto.get("nombre")
                or item.get("tipoProducto")
                or (item.get("producto") if isinstance(item.get("producto"), str) else "")
                or ""
            )
            cantidad = item.get(
                "cantidad",
                item.get("quantity", item.get("cantidadProducto", item.get("unidades"))),
            )
            nombre = str(nombre).strip()
            precio_unitario = item.get(
                "precioUnitario",
                item.get(
                    "precio_unitario",
                    item.get("precio", producto.get("precioUnitario", producto.get("precioBase"))),
                ),
            )
            costo_extras = item.get(
                "costoExtras",
                item.get("costo_extras", item.get("costoExtra")),
            )
            subtotal = item.get("subtotal", item.get("subTotal"))
        else:
            continue

        if not nombre:
            continue
        resultado.append(
            {
                "nombre": nombre,
                "cantidad": cantidad,
                "etiqueta": f"{nombre} × {cantidad}" if cantidad not in (None, "") else nombre,
                "precioUnitario": precio_unitario,
                "costoExtras": costo_extras,
                "subtotal": subtotal,
                "esDemo": item.get("esDemo") is True if isinstance(item, dict) else False,
            }
        )
    return resultado


def _pedido_a_evento(pedido):
    estado_key = _normalizar_estado(pedido.get("estado"))
    estado_label = ESTADO_LABEL_MAP.get(estado_key, pedido.get("estado") or "Sin estado")

    monto_total = pedido.get("montoTotal")
    monto_pagado = pedido.get("montoPagado")
    monto_adelanto = pedido.get("montoAdelanto")
    # SCRUM-98 - Si la API todavía no expone `saldoPendiente` directamente,
    # se calcula como respaldo a partir de montoTotal - montoAdelanto.
    saldo_pendiente = pedido.get("saldoPendiente")
    if saldo_pendiente is None and monto_total is not None:
        pago_acumulado = monto_pagado if monto_pagado is not None else monto_adelanto
        saldo_pendiente = float(monto_total) - float(pago_acumulado or 0)
    tiene_montos_pago = (
        saldo_pendiente is not None
        or (
            monto_total is not None
            and (monto_pagado is not None or monto_adelanto is not None)
        )
    )
    if saldo_pendiente is not None:
        esta_pagado = float(saldo_pendiente) <= 0
    elif tiene_montos_pago and monto_total is not None:
        esta_pagado = float(monto_total) <= float(monto_pagado or monto_adelanto or 0)
    else:
        esta_pagado = estado_key in ESTADOS_PAGADOS
    productos = _productos_del_pedido(pedido)
    producto_resumen = ", ".join(item["etiqueta"] for item in productos)
    if not producto_resumen:
        producto_resumen = pedido.get("tipoProducto") or ""

    return {
        "id": pedido.get("idPedido"),
        "title": f"{pedido.get('nombreCliente') or 'Cliente'} — {estado_label}",
        "start": pedido.get("fechaEntrega"),
        "color": ESTADO_COLOR_MAP.get(estado_key, DEFAULT_ESTADO_COLOR),
        "extendedProps": {
            "estado": estado_label,
            "estadoClave": estado_key,
            "pagado": esta_pagado,
            "pagoPendiente": not esta_pagado,
            "franjaHoraria": pedido.get("franjaHoraria"),
            "telefono": pedido.get("telefonoCliente"),
            "nombreCliente": pedido.get("nombreCliente"),
            "tipoProducto": producto_resumen,
            "productos": productos,
            "montoTotal": monto_total,
            "montoAdelanto": monto_adelanto,
            "saldoPendiente": saldo_pendiente,
            "fechaEntregaOriginal": pedido.get("fechaEntregaOriginal") or pedido.get("fechaEntrega"),
            # SCRUM-119/120 - se pasan si la API ya los expone (tras un pago);
            # si no existen todavía, el recibo simplemente los muestra vacíos.
            "montoPagado": monto_pagado,
            "metodoPago": pedido.get("metodoPago"),
        },
    }


def _generar_captcha_imagen(texto: str) -> str:
    width, height = 260, 96
    image = Image.new("RGB", (width, height), color=(246, 239, 233))
    draw = ImageDraw.Draw(image)

    for _ in range(26):
        x1 = random.randint(0, width)
        y1 = random.randint(0, height)
        x2 = random.randint(0, width)
        y2 = random.randint(0, height)
        draw.line((x1, y1, x2, y2), fill=(180, 157, 146), width=1)

    for _ in range(260):
        x = random.randint(0, width)
        y = random.randint(0, height)
        draw.point((x, y), fill=(140, 130, 120))

    font_candidates = [
        "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibri.ttf",
        "C:/Windows/Fonts/arialbd.ttf",
        "DejaVuSans-Bold.ttf",
        "DejaVuSans.ttf",
        "arial.ttf",
    ]
    font = None
    for candidate in font_candidates:
        try:
            font = ImageFont.truetype(candidate, 36)
            break
        except OSError:
            continue
    if font is None:
        font = ImageFont.load_default()

    base_colors = [(226, 110, 122), (86, 106, 130), (123, 78, 142), (83, 142, 124), (170, 101, 54)]

    for index, char in enumerate(texto):
        x = 20 + index * 40 + random.randint(-4, 4)
        y = 22 + random.randint(-8, 8)
        color = base_colors[index % len(base_colors)]
        draw.text((x, y), char, font=font, fill=color)
        # añadir ligera distorsión/rotación visual para parecer captcha más real
        if index % 2 == 0:
            draw.line((x, y + 18, x + 20, y + 8), fill=(80, 80, 80), width=1)

    buffer = BytesIO()
    image.save(buffer, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buffer.getvalue()).decode("ascii")


def _reset_login_challenge(request):
    letras = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    captcha_text = "".join(random.choice(letras) for _ in range(5))
    request.session["captcha_prompt"] = captcha_text
    request.session["captcha_answer"] = captcha_text
    request.session["captcha_image"] = _generar_captcha_imagen(captcha_text)
    return request.session["captcha_prompt"], request.session["captcha_answer"]


def _login_requires_captcha(request):
    fallos = int(request.session.get("login_fallidos", 0) or 0)
    return fallos >= 3


def login_view(request):
    require_captcha = _login_requires_captcha(request)
    if require_captcha and request.method == "GET":
        _reset_login_challenge(request)

    if request.method == "POST":
        form = LoginForm(
            request.POST,
            captcha_required=require_captcha,
            prompt=request.session.get("captcha_prompt"),
            answer=request.session.get("captcha_answer"),
        )
        if form.is_valid():
            payload = {
                "email": form.cleaned_data["email"],
                "password": form.cleaned_data["password"],
            }
            try:
                data = api_login(payload)
                request.session["jwt_token"] = data.get("token")
                request.session["usuario_email"] = data.get("email")
                request.session["usuario_rol"] = data.get("rol")
                request.session["login_fallidos"] = 0
                request.session.pop("captcha_prompt", None)
                request.session.pop("captcha_answer", None)
                request.session.pop("captcha_image", None)
                next_url = request.POST.get("next") or request.GET.get("next") or request.session.pop("login_next", None) or "calendario_pedidos"
                messages.success(request, "Sesión iniciada correctamente.")
                return redirect(next_url)
            except ApiClientError as exc:
                was_captcha_required = require_captcha
                request.session["login_fallidos"] = int(request.session.get("login_fallidos", 0) or 0) + 1
                messages.error(request, exc.mensaje if exc.mensaje else "Correo o contraseña incorrectos.")
                require_captcha = _login_requires_captcha(request)
                if require_captcha and not was_captcha_required:
                    _reset_login_challenge(request)
                form = LoginForm(
                    request.POST,
                    captcha_required=require_captcha,
                    prompt=request.session.get("captcha_prompt"),
                    answer=request.session.get("captcha_answer"),
                )
                return render(
                    request,
                    "core/login.html",
                    {
                        "form": form,
                        "next": request.POST.get("next") or request.GET.get("next"),
                        "captcha_image": request.session.get("captcha_image"),
                    },
                )
        else:
            if require_captcha and form.has_error("captcha"):
                _reset_login_challenge(request)
            return render(
                request,
                "core/login.html",
                {
                    "form": form,
                    "next": request.POST.get("next") or request.GET.get("next"),
                    "captcha_image": request.session.get("captcha_image"),
                },
            )
    else:
        form = LoginForm(captcha_required=require_captcha, prompt=request.session.get("captcha_prompt"), answer=request.session.get("captcha_answer"))

    return render(
        request,
        "core/login.html",
        {
            "form": form,
            "next": request.GET.get("next"),
            "captcha_image": request.session.get("captcha_image"),
        },
    )


def logout_view(request):
    # SCRUM-150 (SW-701) - Antes de borrar la sesión local se le avisa a la
    # API para que agregue el JWT a su lista negra y deje de ser válido.
    # api_logout nunca lanza excepciones: si la API falla, igual se cierra
    # la sesión en Django.
    api_logout(request.session.get("jwt_token"))
    request.session.flush()
    messages.success(request, "Sesión cerrada.")
    return redirect("login")


def pedido_form(request):
    # SCRUM-99 (fix conexión) - Este formulario llama a un endpoint de
    # Spring Boot protegido (POST /api/pedidos requiere JWT según
    # SecurityConfig). Antes se llamaba sin sesión ni token, así que la
    # API devolvía 401 y el pedido nunca se guardaba. Ahora se exige una
    # sesión activa, igual que en calendario_pedidos/registrar_pago_view.
    token = request.session.get("jwt_token")
    if not token:
        messages.error(request, "Inicia sesión para registrar un pedido.")
        return redirect("login")

    if request.method == "POST":
        form = PedidoForm(request.POST, request.FILES)
        if form.is_valid():
            payload = form.to_api_payload()
            try:
                resultado = registrar_pedido(payload, token=token)
                pedido_creado = resultado.get("pedido") if isinstance(resultado, dict) else None
                pedido_creado = pedido_creado if isinstance(pedido_creado, dict) else {}
                pedido_id = (
                    resultado.get("idPedido")
                    or resultado.get("id")
                    or pedido_creado.get("idPedido")
                    or pedido_creado.get("id")
                    if isinstance(resultado, dict)
                    else ""
                )
                pedido_info = {
                    "nombreCliente": payload["nombreCliente"],
                    "telefonoCliente": payload["telefonoCliente"],
                    "fechaEntrega": payload["fechaEntrega"],
                    "franjaHoraria": payload["franjaHoraria"],
                }
                _guardar_productos_pedido(
                    request, pedido_id, pedido_info, payload["productos"]
                )
                messages.success(request, "El pedido se registró correctamente.")
                return redirect("pedido_form")
            except ApiClientError as exc:
                messages.error(request, exc.mensaje)
    else:
        form = PedidoForm()

    return render(request, "core/pedido_form.html", {"form": form})


def calendario_pedidos(request):
    return render(request, "core/calendario.html")


def eventos_pedidos_json(request):
    token = request.session.get("jwt_token")
    if not token:
        return JsonResponse(
            {"error": "No hay una sesión activa. Inicia sesión para ver el calendario."},
            status=401,
        )

    # SCRUM-99 (fix conexión, parte 2) - El endpoint real del backend es
    # /pedidos/agenda y exige rango de fechas. FullCalendar manda el rango
    # visible como "desde"/"hasta" (ver calendario.html).
    fecha_inicio = request.GET.get("desde")
    fecha_fin = request.GET.get("hasta")
    if not fecha_inicio or not fecha_fin:
        return JsonResponse({"error": "Faltan las fechas del rango a consultar."}, status=400)

    try:
        pedidos = listar_pedidos(token, fecha_inicio, fecha_fin)
    except ApiClientError as exc:
        return JsonResponse({"error": exc.mensaje}, status=exc.status_code or 502)

    eventos = []
    for pedido in pedidos:
        productos = _productos_del_pedido(pedido)
        if not productos:
            productos = _productos_guardados_para_pedido(request, pedido)
        _guardar_productos_pedido(
            request, pedido.get("idPedido"), pedido, productos
        )
        pedido_con_productos = {**pedido, "productos": productos}
        eventos.append(_pedido_a_evento(pedido_con_productos))
    return JsonResponse(eventos, safe=False)


@require_POST
def actualizar_estado_pedido_view(request, pedido_id):
    token = request.session.get("jwt_token")
    if not token:
        return JsonResponse(
            {"error": "No hay una sesión activa. Inicia sesión para cambiar el estado."},
            status=401,
        )

    try:
        body = json.loads(request.body.decode("utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError):
        return JsonResponse({"error": "Solicitud inválida."}, status=400)

    estado = body.get("estado") if isinstance(body, dict) else None
    if not isinstance(estado, str) or estado not in ESTADOS_EDITABLES:
        return JsonResponse(
            {"error": "Selecciona un estado válido para el pedido."},
            status=400,
        )

    try:
        resultado = actualizar_estado_pedido(
            pedido_id, ESTADOS_EDITABLES[estado], token=token
        )
    except ApiClientError as exc:
        return JsonResponse({"error": exc.mensaje}, status=exc.status_code or 502)

    estado_api = resultado.get("estado") if isinstance(resultado, dict) else None
    estado_resultado = _normalizar_estado(estado_api)
    if estado_resultado not in ESTADOS_EDITABLES:
        estado_resultado = estado
    return JsonResponse(
        {
            "mensaje": "Estado del pedido actualizado correctamente.",
            "estado": estado_resultado,
            "estadoLabel": ESTADOS_EDITABLES[estado_resultado],
        }
    )


@require_POST
def reprogramar_pedido_view(request, pedido_id):
    token = request.session.get("jwt_token")
    if not token:
        return JsonResponse(
            {"error": "Tu sesión venció. Inicia sesión nuevamente."},
            status=401,
        )

    try:
        body = json.loads(request.body.decode("utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError):
        return JsonResponse({"error": "Selecciona una fecha válida."}, status=400)

    form = ReprogramarPedidoForm(body if isinstance(body, dict) else {})
    if not form.is_valid():
        return JsonResponse(
            {"error": form.errors["fecha_entrega"][0]},
            status=400,
        )

    try:
        resultado = reprogramar_pedido(
            pedido_id,
            form.cleaned_data["fecha_entrega"].isoformat(),
            token=token,
        )
    except ApiClientError as exc:
        return JsonResponse({"error": exc.mensaje}, status=exc.status_code or 502)

    return JsonResponse(
        {
            "mensaje": "La fecha de entrega se actualizó correctamente.",
            "fechaEntrega": resultado.get("fechaEntrega")
            or form.cleaned_data["fecha_entrega"].isoformat(),
            "fechaEntregaOriginal": resultado.get("fechaEntregaOriginal"),
        }
    )


@require_POST
def registrar_pago_view(request, pedido_id):
    """
    SCRUM-97 - Recibe el método de pago y el monto cobrado desde el modal
    del calendario (petición AJAX en JSON) y los envía a la API REST.

    SCRUM-98 - Devuelve el comprobante visual (saldoPendiente) para que el
    frontend lo muestre en el resumen del pedido tras la liquidación.
    """
    token = request.session.get("jwt_token")
    if not token:
        return JsonResponse(
            {"error": "No hay una sesión activa. Inicia sesión para registrar pagos."},
            status=401,
        )

    try:
        body = json.loads(request.body.decode("utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError):
        return JsonResponse({"error": "Solicitud inválida."}, status=400)

    form = RegistroPagoForm(body)
    if not form.is_valid():
        errores = {campo: lista_errores[0] for campo, lista_errores in form.errors.items()}
        return JsonResponse({"error": "Revisa los datos del pago.", "errores": errores}, status=400)

    try:
        payload = form.to_api_payload()
        resultado = registrar_pago(pedido_id, payload, token=token)
    except ApiClientError as exc:
        return JsonResponse({"error": exc.mensaje}, status=exc.status_code or 502)

    monto_pagado = resultado.get("montoPagado")
    if monto_pagado is None:
        monto_pagado = resultado.get("montoAdelanto")
    saldo_pendiente = resultado.get("saldoPendiente")
    if saldo_pendiente is None and resultado.get("montoTotal") is not None and monto_pagado is not None:
        try:
            saldo_pendiente = float(Decimal(str(resultado["montoTotal"])) - Decimal(str(monto_pagado)))
        except (InvalidOperation, TypeError, ValueError):
            saldo_pendiente = None
    if saldo_pendiente is None or monto_pagado is None:
        logger.error("La API registró el pago %s sin devolver el saldo actualizado.", pedido_id)
        return JsonResponse(
            {
                "error": (
                    "El pago pudo haberse registrado, pero no pudimos confirmar el saldo. "
                    "Actualiza el calendario antes de volver a intentarlo."
                )
            },
            status=502,
        )

    return JsonResponse(
        {
            "mensaje": "Pago registrado correctamente.",
            "saldoPendiente": saldo_pendiente,
            "montoPagado": monto_pagado,
            "montoTotal": resultado.get("montoTotal"),
            "estado": resultado.get("estado"),
            "metodoPago": resultado.get("metodoPago") or payload["metodoPago"],
        },
        status=201,
    )


def recibo_pedido_pdf(request, pedido_id):
    """
    SCRUM-119 / SCRUM-120 - Renderiza en PDF (ReportLab) el recibo de pago
    de un pedido puntual, con la paleta de colores corporativa.

    Usa el detalle actual del pedido enviado desde el calendario y la copia
    de sesión como respaldo para que los pedidos anteriores también puedan
    imprimir sus productos cuando la agenda de la API los incluye.
    """
    token = request.session.get("jwt_token")
    if not token:
        messages.error(request, "Inicia sesión para descargar el recibo.")
        return redirect("login")

    try:
        comprobante = obtener_comprobante(pedido_id, token=token)
    except ApiClientError as exc:
        return render(
            request,
            "core/error.html",
            {
                "titulo": "No pudimos preparar el recibo",
                "mensaje": exc.mensaje,
                "url_inicio": reverse("pedido_form"),
            },
            status=exc.status_code or 502,
        )
    if not isinstance(comprobante, dict):
        logger.error("La API devolvió un comprobante inválido para el pedido %s.", pedido_id)
        return render(
            request,
            "core/error.html",
            {
                "titulo": "No pudimos preparar el recibo",
                "mensaje": "Actualiza la página e inténtalo nuevamente.",
                "url_inicio": reverse("pedido_form"),
            },
            status=502,
        )

    try:
        saldo_verificado = Decimal(str(comprobante.get("saldoPendiente")))
    except (InvalidOperation, TypeError, ValueError):
        saldo_verificado = None
    if saldo_verificado is None:
        logger.error("El comprobante del pedido %s no contiene un saldo verificable.", pedido_id)
        return render(
            request,
            "core/error.html",
            {
                "titulo": "No pudimos verificar el pago",
                "mensaje": "Actualiza la página e inténtalo nuevamente.",
                "url_inicio": reverse("pedido_form"),
            },
            status=502,
        )
    if saldo_verificado > 0:
        return render(
            request,
            "core/error.html",
            {
                "titulo": "El pedido aún tiene saldo pendiente",
                "mensaje": f"El recibo estará disponible cuando se complete el pago. Falta pagar S/ {saldo_verificado:.2f}.",
                "url_inicio": reverse("calendario_pedidos"),
            },
            status=400,
        )

    valores = request.POST if request.method == "POST" else request.GET
    productos = _productos_del_pedido({"productos": comprobante.get("productos")})
    productos_json = valores.get("productos")
    if not productos and productos_json:
        try:
            productos_enviados = json.loads(productos_json)
        except json.JSONDecodeError:
            return JsonResponse({"error": "El detalle de productos del recibo no es válido."}, status=400)
        if not isinstance(productos_enviados, list):
            return JsonResponse({"error": "El detalle de productos del recibo no es válido."}, status=400)
        productos = _productos_del_pedido({"productos": productos_enviados})

    if not productos:
        productos = _productos_guardados_para_pedido(
            request, {"idPedido": pedido_id}
        )

    monto_pagado = comprobante.get("montoAdelanto", 0)
    metodo_pago = (comprobante.get("metodoPago") or valores.get("metodo") or "").strip().upper()
    metodos_pago = {
        "YAPE": "Yape",
        "PLIN": "Plin",
        "EFECTIVO": "Efectivo",
        "TRANSFERENCIA": "Transferencia",
    }
    datos = {
        "pedido_id": pedido_id,
        "cliente": comprobante.get("nombreCliente") or valores.get("cliente") or "Cliente",
        "telefono": comprobante.get("telefonoCliente") or valores.get("telefono") or "—",
        "producto": valores.get("producto") or "—",
        "estado": comprobante.get("estado") or valores.get("estado") or "—",
        "fecha_entrega": comprobante.get("fechaEntrega") or valores.get("fecha") or "",
        "franja": comprobante.get("franjaHoraria") or valores.get("franja") or "—",
        "metodo_pago": metodos_pago.get(metodo_pago, "No registrado"),
        "monto_total": comprobante.get("montoTotal") or valores.get("montoTotal") or 0,
        "monto_pagado": monto_pagado,
        "saldo_pendiente": saldo_verificado,
        "productos": productos,
        "emitido_el": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }

    buffer = generar_recibo_pdf(datos)
    response = HttpResponse(buffer, content_type="application/pdf")
    response["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response["Pragma"] = "no-cache"
    response["Expires"] = "0"
    # inline (no attachment): abre en el visor del navegador, que ya trae
    # sus propios botones de Descargar e Imprimir sobre el PDF.
    response["Content-Disposition"] = f'inline; filename="recibo_pedido_{pedido_id}.pdf"'
    return response


def _sesion_requerida(request):
    """SCRUM-124 - Devuelve el token de sesión, o None si no hay sesión activa."""
    return request.session.get("jwt_token")


def catalogo_productos(request):
    """SCRUM-124 - Página del módulo de catálogo (tabla paginada + modal)."""
    token = _sesion_requerida(request)
    if not token:
        messages.error(request, "Inicia sesión para ver el catálogo.")
        return redirect("login")

    return render(request, "core/catalogo.html", {"form": ProductoForm()})


def catalogo_productos_json(request):
    """SCRUM-124 - Lista paginada del catálogo (para la tabla, vía AJAX)."""
    token = _sesion_requerida(request)
    if not token:
        return JsonResponse({"error": "No hay una sesión activa."}, status=401)

    try:
        page = int(request.GET.get("page", 0))
    except ValueError:
        page = 0

    try:
        pagina = listar_productos(token, page=page, size=10)
    except ApiClientError as exc:
        return JsonResponse({"error": exc.mensaje}, status=exc.status_code or 502)

    for producto in pagina["content"]:
        if producto.get("activo") is None:
            producto["activo"] = True

    ids_producto = [
        str(producto["idProducto"])
        for producto in pagina["content"]
        if producto.get("idProducto") is not None
    ]
    imagenes = {
        imagen.producto_id: imagen.actualizado_en.timestamp()
        for imagen in ProductoImagen.objects.filter(producto_id__in=ids_producto)
    }
    for producto in pagina["content"]:
        producto_id = producto.get("idProducto")
        if producto_id is not None and str(producto_id) in imagenes:
            url = reverse("catalogo_producto_imagen", kwargs={"producto_id": producto_id})
            producto["imagenUrl"] = f"{url}?v={imagenes[str(producto_id)]:.6f}"

    response = JsonResponse(pagina)
    response["Cache-Control"] = "no-store"
    return response


def catalogo_producto_imagen(request, producto_id):
    """Sirve y administra la foto de un producto sin depender del almacenamiento del backend."""
    if not _sesion_requerida(request):
        return JsonResponse({"error": "No hay una sesión activa."}, status=401)
    if len(producto_id) > MAX_PRODUCT_ID_LENGTH:
        return JsonResponse({"error": "El identificador del producto no es válido."}, status=400)

    if request.method == "GET":
        try:
            imagen = ProductoImagen.objects.get(producto_id=producto_id)
        except ProductoImagen.DoesNotExist:
            return JsonResponse({"error": "El producto no tiene una foto."}, status=404)

        response = HttpResponse(imagen.imagen, content_type=imagen.content_type)
        response["Cache-Control"] = "private, max-age=31536000, immutable"
        response["X-Content-Type-Options"] = "nosniff"
        return response

    if request.method != "POST":
        return JsonResponse({"error": "Método no permitido."}, status=405)

    if request.POST.get("eliminar") == "true":
        ProductoImagen.objects.filter(producto_id=producto_id).delete()
        return JsonResponse({"eliminada": True})

    archivo = request.FILES.get("imagen")
    if not archivo:
        return JsonResponse({"error": "Selecciona una foto para el producto."}, status=400)
    if archivo.size > MAX_PRODUCT_IMAGE_BYTES:
        return JsonResponse({"error": "La foto debe pesar menos de 5 MB."}, status=400)

    imagen_webp = BytesIO()
    try:
        with Image.open(archivo) as imagen:
            formato = imagen.format
            if formato not in PRODUCT_IMAGE_CONTENT_TYPES:
                raise ValidationError("Usa una imagen JPG, PNG o WebP.")
            if getattr(imagen, "n_frames", 1) != 1:
                raise ValidationError("La foto debe ser una imagen fija, no animada.")
            if imagen.width * imagen.height > MAX_PRODUCT_IMAGE_PIXELS:
                raise ValidationError("La foto tiene demasiada resolución.")
            imagen.load()
            imagen = ImageOps.exif_transpose(imagen)
            modo = "RGBA" if "A" in imagen.getbands() else "RGB"
            imagen.convert(modo).save(imagen_webp, format="WEBP", quality=85, method=6)
    except (UnidentifiedImageError, OSError, ValueError, Image.DecompressionBombError):
        return JsonResponse({"error": "El archivo no contiene una imagen válida."}, status=400)
    except ValidationError as exc:
        return JsonResponse({"error": exc.messages[0]}, status=400)

    ProductoImagen.objects.update_or_create(
        producto_id=producto_id,
        defaults={
            "imagen": imagen_webp.getvalue(),
            "content_type": "image/webp",
        },
    )
    return JsonResponse({
        "imagenUrl": reverse("catalogo_producto_imagen", kwargs={"producto_id": producto_id}),
        "contentType": "image/webp",
    })


@require_POST
def catalogo_producto_crear(request):
    """SCRUM-124 - Crea un producto nuevo en el catálogo (modal de registro)."""
    token = _sesion_requerida(request)
    if not token:
        return JsonResponse({"error": "No hay una sesión activa."}, status=401)

    try:
        body = json.loads(request.body.decode("utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError):
        return JsonResponse({"error": "Solicitud inválida."}, status=400)

    form = ProductoForm(body)
    if not form.is_valid():
        errores = {campo: lista[0] for campo, lista in form.errors.items()}
        return JsonResponse({"error": "Revisa los datos del producto.", "errores": errores}, status=400)

    try:
        producto = crear_producto(form.to_api_payload(), token=token)
    except ApiClientError as exc:
        return JsonResponse({"error": exc.mensaje}, status=exc.status_code or 502)

    return JsonResponse(producto, status=201)


@require_POST
def catalogo_producto_editar(request, producto_id):
    """SCRUM-124 - Edita un producto existente del catálogo (modal de edición)."""
    token = _sesion_requerida(request)
    if not token:
        return JsonResponse({"error": "No hay una sesión activa."}, status=401)

    try:
        body = json.loads(request.body.decode("utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError):
        return JsonResponse({"error": "Solicitud inválida."}, status=400)

    form = ProductoForm(body)
    if not form.is_valid():
        errores = {campo: lista[0] for campo, lista in form.errors.items()}
        return JsonResponse({"error": "Revisa los datos del producto.", "errores": errores}, status=400)

    try:
        producto = actualizar_producto(producto_id, form.to_api_payload(), token=token)
    except ApiClientError as exc:
        return JsonResponse({"error": exc.mensaje}, status=exc.status_code or 502)

    return JsonResponse(producto)


def productos_activos_json(request):
    """
    SCRUM-125 - Lista simple (sin paginar) de productos activos del
    catálogo, para el selector dinámico al crear un pedido nuevo.
    """
    token = _sesion_requerida(request)
    if not token:
        return JsonResponse({"error": "No hay una sesión activa."}, status=401)

    try:
        # size=100: suficiente para un selector; el catálogo completo con
        # paginación real vive en /catalogo/ (SCRUM-124).
        pagina = listar_productos(token, page=0, size=100, solo_activos=True)
    except ApiClientError as exc:
        return JsonResponse({"error": exc.mensaje}, status=exc.status_code or 502)

    return JsonResponse(pagina.get("content", []), safe=False)


def _rango_reportes_desde_request(request):
    rango = request.GET.get("rango", "semana")
    if rango in RANGOS_VALIDOS:
        inicio, fin = calcular_rango(rango, timezone.localdate())
        return rango, inicio, fin, None
    if rango != RANGO_PERSONALIZADO:
        return rango, None, None, "Rango no válido. Usa semana, mes o personalizado."

    try:
        inicio = datetime.strptime(request.GET.get("desde", ""), "%Y-%m-%d").date()
        fin = datetime.strptime(request.GET.get("hasta", ""), "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return rango, None, None, "Selecciona una fecha de inicio y una fecha de fin válidas."
    if fin < inicio:
        return rango, None, None, "La fecha de fin no puede ser anterior a la fecha de inicio."
    return rango, inicio, fin, None


def reportes_dashboard(request):
    """SCRUM-131 / SCRUM-136 - Página del dashboard de reportes (Chart.js)."""
    if not _sesion_requerida(request):
        messages.error(request, "Inicia sesión para ver los reportes.")
        return redirect("login")

    return render(request, "core/reportes.html")


def reportes_datos_json(request):
    """
    SCRUM-131 - Datos agregados para los gráficos, filtrados por rango.

    ?rango=semana | mes | personalizado. Reutiliza GET /pedidos/agenda con
    el rango indicado, así no hace falta un endpoint nuevo en el backend.
    """
    token = _sesion_requerida(request)
    if not token:
        return JsonResponse({"error": "No hay una sesión activa."}, status=401)

    rango, inicio, fin, error = _rango_reportes_desde_request(request)
    if error:
        return JsonResponse({"error": error}, status=400)
    if rango == RANGO_PERSONALIZADO:
        inicio_anterior, fin_anterior = calcular_rango_anterior_personalizado(inicio, fin)
    else:
        inicio_anterior, fin_anterior = calcular_rango_anterior(rango, inicio)
    try:
        pedidos = listar_pedidos(token, inicio.isoformat(), fin.isoformat())
        pedidos_anteriores = listar_pedidos(token, inicio_anterior.isoformat(), fin_anterior.isoformat())
    except ApiClientError as exc:
        return JsonResponse({"error": exc.mensaje}, status=exc.status_code or 502)

    datos = agregar_pedidos(pedidos, inicio, fin)
    datos_anteriores = agregar_pedidos(pedidos_anteriores, inicio_anterior, fin_anterior)
    ventas_previas = datos_anteriores["totalVentas"]
    pedidos_previos = datos_anteriores["totalPedidos"]
    datos["comparacion"] = {
        "inicio": inicio_anterior.isoformat(),
        "fin": fin_anterior.isoformat(),
        "totalVentas": ventas_previas,
        "totalPedidos": pedidos_previos,
        "diferenciaVentas": round(datos["totalVentas"] - ventas_previas, 2),
        "variacionVentas": (
            round((datos["totalVentas"] - ventas_previas) / ventas_previas * 100, 1)
            if ventas_previas else None
        ),
        "variacionPedidos": (
            round((datos["totalPedidos"] - pedidos_previos) / pedidos_previos * 100, 1)
            if pedidos_previos else None
        ),
    }
    datos["rango"] = rango
    return JsonResponse(datos)


def _arqueo_del_dia(request):
    """SCRUM-132 - Obtiene y consolida los pedidos de la fecha pedida (por defecto hoy)."""
    token = _sesion_requerida(request)
    if not token:
        return None, None, "login"

    fecha = request.GET.get("fecha") or timezone.localdate().isoformat()
    try:
        datetime.strptime(fecha, "%Y-%m-%d")
    except ValueError:
        return None, fecha, "Fecha no válida. Usa el formato AAAA-MM-DD."

    try:
        # SCRUM-156 - decimal=True: los montos llegan como Decimal (sin float)
        # para que pantalla, PDF y Excel muestren exactamente las mismas cifras.
        pedidos = listar_pedidos(token, fecha, fecha, decimal=True)
    except ApiClientError as exc:
        return None, fecha, exc.mensaje

    return construir_arqueo(pedidos, fecha), fecha, None


def arqueo_caja(request):
    """SCRUM-140 - Vista de arqueo de caja con tablas de resumen del día."""
    arqueo, fecha, error = _arqueo_del_dia(request)
    if error == "login":
        messages.error(request, "Inicia sesión para ver el arqueo de caja.")
        return redirect("login")
    return render(request, "core/arqueo.html", {"arqueo": arqueo, "fecha": fecha, "error": error})


def arqueo_caja_pdf(request):
    """SCRUM-140 - Exporta/imprime el balance diario en PDF (se abre inline en el navegador)."""
    arqueo, fecha, error = _arqueo_del_dia(request)
    if error == "login":
        messages.error(request, "Inicia sesión para exportar el arqueo.")
        return redirect("login")
    if error:
        messages.error(request, error)
        return redirect("arqueo_caja")

    response = HttpResponse(generar_arqueo_pdf(arqueo), content_type="application/pdf")
    response["Content-Disposition"] = f'inline; filename="arqueo_caja_{fecha}.pdf"'
    return response


def arqueo_caja_excel(request):
    """SW-702 - Descarga el cierre diario de caja (SW-303) como archivo Excel (.xlsx)."""
    arqueo, fecha, error = _arqueo_del_dia(request)
    if error == "login":
        messages.error(request, "Inicia sesión para exportar el arqueo.")
        return redirect("login")
    if error:
        messages.error(request, error)
        return redirect("arqueo_caja")

    response = HttpResponse(generar_arqueo_excel(arqueo).getvalue(), content_type=XLSX_CONTENT_TYPE)
    response["Content-Disposition"] = f'attachment; filename="arqueo_caja_{fecha}.xlsx"'
    return response


def reportes_excel(request):
    """
    SW-702 - Descarga el dashboard de reportes de ventas (SW-601) como Excel.

    Usa el mismo rango y parámetros que reportes_datos_json.
    """
    token = _sesion_requerida(request)
    if not token:
        messages.error(request, "Inicia sesión para exportar los reportes.")
        return redirect("login")

    rango, inicio, fin, error = _rango_reportes_desde_request(request)
    if error:
        messages.error(request, error)
        return redirect("reportes_dashboard")

    try:
        # SCRUM-156 - decimal=True: los montos no pasan por float.
        pedidos = listar_pedidos(token, inicio.isoformat(), fin.isoformat(), decimal=True)
    except ApiClientError as exc:
        messages.error(request, exc.mensaje)
        return redirect("reportes_dashboard")

    datos = agregar_pedidos_decimal(pedidos, inicio, fin)
    response = HttpResponse(generar_reportes_excel(datos, rango).getvalue(), content_type=XLSX_CONTENT_TYPE)
    response["Content-Disposition"] = (
        f'attachment; filename="reportes_ventas_{rango}_{inicio.isoformat()}_{fin.isoformat()}.xlsx"'
    )
    return response


def _render_error(request, status, titulo, mensaje):
    return render(
        request,
        "core/error.html",
        {
            "titulo": titulo,
            "mensaje": mensaje,
            "url_inicio": reverse("pedido_form"),
        },
        status=status,
    )


def error_400(request, exception):
    logger.warning("Solicitud inválida en %s", request.path)
    return _render_error(
        request,
        400,
        "No pudimos procesar la solicitud",
        "Revisa la información e inténtalo nuevamente.",
    )


def error_403(request, exception):
    return _render_error(
        request,
        403,
        "No tienes acceso a esta página",
        "Inicia sesión con una cuenta autorizada o vuelve al inicio.",
    )


def error_404(request, exception):
    logger.info("No se encontró la página solicitada: %s", request.path)
    return _render_error(
        request,
        404,
        "No encontramos lo que buscas",
        "Vuelve al inicio e inténtalo de nuevo.",
    )


def error_500(request):
    logger.error("Error interno al atender %s", request.path)
    return _render_error(
        request,
        500,
        "Tuvimos un inconveniente",
        "No pudimos completar la solicitud. Inténtalo nuevamente más tarde.",
    )


def csrf_failure(request, reason=""):
    logger.warning("No se pudo validar la solicitud del formulario en %s", request.path)
    return _render_error(
        request,
        403,
        "No pudimos validar el formulario",
        "Actualiza la página e inténtalo nuevamente.",
    )
