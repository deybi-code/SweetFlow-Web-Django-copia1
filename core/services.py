"""
SCRUM-82 - Integrar el consumo HTTP en Django usando la librería `requests`
para enviar el payload JSON hacia la API REST (Spring Boot).
"""

import logging
from decimal import Decimal

import requests
from django.conf import settings

logger = logging.getLogger(__name__)

# SCRUM-150 (SW-701) - Ruta de la API que agrega el JWT a la lista negra al
# cerrar sesión. Si el backend la publica con otro nombre, solo se cambia aquí.
ENDPOINT_LOGOUT = "/auth/logout"
TIMEOUT_LOGOUT_SEGUNDOS = 10

# SCRUM-99 (fix conexión) - Se sube el timeout porque la base de datos
# PostgreSQL en Render (plan gratuito) puede "dormirse" por inactividad y
# tardar unos segundos en responder al primer request tras el arranque
# del backend Spring Boot.
TIMEOUT_SEGUNDOS = 25


class ApiClientError(Exception):
    """Error genérico al comunicarse con la API REST (Spring Boot)."""

    def __init__(self, mensaje, status_code=None):
        super().__init__(mensaje)
        self.mensaje = mensaje
        self.status_code = status_code


def _mensaje_error_usuario(status_code, detalle="") -> str:
    if status_code == 400:
        if detalle.startswith("El monto supera lo que falta por pagar"):
            return detalle[:200]
        if detalle.startswith("La fecha solo puede cambiarse"):
            return detalle[:200]
        return "No se pudo completar la solicitud. Revisa los datos e inténtalo de nuevo."
    if status_code == 401:
        return "Tu sesión venció. Inicia sesión nuevamente."
    if status_code == 403:
        return "No tienes permiso para realizar esta acción."
    if status_code == 404:
        return "No encontramos el pedido solicitado. Actualiza la página e inténtalo de nuevo."
    if status_code == 409:
        return "No se pudo completar la solicitud porque los datos cambiaron. Actualiza la página e inténtalo de nuevo."
    if status_code and status_code >= 500:
        return "El servicio no está disponible por el momento. Inténtalo nuevamente más tarde."
    return "No pudimos completar la solicitud. Inténtalo nuevamente."


def _detalle_error(response) -> str:
    try:
        respuesta_error = response.json()
    except ValueError:
        respuesta_error = None
    if isinstance(respuesta_error, dict):
        for campo in ("mensaje", "message", "detail", "error"):
            valor = respuesta_error.get(campo)
            if isinstance(valor, str) and valor.strip():
                return valor.strip()[:300]
    elif response.text.strip() and not response.text.lstrip().startswith("<"):
        return response.text.strip()[:300]
    return ""


def _post(endpoint: str, payload: dict, token: str | None = None) -> dict:
    url = f"{settings.SPRING_BOOT_API_URL.rstrip('/')}{endpoint}"

    headers = {"Content-Type": "application/json"}
    if token:
        headers["Authorization"] = f"Bearer {token}"

    try:
        response = requests.post(url, json=payload, headers=headers, timeout=TIMEOUT_SEGUNDOS)
    except requests.exceptions.Timeout as exc:
        logger.error("Timeout al conectar con %s: %s", url, exc)
        raise ApiClientError(
            "El servicio tardó demasiado en responder. Intenta nuevamente en unos minutos."
        ) from exc
    except requests.exceptions.ConnectionError as exc:
        logger.error("No se pudo conectar con %s: %s", url, exc)
        raise ApiClientError(
            "No pudimos conectar con el servicio. Inténtalo nuevamente en unos minutos."
        ) from exc
    except requests.exceptions.RequestException as exc:
        logger.error("Error inesperado al llamar a %s: %s", url, exc)
        raise ApiClientError("Ocurrió un error inesperado al comunicarse con el servicio.") from exc

    if response.status_code not in (200, 201):
        logger.warning("La API respondió %s en %s: %s", response.status_code, url, response.text)
        detalle = _detalle_error(response)
        raise ApiClientError(
            _mensaje_error_usuario(response.status_code, detalle),
            status_code=response.status_code,
        )

    try:
        return response.json()
    except ValueError:
        return {}


def _put(endpoint: str, payload: dict, token: str | None = None) -> dict:
    """SCRUM-124 - Igual que _post, pero para actualizar el catálogo (PUT)."""
    url = f"{settings.SPRING_BOOT_API_URL.rstrip('/')}{endpoint}"

    headers = {"Content-Type": "application/json"}
    if token:
        headers["Authorization"] = f"Bearer {token}"

    try:
        response = requests.put(url, json=payload, headers=headers, timeout=TIMEOUT_SEGUNDOS)
    except requests.exceptions.Timeout as exc:
        logger.error("Timeout al conectar con %s: %s", url, exc)
        raise ApiClientError(
            "El servicio tardó demasiado en responder. Intenta nuevamente en unos minutos."
        ) from exc
    except requests.exceptions.ConnectionError as exc:
        logger.error("No se pudo conectar con %s: %s", url, exc)
        raise ApiClientError(
            "No pudimos conectar con el servicio. Inténtalo nuevamente en unos minutos."
        ) from exc
    except requests.exceptions.RequestException as exc:
        logger.error("Error inesperado al llamar a %s: %s", url, exc)
        raise ApiClientError("Ocurrió un error inesperado al comunicarse con el servicio.") from exc

    if response.status_code not in (200, 201, 204):
        logger.warning("La API respondió %s en %s: %s", response.status_code, url, response.text)
        detalle = _detalle_error(response)
        raise ApiClientError(
            _mensaje_error_usuario(response.status_code, detalle),
            status_code=response.status_code,
        )

    try:
        return response.json()
    except ValueError:
        return {}


def _get(endpoint: str, token: str | None = None, params: dict | None = None, decimal: bool = False):
    # SCRUM-156 - Con decimal=True los números con decimales del JSON se leen
    # como Decimal en vez de float, para no perder la precisión de los
    # BigDecimal de la API (se usa solo en las exportaciones a Excel).
    url = f"{settings.SPRING_BOOT_API_URL.rstrip('/')}{endpoint}"

    headers = {}
    if token:
        headers["Authorization"] = f"Bearer {token}"

    try:
        response = requests.get(url, headers=headers, params=params, timeout=TIMEOUT_SEGUNDOS)
    except requests.exceptions.Timeout as exc:
        logger.error("Timeout al conectar con %s: %s", url, exc)
        raise ApiClientError(
            "El servicio tardó demasiado en responder. Intenta nuevamente en unos minutos."
        ) from exc
    except requests.exceptions.ConnectionError as exc:
        logger.error("No se pudo conectar con %s: %s", url, exc)
        raise ApiClientError(
            "No se pudo conectar con el servicio. Verifica que la API esté disponible."
        ) from exc
    except requests.exceptions.RequestException as exc:
        logger.error("Error inesperado al llamar a %s: %s", url, exc)
        raise ApiClientError("Ocurrió un error inesperado al comunicarse con el servicio.") from exc

    if response.status_code == 401:
        raise ApiClientError(
            "Tu sesión venció. Inicia sesión nuevamente.",
            status_code=401,
        )

    if response.status_code not in (200, 201):
        logger.warning("La API respondió %s en %s: %s", response.status_code, url, response.text)
        raise ApiClientError(
            _mensaje_error_usuario(response.status_code, _detalle_error(response)),
            status_code=response.status_code,
        )

    try:
        if decimal:
            return response.json(parse_float=Decimal)
        return response.json()
    except ValueError:
        return []


def registrar_pedido(payload: dict, token: str | None = None) -> dict:
    """
    Endpoint: POST {SPRING_BOOT_API_URL}/pedidos

    SCRUM-99 (fix conexión) - El backend Spring Boot exige un JWT válido
    para CUALQUIER endpoint bajo /api/** que no sea /api/auth/** (ver
    SecurityConfig.java -> .anyRequest().authenticated()). Antes no se
    enviaba el token y la API respondía 401, lo que en Django se veía
    como "el servicio respondió con un error" al registrar un pedido.
    """
    return _post("/pedidos", payload, token=token)


def listar_pedidos(token: str, fecha_inicio: str, fecha_fin: str, decimal: bool = False) -> list:
    """
    SCRUM-93 - Obtiene el listado de pedidos desde la API REST (Spring Boot),
    enviando el token JWT del usuario autenticado.

    SCRUM-99 (fix conexión, parte 2) - El backend Spring Boot no expone un
    GET /pedidos genérico: el endpoint real es GET /pedidos/agenda, que
    exige un rango de fechas (fechaInicio, fechaFin en formato YYYY-MM-DD).
    Con la ruta antigua ("/pedidos") la API devolvía 404 y el calendario
    nunca cargaba eventos.

    SCRUM-156 - `decimal=True` devuelve los montos como Decimal (sin pasar
    por float). Por defecto sigue igual que antes para no afectar al
    calendario ni a los reportes en pantalla.
    """
    data = _get(
        "/pedidos/agenda",
        token=token,
        params={"fechaInicio": fecha_inicio, "fechaFin": fecha_fin},
        decimal=decimal,
    )
    if isinstance(data, dict):
        return data.get("pedidos") or data.get("content") or []
    return data or []


def login(payload: dict) -> dict:
    """Endpoint: POST {SPRING_BOOT_API_URL}/auth/login"""
    try:
        respuesta = _post("/auth/login", payload)
    except ApiClientError as exc:
        if getattr(exc, "status_code", None) == 401:
            raise ApiClientError(
                "No pudimos iniciar tu sesión. Revisa tu usuario y contraseña.",
                status_code=401,
            ) from exc
        raise
    if (
        not isinstance(respuesta, dict)
        or not isinstance(respuesta.get("token"), str)
        or not respuesta["token"].strip()
    ):
        raise ApiClientError("El servicio de autenticación no devolvió un token válido.")
    respuesta["token"] = respuesta["token"].strip()
    return respuesta


def logout(token: str) -> bool:
    """
    SCRUM-150 (SW-701) - Avisa a la API que cierre la sesión del token para
    que lo agregue a su lista negra (blacklist) y deje de ser válido.

    Endpoint: POST {SPRING_BOOT_API_URL}/auth/logout  (ver ENDPOINT_LOGOUT)
    Cabecera: Authorization: Bearer <token>

    NUNCA lanza excepciones: el cierre de sesión local en Django debe
    completarse aunque la API esté caída, el token ya haya expirado (401) o
    la ruta responda 204 sin cuerpo. Devuelve True si la API confirmó
    (cualquier 2xx) y False en cualquier otro caso.
    """
    if not token:
        return False

    url = f"{settings.SPRING_BOOT_API_URL.rstrip('/')}{ENDPOINT_LOGOUT}"
    try:
        response = requests.post(
            url,
            headers={"Authorization": f"Bearer {token}"},
            timeout=TIMEOUT_LOGOUT_SEGUNDOS,
        )
    except requests.exceptions.RequestException as exc:
        logger.error("No se pudo revocar el token en %s: %s", url, exc)
        return False

    if 200 <= response.status_code < 300:
        return True

    logger.warning("La API respondió %s al revocar el token en %s", response.status_code, url)
    return False


def registrar_pago(pedido_id, payload: dict, token: str) -> dict:
    """
    SCRUM-97 / SCRUM-98 (SW-301) - Registra el método de pago y el monto
    cobrado sobre un pedido puntual, y liquida su saldo.

    Endpoint: POST {SPRING_BOOT_API_URL}/pedidos/{pedido_id}/pagar

    SCRUM-99 (fix conexión) - Se corrige la ruta: el contrato definido en
    el Informe Técnico del Sprint 2 (SW-301, sub-actividad 5) y el
    endpoint implementado en PedidoController es "/pedidos/{id}/pagar",
    no "/pedidos/{id}/pagos". Con la ruta antigua la API respondía 404 y
    el pago nunca se registraba, aunque la sesión y el token fueran
    válidos.
    """
    return _post(f"/pedidos/{pedido_id}/pagar", payload, token=token)


def reprogramar_pedido(pedido_id, fecha_entrega: str, token: str) -> dict:
    return _put(
        f"/pedidos/{pedido_id}/fecha-entrega",
        {"fechaEntrega": fecha_entrega},
        token=token,
    )


def obtener_comprobante(pedido_id, token: str) -> dict:
    return _get(f"/pedidos/{pedido_id}/comprobante", token=token)


def actualizar_estado_pedido(pedido_id, estado: str, token: str) -> dict:
    """Actualiza el estado operativo de un pedido en la API."""
    return _put(
        f"/pedidos/{pedido_id}/estado",
        {"estado": estado},
        token=token,
    )


def listar_productos(token: str, page: int = 0, size: int = 10, solo_activos: bool = False) -> dict:
    """
    Lista productos desde la API. `activos=true` se usa para limitar el
    selector de pedidos a los productos disponibles.

    La API devuelve una lista plana; esta función mantiene el formato de
    página que consume la vista Django del catálogo.
    """
    params = {"page": page, "size": size}
    if solo_activos:
        params["activos"] = "true"
    data = _get("/productos", token=token, params=params)
    if isinstance(data, dict):
        return {
            "content": data.get("content") or data.get("productos") or [],
            "totalPages": data.get("totalPages", 1),
            "totalElements": data.get("totalElements", len(data.get("content") or [])),
            "number": data.get("number", page),
        }
    # Fallback si la API devuelve una lista plana en vez de un Page.
    lista = data or []
    return {"content": lista, "totalPages": 1, "totalElements": len(lista), "number": 0}


def crear_producto(payload: dict, token: str) -> dict:
    """SCRUM-124 - Endpoint: POST {SPRING_BOOT_API_URL}/productos"""
    return _post("/productos", payload, token=token)


def actualizar_producto(producto_id, payload: dict, token: str) -> dict:
    """
    SCRUM-124 - Endpoint: PUT {SPRING_BOOT_API_URL}/productos/{producto_id}

    Reutiliza _post con method="PUT" (ver _request más abajo).
    """
    return _put(f"/productos/{producto_id}", payload, token=token)