from django.contrib import messages
from django.shortcuts import redirect


class ProtectedPagesMiddleware:
    """Redirige a login si un usuario no autenticado intenta entrar a rutas internas."""

    PAGE_LOGIN_MESSAGES = {
        "pedido_form": "Inicia sesión para registrar un pedido.",
        "calendario_pedidos": "Inicia sesión para ver el calendario.",
        "catalogo_productos": "Inicia sesión para ver el catálogo.",
        "reportes_dashboard": "Inicia sesión para ver los reportes.",
        "arqueo_caja": "Inicia sesión para ver el arqueo de caja.",
    }

    INTERNAL_URL_NAMES = {
        "pedido_form",
        "calendario_pedidos",
        "eventos_pedidos_json",
        "registrar_pago",
        "actualizar_estado_pedido",
        "reprogramar_pedido",
        "recibo_pedido_pdf",
        "reportes_dashboard",
        "reportes_datos_json",
        "reportes_excel",
        "arqueo_caja",
        "arqueo_caja_pdf",
        "arqueo_caja_excel",
        "catalogo_productos",
        "catalogo_productos_json",
        "catalogo_producto_crear",
        "catalogo_producto_imagen",
        "catalogo_producto_editar",
        "productos_activos_json",
    }

    def __init__(self, get_response):
        self.get_response = get_response

    def process_view(self, request, view_func, view_args, view_kwargs):
        resolver_match = getattr(request, "resolver_match", None)
        url_name = resolver_match.url_name if resolver_match is not None else None
        if url_name in self.PAGE_LOGIN_MESSAGES and not request.session.get("jwt_token"):
            request.session["login_next"] = request.get_full_path()
            messages.error(request, self.PAGE_LOGIN_MESSAGES[url_name])
            return redirect("login")
        return None

    def __call__(self, request):
        response = self.get_response(request)
        resolver_match = getattr(request, "resolver_match", None)
        url_name = resolver_match.url_name if resolver_match is not None else None
        if url_name in self.INTERNAL_URL_NAMES:
            response["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
            response["Pragma"] = "no-cache"
            response["Expires"] = "0"
        return response
