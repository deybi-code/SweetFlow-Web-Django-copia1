from django.urls import path

from . import mock_api, views

urlpatterns = [
    path("login/", views.login_view, name="login"),
    path("logout/", views.logout_view, name="logout"),
    path("pedidos/nuevo/", views.pedido_form, name="pedido_form"),
    path("calendario/", views.calendario_pedidos, name="calendario_pedidos"),
    path("calendario/eventos/", views.eventos_pedidos_json, name="eventos_pedidos_json"),
    path(
        "calendario/pedidos/<str:pedido_id>/pago/",
        views.registrar_pago_view,
        name="registrar_pago",
    ),
    path(
        "calendario/pedidos/<str:pedido_id>/estado/",
        views.actualizar_estado_pedido_view,
        name="actualizar_estado_pedido",
    ),
    path(
        "calendario/pedidos/<str:pedido_id>/fecha-entrega/",
        views.reprogramar_pedido_view,
        name="reprogramar_pedido",
    ),
    path(
        "pedidos/<str:pedido_id>/recibo/",
        views.recibo_pedido_pdf,
        name="recibo_pedido_pdf",
    ),
    # SCRUM-131 / SCRUM-136 - Dashboard de reportes con filtros por rango y Chart.js.
    path("reportes/", views.reportes_dashboard, name="reportes_dashboard"),
    path("reportes/datos/", views.reportes_datos_json, name="reportes_datos_json"),
    # SW-702 - Exportación a Excel del dashboard de reportes.
    path("reportes/excel/", views.reportes_excel, name="reportes_excel"),
    # SCRUM-132 (SW-303) - Reporte de cierre diario / arqueo de caja.
    path("arqueo/", views.arqueo_caja, name="arqueo_caja"),
    path("arqueo/pdf/", views.arqueo_caja_pdf, name="arqueo_caja_pdf"),
    # SW-702 - Exportación a Excel del cierre diario de caja.
    path("arqueo/excel/", views.arqueo_caja_excel, name="arqueo_caja_excel"),
    # SCRUM-124 - Módulo de catálogo (tabla paginada + modales de registro/edición).
    path("catalogo/", views.catalogo_productos, name="catalogo_productos"),
    path("catalogo/productos/", views.catalogo_productos_json, name="catalogo_productos_json"),
    path("catalogo/productos/nuevo/", views.catalogo_producto_crear, name="catalogo_producto_crear"),
    path(
        "catalogo/productos/<str:producto_id>/imagen/",
        views.catalogo_producto_imagen,
        name="catalogo_producto_imagen",
    ),
    path(
        "catalogo/productos/<str:producto_id>/editar/",
        views.catalogo_producto_editar,
        name="catalogo_producto_editar",
    ),
    # SCRUM-125 - Selector dinámico de productos activos para "Nuevo pedido".
    path("pedidos/productos-activos/", views.productos_activos_json, name="productos_activos_json"),
    path("mock-api/pedidos/", mock_api.mock_pedidos_api, name="mock_pedidos_api"),
    path("mock-api/productos/", mock_api.mock_productos_api, name="mock_productos_api"),
    path(
        "mock-api/productos/<str:producto_id>/",
        mock_api.mock_producto_detalle_api,
        name="mock_producto_detalle_api",
    ),
]