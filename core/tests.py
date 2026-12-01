"""
Pruebas de SW-702 (exportación a Excel), SCRUM-156 (precisión Decimal) y
SCRUM-150 (logout con revocación del token).

Todas usan SimpleTestCase: no tocan la base de datos (que es la PostgreSQL
de Render) ni la API real; la sesión va en cookie firmada y la API se simula.

Ejecutar:  python manage.py test core
"""

import json
import tempfile
from datetime import date, timedelta
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import requests
from PIL import Image, ImageChops
from django.conf import settings
from django.core.management.base import CommandError
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import SimpleTestCase, override_settings
from django.urls import reverse
from openpyxl import Workbook, load_workbook

from . import services
from .arqueo import construir_arqueo
from .export_excel import (
    FORMATO_MONEDA,
    agregar_pedidos_decimal,
    generar_arqueo_excel,
    generar_reportes_excel,
)
from .forms import PedidoForm
from .management.commands.importar_detalles_pedidos import leer_detalles_excel
from .models import ProductoImagen
from .montos import a_decimal, redondear
from .pdf_arqueo import generar_arqueo_pdf
from .pdf_recibo import generar_recibo_pdf
from .reportes import (
    calcular_rango,
    calcular_rango_anterior,
    calcular_rango_anterior_personalizado,
)
from .views import _pedido_a_evento, _productos_del_pedido

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
FECHA = "2026-10-13"


def _respuesta(status, cuerpo=b""):
    resp = requests.Response()
    resp.status_code = status
    resp._content = cuerpo
    return resp


def _pedido(**extra):
    base = {
        "idPedido": 1,
        "nombreCliente": "Ana",
        "estado": "Listo",
        "fechaEntrega": FECHA,
        "montoTotal": Decimal("0.30"),
        "montoAdelanto": Decimal("0.10"),
        "saldoPendiente": Decimal("0.20"),
    }
    base.update(extra)
    return base


def _celdas(hoja):
    return [[c.value for c in fila] for fila in hoja.iter_rows()]


class MontosTests(SimpleTestCase):
    def test_float_no_arrastra_error_binario(self):
        self.assertEqual(a_decimal(0.1) + a_decimal(0.2), Decimal("0.3"))

    def test_valores_invalidos_son_none(self):
        for malo in (None, "", "abc", True, float("nan")):
            self.assertIsNone(a_decimal(malo))

    def test_redondeo_mitad_hacia_arriba(self):
        self.assertEqual(redondear(Decimal("2.675")), Decimal("2.68"))
        self.assertEqual(redondear(Decimal("0.005")), Decimal("0.01"))


class ImportarDetallesPedidosTests(SimpleTestCase):
    def _crear_excel(self, producto="Torta de tres leches", subtotal=150, origen="Django"):
        libro = Workbook()
        pedidos = libro.active
        pedidos.title = "Pedidos"
        pedidos.append(["Reporte"])
        pedidos.append(["ID del pedido", "Total"])
        pedidos.append(["1", 150])
        productos = libro.create_sheet("Productos")
        productos.append(["Detalle de productos"])
        productos.append([
            "ID del pedido", "Cliente", "Fecha de entrega", "Producto", "Tipo",
            "Descripción / extras", "Cantidad", "Precio unitario", "Costo extras",
            "Subtotal", "Origen del detalle",
        ])
        productos.append([
            "1", "Cliente Demo", "2026-09-25", producto, "Torta",
            "Decoración clásica", 1, 150, 0, subtotal, origen,
        ])
        temporal = tempfile.TemporaryDirectory()
        ruta = Path(temporal.name) / "historial.xlsx"
        libro.save(ruta)
        return temporal, ruta

    def test_importador_lee_productos_y_marca_los_detalles_ficticios(self):
        temporal, ruta = self._crear_excel(origen="Ficticio — demo académica")
        self.addCleanup(temporal.cleanup)

        detalle = leer_detalles_excel(ruta)

        self.assertEqual(detalle["1"][0]["nombre"], "Torta de tres leches")
        self.assertEqual(detalle["1"][0]["precioUnitario"], "150.00")
        self.assertTrue(detalle["1"][0]["esDemo"])

    def test_importador_rechaza_totales_que_no_coinciden(self):
        temporal, ruta = self._crear_excel(subtotal=149)
        self.addCleanup(temporal.cleanup)

        with self.assertRaisesMessage(CommandError, "pero el total indicado es"):
            leer_detalles_excel(ruta)

    def test_importador_preserva_marca_demo_para_calendario_y_recibos(self):
        temporal, ruta = self._crear_excel(origen="Ficticio — demo académica")
        self.addCleanup(temporal.cleanup)

        productos = leer_detalles_excel(ruta)["1"]
        normalizados = _productos_del_pedido({"productos": productos})

        self.assertTrue(normalizados[0]["esDemo"])


class ServiciosTests(SimpleTestCase):
    JSON = b'[{"montoTotal": 120.50, "montoAdelanto": 0.1, "idPedido": 7}]'

    @patch("core.services.requests.get")
    def test_decimal_true_lee_montos_como_decimal(self, get):
        get.return_value = _respuesta(200, self.JSON)
        pedido = services.listar_pedidos("t", FECHA, FECHA, decimal=True)[0]
        self.assertIsInstance(pedido["montoTotal"], Decimal)
        self.assertEqual(pedido["montoAdelanto"], Decimal("0.1"))
        self.assertEqual(pedido["idPedido"], 7)

    @patch("core.services.requests.get")
    def test_por_defecto_sigue_siendo_float(self, get):
        get.return_value = _respuesta(200, self.JSON)
        pedido = services.listar_pedidos("t", FECHA, FECHA)[0]
        self.assertIsInstance(pedido["montoTotal"], float)

    @patch("core.services.requests.put")
    def test_actualizar_estado_pedido_envia_estado_a_la_api(self, put):
        put.return_value = _respuesta(204)

        resultado = services.actualizar_estado_pedido("15", "En Preparación", "token")

        self.assertEqual(resultado, {})
        self.assertTrue(put.call_args.args[0].endswith("/pedidos/15/estado"))
        self.assertEqual(put.call_args.kwargs["json"], {"estado": "En Preparación"})

    @patch("core.services.requests.put")
    def test_error_de_actualizar_estado_muestra_detalle_de_la_api(self, put):
        put.return_value = _respuesta(400, "Estado no válido. Usa: Pendiente o Entregado".encode())

        with self.assertRaises(services.ApiClientError) as error:
            services.actualizar_estado_pedido("15", "En Preparación", "token")

        self.assertEqual(
            error.exception.mensaje,
            "No se pudo completar la solicitud. Revisa los datos e inténtalo de nuevo.",
        )
        self.assertNotIn("Estado no válido", error.exception.mensaje)

    @patch("core.services.requests.post")
    def test_logout_envia_bearer_y_acepta_204(self, post):
        post.return_value = _respuesta(204)
        self.assertTrue(services.logout("abc"))
        self.assertEqual(post.call_args.kwargs["headers"]["Authorization"], "Bearer abc")
        self.assertTrue(post.call_args.args[0].endswith(services.ENDPOINT_LOGOUT))

    @patch("core.services.requests.post")
    def test_logout_nunca_lanza_excepcion(self, post):
        post.return_value = _respuesta(401)
        self.assertFalse(services.logout("abc"))
        post.side_effect = requests.exceptions.ConnectionError("caída")
        self.assertFalse(services.logout("abc"))
        self.assertFalse(services.logout(None))

    @patch("core.services.requests.post")
    def test_login_rechaza_respuesta_exitosa_sin_token(self, post):
        post.return_value = _respuesta(200, b'{"email":"ana@example.com"}')

        with self.assertRaises(services.ApiClientError):
            services.login({"email": "ana@example.com", "password": "clave"})

        post.assert_called_once()

    @patch("core.services.requests.post")
    def test_login_muestra_mensaje_claro_si_las_credenciales_son_invalidas(self, post):
        post.return_value = _respuesta(401, b'{"error":"Credenciales incorrectas"}')

        with self.assertRaises(services.ApiClientError) as error:
            services.login({"email": "ana@example.com", "password": "clave"})

        self.assertEqual(
            error.exception.mensaje,
            "No pudimos iniciar tu sesión. Revisa tu usuario y contraseña.",
        )
        self.assertNotIn("401", error.exception.mensaje)

    @patch("core.services.requests.post")
    def test_post_incluye_detalle_de_error_de_la_api(self, post):
        post.return_value = _respuesta(404, b'{"error":"Ruta de pago no encontrada"}')

        with self.assertRaises(services.ApiClientError) as error:
            services.registrar_pago("15", {"metodoPago": "PLIN", "montoPago": 65}, "token")

        self.assertEqual(
            error.exception.mensaje,
            "No encontramos el pedido solicitado. Actualiza la página e inténtalo de nuevo.",
        )
        self.assertNotIn("404", error.exception.mensaje)
        self.assertNotIn("Ruta de pago no encontrada", error.exception.mensaje)
        self.assertEqual(error.exception.status_code, 404)
        self.assertTrue(post.call_args.args[0].endswith("/pedidos/15/pagar"))


class PedidoFormTests(SimpleTestCase):
    def _datos(self, productos, **extra):
        datos = {
            "nombre_cliente": "Ana",
            "telefono_cliente": "987654321",
            "productos_json": json.dumps(productos),
            "fecha_entrega": (date.today() + timedelta(days=8)).isoformat(),
            "horario_entrega": "15:30",
        }
        datos.update(extra)
        return datos

    def test_pedido_acepta_varios_productos_y_calcula_total(self):
        form = PedidoForm(
            self._datos(
                [
                    {
                        "nombre": "Torta de chocolate",
                        "tipoProducto": "torta",
                        "descripcion": "Decoración floral",
                        "cantidad": 1,
                        "precioUnitario": "80.00",
                    },
                    {
                        "nombre": "Bocaditos",
                        "tipoProducto": "bocadito",
                        "descripcion": "",
                        "cantidad": 3,
                        "precioUnitario": "15.50",
                    },
                ],
                adelanto_pagado="on",
            )
        )

        self.assertTrue(form.is_valid(), form.errors)
        payload = form.to_api_payload()
        self.assertEqual(payload["montoTotal"], 126.5)
        self.assertEqual(payload["montoAdelanto"], 63.25)
        self.assertEqual(len(payload["productos"]), 2)
        self.assertEqual(payload["productos"][1]["subtotal"], 46.5)

    def test_pedido_rechaza_lista_vacia_o_cantidad_invalida(self):
        vacio = PedidoForm(self._datos([]))
        self.assertFalse(vacio.is_valid())
        self.assertIn("productos_json", vacio.errors)

        cantidad_invalida = PedidoForm(
            self._datos(
                [
                    {
                        "nombre": "Bocaditos",
                        "tipoProducto": "bocadito",
                        "cantidad": 0,
                        "precioUnitario": "10.00",
                    }
                ]
            )
        )
        self.assertFalse(cantidad_invalida.is_valid())
        self.assertIn("productos_json", cantidad_invalida.errors)


class PedidoEventoTests(SimpleTestCase):
    def test_evento_incluye_productos_y_cantidades_de_la_api(self):
        evento = _pedido_a_evento(
            _pedido(
                nombreCliente="María Pérez",
                productos=[
                    {"nombre": "Torta de chocolate", "cantidad": 1, "precioUnitario": 80.0},
                    {"producto": {"nombre": "Bocaditos"}, "cantidad": 24, "precioUnitario": 5.0},
                ],
            )
        )

        self.assertEqual(evento["title"].split(" — ")[0], "María Pérez")
        self.assertEqual(
            evento["extendedProps"]["tipoProducto"],
            "Torta de chocolate × 1, Bocaditos × 24",
        )
        self.assertEqual(
            evento["extendedProps"]["productos"][1]["precioUnitario"],
            5.0,
        )
        self.assertEqual(
            [producto["cantidad"] for producto in evento["extendedProps"]["productos"]],
            [1, 24],
        )

    def test_evento_lee_detalle_historico_serializado_y_campos_legacy(self):
        evento = _pedido_a_evento(
            _pedido(
                productos=None,
                productosPedido=json.dumps([
                    {
                        "producto": "Torta antigua",
                        "cantidadProducto": 2,
                        "precio": 35.0,
                        "costoExtra": 4.0,
                    },
                ]),
            )
        )

        producto = evento["extendedProps"]["productos"][0]
        self.assertEqual(producto["etiqueta"], "Torta antigua × 2")
        self.assertEqual(producto["precioUnitario"], 35.0)
        self.assertEqual(producto["costoExtras"], 4.0)

    def test_evento_expone_estado_normalizado_y_pago_completo(self):
        entregado = _pedido_a_evento(
            _pedido(estado="Entregado", montoTotal=Decimal("50"), saldoPendiente=Decimal("0"))
        )
        pagado = _pedido_a_evento(
            _pedido(
                estado="En preparación",
                montoTotal=Decimal("50"),
                montoAdelanto=Decimal("10"),
                montoPagado=Decimal("50"),
                saldoPendiente=None,
            )
        )
        preparacion = _pedido_a_evento(_pedido(estado="En preparación"))

        self.assertEqual(entregado["extendedProps"]["estado"], "Entregado")
        self.assertEqual(entregado["extendedProps"]["estadoClave"], "ENTREGADO")
        self.assertTrue(entregado["extendedProps"]["pagado"])
        self.assertEqual(entregado["color"], "#7A6F65")
        self.assertTrue(pagado["extendedProps"]["pagado"])
        self.assertEqual(pagado["extendedProps"]["saldoPendiente"], 0.0)
        self.assertEqual(preparacion["extendedProps"]["estadoClave"], "EN_PREPARACION")
        self.assertFalse(preparacion["extendedProps"]["pagado"])
        self.assertTrue(preparacion["extendedProps"]["pagoPendiente"])
        self.assertEqual(preparacion["color"], "#E8A33D")

    def test_evento_normaliza_estados_aceptados_por_la_api(self):
        pendiente = _pedido_a_evento(_pedido(estado="Pendiente"))
        listo = _pedido_a_evento(_pedido(estado="Listo para Entrega"))
        entregado = _pedido_a_evento(_pedido(estado="Entregado"))

        self.assertEqual(pendiente["extendedProps"]["estadoClave"], "REGISTRADO")
        self.assertEqual(pendiente["extendedProps"]["estado"], "Pendiente")
        self.assertEqual(pendiente["color"], "#E8637A")
        self.assertEqual(listo["extendedProps"]["estadoClave"], "LISTO")
        self.assertEqual(listo["extendedProps"]["estado"], "Listo para Entrega")
        self.assertEqual(listo["color"], "#4CAF7D")
        self.assertEqual(entregado["color"], "#7A6F65")


class ArqueoDecimalTests(SimpleTestCase):
    def test_sumas_exactas_y_cuadra(self):
        pedidos = [_pedido(idPedido=i) for i in range(1, 11)]
        arqueo = construir_arqueo(pedidos, FECHA)
        self.assertEqual(arqueo["totalPedidos"], Decimal("3.00"))
        self.assertEqual(arqueo["totalAdelantos"], Decimal("1.00"))
        self.assertEqual(arqueo["totalSaldo"], Decimal("2.00"))
        self.assertEqual(arqueo["difGlobal"], Decimal("0.00"))
        self.assertTrue(arqueo["cuadra"])

    def test_detecta_descuadre(self):
        arqueo = construir_arqueo([_pedido(saldoPendiente=Decimal("0.25"))], FECHA)
        self.assertFalse(arqueo["cuadra"])
        self.assertEqual(len(arqueo["descuadres"]), 1)

    def test_acepta_montos_como_texto(self):
        arqueo = construir_arqueo(
            [_pedido(montoTotal="150.00", montoAdelanto="50.00", saldoPendiente="100.00")], FECHA
        )
        self.assertEqual(arqueo["totalPedidos"], Decimal("150.00"))
        self.assertTrue(arqueo["cuadra"])


class ExcelTests(SimpleTestCase):
    def test_arqueo_montos_numericos_con_formato_moneda(self):
        arqueo = construir_arqueo([_pedido(idPedido=i) for i in range(1, 11)], FECHA)
        libro = load_workbook(BytesIO(generar_arqueo_excel(arqueo).getvalue()))
        self.assertEqual(
            libro.sheetnames, ["Resumen", "Por método de pago", "Detalle por pedido"]
        )
        resumen = libro["Resumen"]
        fila = next(f for f in resumen.iter_rows() if f[0].value == "TOTAL COBRADO")
        self.assertEqual(fila[1].value, 1.0)  # número, no texto
        self.assertEqual(fila[1].number_format, FORMATO_MONEDA)
        detalle = libro["Detalle por pedido"]
        self.assertEqual(detalle["D5"].value, 0.3)
        self.assertEqual(detalle["D5"].number_format, FORMATO_MONEDA)

    def test_texto_de_la_api_no_se_ejecuta_como_formula(self):
        peligro = '=HYPERLINK("http://malo","clic")'
        arqueo = construir_arqueo([_pedido(nombreCliente=peligro)], FECHA)
        libro = load_workbook(BytesIO(generar_arqueo_excel(arqueo).getvalue()))
        celda = libro["Detalle por pedido"]["B5"]
        self.assertNotEqual(celda.data_type, "f")
        self.assertFalse(str(celda.value).startswith("="))

    def test_arqueo_vacio_no_falla(self):
        libro = load_workbook(BytesIO(generar_arqueo_excel(construir_arqueo([], FECHA)).getvalue()))
        self.assertIn("No hay pedidos con entrega en esta fecha", str(_celdas(libro["Detalle por pedido"])))

    def test_reportes_totales_exactos(self):
        pedidos = [_pedido(idPedido=i, montoTotal=Decimal("0.10")) for i in range(1, 4)]
        datos = agregar_pedidos_decimal(pedidos, date(2026, 10, 12), date(2026, 10, 18))
        self.assertEqual(datos["totalVentas"], Decimal("0.30"))  # con float sería 0.30000000000000004
        libro = load_workbook(BytesIO(generar_reportes_excel(datos, "semana").getvalue()))
        self.assertEqual(libro.sheetnames, ["Resumen", "Ventas por día", "Pedidos por estado"])
        self.assertEqual(libro["Resumen"]["B5"].value, 0.3)
        self.assertEqual(libro["Resumen"]["B5"].number_format, FORMATO_MONEDA)
        self.assertEqual(libro["Resumen"]["B6"].value, 3)


class ReportesRangoTests(SimpleTestCase):
    def test_compara_semana_con_semana_anterior(self):
        inicio, fin = calcular_rango("semana", date(2026, 3, 4))

        self.assertEqual((inicio, fin), (date(2026, 3, 2), date(2026, 3, 8)))
        self.assertEqual(
            calcular_rango_anterior("semana", inicio),
            (date(2026, 2, 23), date(2026, 3, 1)),
        )

    def test_compara_mes_con_mes_anterior_incluso_en_cambio_de_anio(self):
        inicio, fin = calcular_rango("mes", date(2026, 1, 15))

        self.assertEqual((inicio, fin), (date(2026, 1, 1), date(2026, 1, 31)))
        self.assertEqual(
            calcular_rango_anterior("mes", inicio),
            (date(2025, 12, 1), date(2025, 12, 31)),
        )

    def test_compara_rango_personalizado_con_periodo_anterior_de_igual_duracion(self):
        self.assertEqual(
            calcular_rango_anterior_personalizado(date(2026, 3, 10), date(2026, 3, 12)),
            (date(2026, 3, 7), date(2026, 3, 9)),
        )


class PdfMarcaTests(SimpleTestCase):
    def test_recibo_y_arqueo_pdf_incluyen_logo(self):
        recibo = generar_recibo_pdf(
            {
                "pedido_id": 1,
                "cliente": "Ana Pérez",
                "telefono": "987654321",
                "producto": "Torta × 1",
                "estado": "Registrado",
                "fecha_entrega": FECHA,
                "franja": "15:00",
                "metodo_pago": "YAPE",
                "monto_total": 80,
                "monto_pagado": 40,
                "saldo_pendiente": 40,
                "emitido_el": "23/10/2026 17:00",
            }
        )
        arqueo = generar_arqueo_pdf(construir_arqueo([_pedido()], FECHA))

        self.assertTrue(recibo.getvalue().startswith(b"%PDF"))
        self.assertTrue(arqueo.getvalue().startswith(b"%PDF"))

    def test_logo_pdf_mantiene_proporcion_y_es_mas_discreto(self):
        from .pdf_recibo import LOGO_PATH, _logo_pdf

        logo = _logo_pdf(25, 25)

        self.assertTrue(LOGO_PATH.is_file())
        self.assertEqual(LOGO_PATH.name, "vizios-logo-centered.png")
        self.assertEqual(logo.drawWidth, 25)
        self.assertEqual(logo.drawHeight, 25)

        imagen = Image.open(LOGO_PATH).convert("RGB")
        fondo_blanco = Image.new("RGB", imagen.size, "white")
        caja_logo = ImageChops.difference(imagen, fondo_blanco).getbbox()
        centro_logo = (
            (caja_logo[0] + caja_logo[2]) / 2,
            (caja_logo[1] + caja_logo[3]) / 2,
        )
        centro_imagen = (imagen.width / 2, imagen.height / 2)
        self.assertLessEqual(abs(centro_logo[0] - centro_imagen[0]), 2)
        self.assertLessEqual(abs(centro_logo[1] - centro_imagen[1]), 2)


@override_settings(SESSION_ENGINE="django.contrib.sessions.backends.signed_cookies")
class VistasTests(SimpleTestCase):
    def _iniciar_sesion(self):
        sesion = self.client.session
        sesion["jwt_token"] = "token-de-prueba"
        sesion.save()
        self.client.cookies[settings.SESSION_COOKIE_NAME] = sesion.session_key

    @override_settings(DEBUG=False)
    def test_pagina_no_encontrada_muestra_mensaje_sencillo(self):
        response = self.client.get("/pagina-que-no-existe/")

        self.assertEqual(response.status_code, 404)
        self.assertContains(response, "No encontramos lo que buscas", status_code=404)
        self.assertNotContains(response, "Error 404", status_code=404)

    @patch("core.views.listar_pedidos")
    @patch("core.views.timezone.localdate", return_value=date(2026, 3, 4))
    def test_reportes_devuelve_comparacion_real_con_periodo_anterior(self, hoy, listar):
        self._iniciar_sesion()
        listar.side_effect = [
            [_pedido(fechaEntrega="2026-03-03", montoTotal=Decimal("100.00"))],
            [_pedido(fechaEntrega="2026-02-25", montoTotal=Decimal("50.00"))],
        ]

        response = self.client.get(reverse("reportes_datos_json"), {"rango": "semana"})

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()["comparacion"]["totalVentas"], 50.0)
        self.assertEqual(response.json()["comparacion"]["variacionVentas"], 100.0)
        self.assertEqual(
            listar.call_args_list[1].args[1:],
            ("2026-02-23", "2026-03-01"),
        )

    @patch("core.views.listar_pedidos")
    def test_reportes_acepta_rango_personalizado_y_compara_mismo_numero_de_dias(self, listar):
        self._iniciar_sesion()
        listar.side_effect = [
            [_pedido(fechaEntrega="2026-11-05", montoTotal=Decimal("100.00"))],
            [_pedido(fechaEntrega="2026-10-25", montoTotal=Decimal("50.00"))],
        ]

        response = self.client.get(
            reverse("reportes_datos_json"),
            {"rango": "personalizado", "desde": "2026-11-01", "hasta": "2026-11-10"},
        )

        self.assertEqual(response.status_code, 200)
        self.assertEqual((response.json()["inicio"], response.json()["fin"]), ("2026-11-01", "2026-11-10"))
        self.assertEqual(response.json()["comparacion"]["totalVentas"], 50.0)
        self.assertEqual(listar.call_args_list[0].args[1:3], ("2026-11-01", "2026-11-10"))
        self.assertEqual(listar.call_args_list[1].args[1:3], ("2026-10-22", "2026-10-31"))

    @patch("core.views.listar_pedidos")
    def test_reportes_rechaza_rango_personalizado_invalido(self, listar):
        self._iniciar_sesion()

        response = self.client.get(
            reverse("reportes_datos_json"),
            {"rango": "personalizado", "desde": "2026-11-10", "hasta": "2026-11-01"},
        )

        self.assertEqual(response.status_code, 400)
        self.assertIn("anterior", response.json()["error"])
        listar.assert_not_called()

    def test_formulario_muestra_seccion_para_varios_productos(self):
        self._iniciar_sesion()

        response = self.client.get(reverse("pedido_form"))

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Productos del pedido")
        self.assertContains(response, "Agregar producto")

    def test_logo_aparece_en_navegacion_y_pantalla_de_acceso(self):
        response = self.client.get(reverse("login"))

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'src="/static/images/vizios-logo-centered.png"', count=2)
        self.assertContains(response, 'width="42" height="42"')
        self.assertNotContains(response, 'name="captcha"')
        self.assertNotContains(response, "Verificación de seguridad")

    @patch("core.views.api_login", side_effect=services.ApiClientError(
        "No pudimos iniciar tu sesión. Revisa tu usuario y contraseña.", status_code=401
    ))
    def test_login_credenciales_rechazadas_no_crea_sesion(self, api_login):
        response = self.client.post(
            reverse("login"),
            {"email": "ana@example.com", "password": "clave-incorrecta"},
        )

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "No pudimos iniciar tu sesión. Revisa tu usuario y contraseña.")
        self.assertNotIn("jwt_token", self.client.session)
        api_login.assert_called_once_with({
            "email": "ana@example.com",
            "password": "clave-incorrecta",
        })

    @patch("core.views.api_login", side_effect=services.ApiClientError(
        "No pudimos iniciar tu sesión. Revisa tu usuario y contraseña.", status_code=401
    ))
    def test_login_muestra_captcha_despues_de_tres_intentos_fallidos(self, api_login):
        datos = {"email": "ana@example.com", "password": "clave-incorrecta"}

        for intento in range(1, 4):
            response = self.client.post(reverse("login"), datos)
            self.assertEqual(response.status_code, 200)
            if intento < 3:
                self.assertNotContains(response, 'name="captcha"')
                self.assertNotContains(response, "Verificación de seguridad")

        self.assertContains(response, "Verificación de seguridad")
        self.assertContains(response, 'name="captcha"')
        self.assertContains(response, "data:image/png;base64,")
        self.assertEqual(api_login.call_count, 3)

    @patch("core.views.api_login", side_effect=services.ApiClientError(
        "No pudimos iniciar tu sesión. Revisa tu usuario y contraseña.", status_code=401
    ))
    def test_login_cambia_captcha_si_la_respuesta_es_incorrecta(self, api_login):
        datos = {"email": "ana@example.com", "password": "clave-incorrecta"}
        for _ in range(3):
            response = self.client.post(reverse("login"), datos)

        imagen_anterior = response.context["captcha_image"]
        respuesta_incorrecta = response.wsgi_request.session["captcha_answer"] + "X"
        response = self.client.post(reverse("login"), {**datos, "captcha": respuesta_incorrecta})

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "La verificación de seguridad es incorrecta.")
        self.assertNotEqual(response.context["captcha_image"], imagen_anterior)
        self.assertEqual(api_login.call_count, 3)

    @patch("core.views.api_login", return_value={
        "token": "token-valido",
        "email": "ana@example.com",
        "rol": "ADMIN",
    })
    def test_login_solo_crea_sesion_con_token_de_la_api(self, api_login):
        response = self.client.post(
            reverse("login"),
            {"email": "ana@example.com", "password": "clave-correcta"},
        )

        self.assertRedirects(response, reverse("calendario_pedidos"), fetch_redirect_response=False)
        self.assertEqual(self.client.session["jwt_token"], "token-valido")
        api_login.assert_called_once_with({
            "email": "ana@example.com",
            "password": "clave-correcta",
        })

    def test_catalogo_muestra_control_para_agregar_fotos(self):
        self._iniciar_sesion()

        response = self.client.get(reverse("catalogo_productos"))

        self.assertContains(response, 'id="sf-campo-imagen"')
        self.assertContains(response, 'accept="image/jpeg,image/png,image/webp"')
        self.assertContains(response, 'id="sf-catalogo-reintentar"')
        self.assertContains(response, "Editar producto")
        self.assertContains(response, "sf-modal--producto")
        self.assertContains(response, "sf-producto-form-layout")
        self.assertContains(response, 'name="csrfmiddlewaretoken"')
        self.assertNotContains(response, 'id="sf-music-toggle"')
        self.assertNotContains(response, 'id="sf-music-open"')
        self.assertNotContains(response, 'id="sf-background-music"')
        self.assertNotContains(response, "audio/musica_fondo_pagina_web.mp3")

    @patch("core.views.actualizar_producto", return_value={"idProducto": 31, "activo": True})
    def test_editar_producto_envia_disponibilidad_a_la_api(self, actualizar):
        self._iniciar_sesion()

        response = self.client.post(
            reverse("catalogo_producto_editar", args=["31"]),
            data=json.dumps({
                "nombre": "Torta de prueba",
                "categoria": "torta",
                "precio_base": "150.00",
                "activo": True,
            }),
            content_type="application/json",
        )

        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.json()["activo"])
        actualizar.assert_called_once_with(
            "31",
            {
                "nombre": "Torta de prueba",
                "categoria": "torta",
                "precioBase": 150.0,
                "activo": True,
            },
            token="token-de-prueba",
        )

    def test_calendario_muestra_filtros_y_contadores(self):
        self._iniciar_sesion()

        response = self.client.get(reverse("calendario_pedidos"))

        self.assertEqual(response.status_code, 200)
        for filtro in ("todos", "pagados", "preparacion", "listos"):
            self.assertContains(response, f'data-filtro="{filtro}"')
        self.assertNotContains(response, 'data-filtro="entregados"')
        self.assertContains(response, "En preparación")
        self.assertContains(response, "Pendiente")
        self.assertContains(response, "calendar.refetchEvents()")
        self.assertContains(response, "overflow-wrap: anywhere")
        self.assertContains(response, "sf-calendar-event-selected")
        self.assertContains(response, "Pago pendiente")
        self.assertContains(response, 'name="csrfmiddlewaretoken"')

    @patch("core.views.registrar_pedido", return_value={"idPedido": 15})
    def test_registrar_pedido_envia_lista_de_productos_a_la_api(self, registrar):
        self._iniciar_sesion()
        datos = {
            "nombre_cliente": "Ana",
            "telefono_cliente": "987654321",
            "productos_json": json.dumps(
                [
                    {
                        "nombre": "Torta",
                        "tipoProducto": "torta",
                        "cantidad": 2,
                        "precioUnitario": "30.00",
                    },
                    {
                        "nombre": "Bocaditos",
                        "tipoProducto": "bocadito",
                        "cantidad": 4,
                        "precioUnitario": "5.00",
                    },
                ]
            ),
            "fecha_entrega": (date.today() + timedelta(days=8)).isoformat(),
            "horario_entrega": "15:30",
        }

        with patch("core.views.PedidoDetalle.objects.update_or_create") as persistir_detalle:
            response = self.client.post(reverse("pedido_form"), datos)

        self.assertRedirects(response, reverse("pedido_form"), fetch_redirect_response=False)
        payload = registrar.call_args.args[0]
        self.assertEqual(payload["nombreCliente"], "Ana")
        self.assertEqual(payload["montoTotal"], 80.0)
        self.assertEqual(len(payload["productos"]), 2)
        self.assertEqual(
            self.client.session["productos_por_pedido"][0]["id"],
            "15",
        )
        persistir_detalle.assert_called_once()

    @patch("core.views.listar_pedidos")
    def test_eventos_recupera_productos_guardados_para_el_modal(self, listar):
        self._iniciar_sesion()
        session = self.client.session
        session["productos_por_pedido"] = [
            {
                "id": "",
                "firma": "ana|987654321|2026-10-30|15:30",
                "productos": [
                    {
                        "nombre": "Torta",
                        "cantidad": 2,
                        "precioUnitario": 30.0,
                        "subtotal": 60.0,
                    }
                ],
            }
        ]
        session.save()
        self.client.cookies[settings.SESSION_COOKIE_NAME] = session.session_key
        listar.return_value = [
            {
                "idPedido": 15,
                "nombreCliente": "Ana",
                "telefonoCliente": "987654321",
                "fechaEntrega": "2026-10-30",
                "franjaHoraria": "15:30",
                "montoTotal": 60.0,
            }
        ]

        with (
            patch("core.views.PedidoDetalle.objects.update_or_create"),
            patch("core.views.PedidoDetalle.objects.filter") as buscar_detalle,
        ):
            buscar_detalle.return_value.first.return_value = None
            response = self.client.get(
                reverse("eventos_pedidos_json"),
                {"desde": "2026-10-01", "hasta": "2026-11-01"},
            )

        self.assertEqual(response.status_code, 200)
        evento = response.json()[0]
        self.assertEqual(evento["extendedProps"]["productos"][0]["etiqueta"], "Torta × 2")
        self.assertEqual(self.client.session["productos_por_pedido"][0]["id"], "15")

    def test_pedidos_sin_id_no_se_pisan_y_firma_distingue_clientes(self):
        from .views import _guardar_productos_pedido, _productos_guardados_para_pedido

        request = SimpleNamespace(session={})
        _guardar_productos_pedido(
            request,
            "",
            {
                "nombreCliente": "Deyibi",
                "telefonoCliente": "987654321",
                "fechaEntrega": "2026-11-25",
                "franjaHoraria": "15:30",
            },
            [{"nombre": "Torta Deyibi"}],
        )
        _guardar_productos_pedido(
            request,
            "",
            {
                "nombreCliente": "Yoner",
                "telefonoCliente": "987654321",
                "fechaEntrega": "2026-11-25",
                "franjaHoraria": "15:30",
            },
            [{"nombre": "Torta Yoner"}],
        )

        self.assertEqual(len(request.session["productos_por_pedido"]), 2)
        self.assertEqual(
            _productos_guardados_para_pedido(
                request,
                {
                    "nombreCliente": "Yoner",
                    "telefonoCliente": "987654321",
                    "fechaEntrega": "2026-11-25",
                    "franjaHoraria": "15:30",
                },
            )[0]["nombre"],
            "Torta Yoner",
        )

    @patch("core.views.registrar_pedido", return_value={"pedido": {"idPedido": 26}})
    def test_registrar_pedido_acepta_id_en_respuesta_anidada(self, registrar):
        self._iniciar_sesion()
        datos = {
            "nombre_cliente": "Ana",
            "telefono_cliente": "987654321",
            "productos_json": json.dumps(
                [{"nombre": "Torta", "tipoProducto": "torta", "cantidad": 1, "precioUnitario": "30.00"}]
            ),
            "fecha_entrega": (date.today() + timedelta(days=8)).isoformat(),
            "horario_entrega": "15:30",
        }

        with patch("core.views.PedidoDetalle.objects.update_or_create") as persistir_detalle:
            response = self.client.post(reverse("pedido_form"), datos)

        self.assertEqual(response.status_code, 302)
        self.assertEqual(self.client.session["productos_por_pedido"][0]["id"], "26")
        persistir_detalle.assert_called_once()

    @patch("core.views.PedidoDetalle.objects.update_or_create")
    @patch("core.views.PedidoDetalle.objects.filter")
    def test_eventos_persiste_detalle_historico_y_recupera_si_la_api_no_lo_incluye(
        self, buscar_detalle, guardar_detalle
    ):
        self._iniciar_sesion()
        producto_historico = {
            "nombre": "Torta guardada históricamente",
            "cantidad": 1,
            "precioUnitario": 75.5,
            "subtotal": 75.5,
        }
        detalle = SimpleNamespace(productos=[producto_historico])
        buscar_detalle.return_value.first.return_value = detalle

        with patch(
            "core.views.listar_pedidos",
            return_value=[{
                "idPedido": 22,
                "nombreCliente": "Ana",
                "telefonoCliente": "987654321",
                "fechaEntrega": "2026-10-30",
                "franjaHoraria": "15:30",
            }],
        ):
            response = self.client.get(
                reverse("eventos_pedidos_json"),
                {"desde": "2026-10-01", "hasta": "2026-11-01"},
            )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            response.json()[0]["extendedProps"]["productos"][0]["nombre"],
            producto_historico["nombre"],
        )
        buscar_detalle.assert_called_once_with(pedido_id="22")
        guardar_detalle.assert_called_once()

    @patch("core.views.obtener_comprobante", return_value={
        "saldoPendiente": "0.00",
        "montoTotal": "120.00",
        "montoAdelanto": "120.00",
    })
    @patch("core.views.generar_recibo_pdf")
    def test_recibo_recupera_detalle_y_cantidad_del_pedido(self, generar_pdf, comprobante):
        from io import BytesIO

        generar_pdf.return_value = BytesIO(b"pdf")
        self._iniciar_sesion()
        session = self.client.session
        session["productos_por_pedido"] = [
            {
                "id": "15",
                "firma": "",
                "productos": [
                    {
                        "nombre": "Bocaditos",
                        "cantidad": 24,
                        "precioUnitario": 5.0,
                        "subtotal": 120.0,
                    }
                ],
            }
        ]
        session.save()
        self.client.cookies[settings.SESSION_COOKIE_NAME] = session.session_key

        response = self.client.get(reverse("recibo_pedido_pdf", args=["15"]))

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response["Content-Type"], "application/pdf")
        self.assertIn("no-store", response["Cache-Control"])
        self.assertEqual(generar_pdf.call_args.args[0]["productos"][0]["cantidad"], 24)

    @patch("core.views.obtener_comprobante", return_value={
        "saldoPendiente": "0.00",
        "montoTotal": "25.00",
        "montoAdelanto": "25.00",
    })
    @patch("core.views.generar_recibo_pdf")
    def test_recibo_pdf_usa_productos_del_pedido_actual_y_monto_de_adelanto(self, generar_pdf, comprobante):
        generar_pdf.return_value = BytesIO(b"pdf")
        self._iniciar_sesion()

        response = self.client.post(
            reverse("recibo_pedido_pdf", args=["15"]),
            {
                "cliente": "Ana",
                "montoAdelanto": "25.00",
                "productos": json.dumps([
                    {
                        "nombre": "Torta de chocolate",
                        "cantidad": 2,
                        "precioUnitario": 30.0,
                        "costoExtras": 5.0,
                        "subtotal": 65.0,
                    },
                ]),
            },
        )

        self.assertEqual(response.status_code, 200)
        datos_recibo = generar_pdf.call_args.args[0]
        self.assertEqual(datos_recibo["productos"][0]["nombre"], "Torta de chocolate")
        self.assertEqual(datos_recibo["productos"][0]["costoExtras"], 5.0)
        self.assertEqual(datos_recibo["monto_pagado"], "25.00")

    @patch("core.views.obtener_comprobante", return_value={
        "saldoPendiente": "0.00",
        "montoTotal": "25.00",
        "montoAdelanto": "25.00",
    })
    @patch("core.views._productos_guardados_para_pedido", return_value=[])
    @patch("core.views.generar_recibo_pdf")
    def test_recibo_muestra_el_metodo_de_pago(self, generar_pdf, productos_guardados, comprobante):
        generar_pdf.return_value = BytesIO(b"pdf")
        self._iniciar_sesion()

        response = self.client.post(
            reverse("recibo_pedido_pdf", args=["15"]),
            {"metodo": "PLIN"},
        )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(generar_pdf.call_args.args[0]["metodo_pago"], "Plin")

    @patch("core.views.obtener_comprobante", return_value={
        "saldoPendiente": "15.00",
        "montoTotal": "100.00",
        "montoAdelanto": "85.00",
    })
    @patch("core.views.generar_recibo_pdf")
    def test_recibo_se_bloquea_si_el_pedido_tiene_saldo(self, generar_pdf, comprobante):
        self._iniciar_sesion()

        response = self.client.get(reverse("recibo_pedido_pdf", args=["15"]))

        self.assertEqual(response.status_code, 400)
        self.assertContains(response, "Falta pagar S/ 15.00", status_code=400)
        generar_pdf.assert_not_called()

    @patch("core.views.reprogramar_pedido", return_value={
        "fechaEntrega": "2026-11-15",
        "fechaEntregaOriginal": "2026-11-13",
    })
    def test_reprogramar_pedido_desde_calendario(self, reprogramar):
        self._iniciar_sesion()

        response = self.client.post(
            reverse("reprogramar_pedido", args=["15"]),
            data=json.dumps({"fecha_entrega": "2026-11-15"}),
            content_type="application/json",
        )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()["fechaEntrega"], "2026-11-15")
        reprogramar.assert_called_once_with("15", "2026-11-15", token="token-de-prueba")

    @patch("core.views.reprogramar_pedido")
    def test_reprogramar_pedido_rechaza_fecha_invalida_antes_de_llamar_api(self, reprogramar):
        self._iniciar_sesion()

        response = self.client.post(
            reverse("reprogramar_pedido", args=["15"]),
            data=json.dumps({"fecha_entrega": "fecha incorrecta"}),
            content_type="application/json",
        )

        self.assertEqual(response.status_code, 400)
        self.assertIn("fecha válida", response.json()["error"])
        reprogramar.assert_not_called()

    @patch("core.views.registrar_pago", return_value={
        "saldoPendiente": 15.0,
        "montoPagado": 85.0,
        "estado": "En preparación",
    })
    def test_registrar_pago_devuelve_monto_pagado_para_recibo_actualizado(self, registrar):
        self._iniciar_sesion()

        response = self.client.post(
            reverse("registrar_pago", args=["15"]),
            data=json.dumps({"metodo_pago": "YAPE", "monto_cobrado": "15.00"}),
            content_type="application/json",
        )

        self.assertEqual(response.status_code, 201)
        self.assertEqual(response.json()["montoPagado"], 85.0)
        self.assertEqual(response.json()["metodoPago"], "YAPE")
        registrar.assert_called_once()

    @patch("core.views.actualizar_estado_pedido", return_value={"estado": "LISTO"})
    def test_cambiar_estado_pedido_desde_calendario(self, actualizar):
        self._iniciar_sesion()

        response = self.client.post(
            reverse("actualizar_estado_pedido", args=["15"]),
            data=json.dumps({"estado": "LISTO"}),
            content_type="application/json",
        )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()["estado"], "LISTO")
        self.assertEqual(response.json()["estadoLabel"], "Listo para Entrega")
        actualizar.assert_called_once_with("15", "Listo para Entrega", token="token-de-prueba")

    @patch("core.views.actualizar_estado_pedido")
    def test_cambiar_estado_rechaza_valores_no_permitidos(self, actualizar):
        self._iniciar_sesion()

        response = self.client.post(
            reverse("actualizar_estado_pedido", args=["15"]),
            data=json.dumps({"estado": "PAGADO"}),
            content_type="application/json",
        )

        self.assertEqual(response.status_code, 400)
        actualizar.assert_not_called()

    @patch("core.views.actualizar_estado_pedido")
    def test_cambiar_estado_requiere_sesion(self, actualizar):
        response = self.client.post(
            reverse("actualizar_estado_pedido", args=["15"]),
            data=json.dumps({"estado": "LISTO"}),
            content_type="application/json",
        )

        self.assertEqual(response.status_code, 401)
        actualizar.assert_not_called()

    def test_exportar_sin_sesion_redirige_al_login(self):
        for nombre in ("arqueo_caja_excel", "reportes_excel"):
            r = self.client.get(reverse(nombre))
            self.assertRedirects(r, reverse("login"), fetch_redirect_response=False)

    def test_calendario_sin_sesion_redirige_al_login(self):
        response = self.client.get(reverse("calendario_pedidos"))

        self.assertRedirects(response, reverse("login"), fetch_redirect_response=False)
        self.assertEqual(self.client.session["login_next"], reverse("calendario_pedidos"))
        self.assertEqual(
            response["Cache-Control"],
            "no-store, no-cache, must-revalidate, max-age=0",
        )
        login_response = self.client.get(reverse("login"))
        self.assertContains(login_response, "Inicia sesión para ver el calendario.")

    def test_apartados_principales_sin_sesion_muestran_avisos_especificos(self):
        apartados = {
            "pedido_form": "Inicia sesión para registrar un pedido.",
            "calendario_pedidos": "Inicia sesión para ver el calendario.",
            "catalogo_productos": "Inicia sesión para ver el catálogo.",
            "reportes_dashboard": "Inicia sesión para ver los reportes.",
            "arqueo_caja": "Inicia sesión para ver el arqueo de caja.",
        }

        for nombre, aviso in apartados.items():
            with self.subTest(apartado=nombre):
                response = self.client.get(reverse(nombre), follow=True)
                self.assertEqual(response.status_code, 200)
                self.assertContains(response, aviso)

    @patch("core.views.listar_pedidos")
    def test_arqueo_excel_descarga_xlsx(self, listar):
        listar.return_value = [_pedido()]
        self._iniciar_sesion()
        r = self.client.get(reverse("arqueo_caja_excel"), {"fecha": FECHA})
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r["Content-Type"], XLSX)
        self.assertIn(f'attachment; filename="arqueo_caja_{FECHA}.xlsx"', r["Content-Disposition"])
        self.assertTrue(listar.call_args.kwargs["decimal"])
        load_workbook(BytesIO(r.content))  # es un .xlsx válido

    @patch("core.views.listar_pedidos")
    def test_arqueo_excel_fecha_invalida_vuelve_al_arqueo(self, listar):
        self._iniciar_sesion()
        r = self.client.get(reverse("arqueo_caja_excel"), {"fecha": "no-es-fecha"})
        self.assertRedirects(r, reverse("arqueo_caja"), fetch_redirect_response=False)
        listar.assert_not_called()

    @patch("core.views.listar_pedidos")
    def test_reportes_excel_semana_y_mes(self, listar):
        listar.return_value = []
        self._iniciar_sesion()
        for rango in ("semana", "mes"):
            r = self.client.get(reverse("reportes_excel"), {"rango": rango})
            self.assertEqual(r.status_code, 200)
            self.assertEqual(r["Content-Type"], XLSX)
            self.assertIn(f"reportes_ventas_{rango}_", r["Content-Disposition"])
            load_workbook(BytesIO(r.content))

    @patch("core.views.listar_pedidos")
    def test_reportes_excel_exporta_rango_personalizado(self, listar):
        listar.return_value = [
            _pedido(fechaEntrega="2026-11-05", montoTotal=Decimal("150.00")),
            _pedido(fechaEntrega="2026-10-25", montoTotal=Decimal("999.00")),
            _pedido(fechaEntrega="2026-11-12", montoTotal=Decimal("77.00")),
        ]
        self._iniciar_sesion()

        response = self.client.get(
            reverse("reportes_excel"),
            {"rango": "personalizado", "desde": "2026-11-01", "hasta": "2026-11-10"},
        )

        self.assertEqual(response.status_code, 200)
        self.assertIn(
            'attachment; filename="reportes_ventas_personalizado_2026-11-01_2026-11-10.xlsx"',
            response["Content-Disposition"],
        )
        self.assertEqual(listar.call_args.args[1:3], ("2026-11-01", "2026-11-10"))
        libro = load_workbook(BytesIO(response.content))
        self.assertEqual(libro["Resumen"]["B5"].value, 150.0)
        self.assertEqual(libro["Resumen"]["B6"].value, 1)
        texto_resumen = " ".join(
            str(celda.value)
            for fila in libro["Resumen"].iter_rows()
            for celda in fila
            if celda.value is not None
        )
        self.assertIn("Rango personalizado", texto_resumen)

    def test_reportes_excel_rango_invalido(self):
        self._iniciar_sesion()
        r = self.client.get(reverse("reportes_excel"), {"rango": "anio"})
        self.assertRedirects(r, reverse("reportes_dashboard"), fetch_redirect_response=False)

    @patch("core.views.listar_pedidos")
    def test_botones_de_excel_aparecen_en_las_paginas(self, listar):
        listar.return_value = []
        self._iniciar_sesion()
        arqueo = self.client.get(reverse("arqueo_caja"), {"fecha": FECHA}).content.decode()
        self.assertIn(reverse("arqueo_caja_excel") + f"?fecha={FECHA}", arqueo)
        reportes = self.client.get(reverse("reportes_dashboard")).content.decode()
        self.assertIn(reverse("reportes_excel"), reportes)
        self.assertIn('id="sf-rango-desde"', reportes)
        self.assertIn('id="sf-rango-hasta"', reportes)
        self.assertIn("Aplicar rango", reportes)
        self.assertNotIn("Exportar historial completo", reportes)
        self.assertEqual(self.client.get("/reportes/historial/").status_code, 404)
        self.assertIn("Cerrar sesión", reportes)

    @patch("core.views.api_logout")
    def test_logout_revoca_token_y_limpia_sesion(self, api_logout):
        self._iniciar_sesion()
        r = self.client.get(reverse("logout"))
        self.assertRedirects(r, reverse("login"), fetch_redirect_response=False)
        api_logout.assert_called_once_with("token-de-prueba")
        self.assertNotIn("jwt_token", self.client.session)

    @patch("core.views.api_logout", return_value=False)
    def test_logout_cierra_sesion_aunque_la_api_falle(self, api_logout):
        self._iniciar_sesion()
        self.client.get(reverse("logout"))
        self.assertNotIn("jwt_token", self.client.session)


@override_settings(SESSION_ENGINE="django.contrib.sessions.backends.signed_cookies")
class CatalogoImagenTests(SimpleTestCase):
    def setUp(self):
        self.imagenes = {}
        session = self.client.session
        session["jwt_token"] = "token-de-prueba"
        session.save()
        self.client.cookies[settings.SESSION_COOKIE_NAME] = session.session_key

    def _guardar_imagen(self, producto_id, defaults):
        imagen = SimpleNamespace(
            producto_id=str(producto_id),
            imagen=defaults["imagen"],
            content_type=defaults["content_type"],
            actualizado_en=SimpleNamespace(timestamp=lambda: 123.456789),
        )
        self.imagenes[str(producto_id)] = imagen
        return imagen, True

    def _obtener_imagen(self, producto_id):
        if str(producto_id) not in self.imagenes:
            raise ProductoImagen.DoesNotExist()
        return self.imagenes[str(producto_id)]

    def _filtrar_imagenes(self, **kwargs):
        if "producto_id__in" in kwargs:
            return [
                self.imagenes[producto_id]
                for producto_id in kwargs["producto_id__in"]
                if producto_id in self.imagenes
            ]

        return SimpleNamespace(
            delete=lambda: self.imagenes.pop(str(kwargs["producto_id"]), None)
        )

    def _foto_png(self, nombre="torta.png"):
        contenido = BytesIO()
        Image.new("RGB", (12, 12), color=(232, 99, 122)).save(contenido, format="PNG")
        return SimpleUploadedFile(nombre, contenido.getvalue(), content_type="image/png")

    @patch("core.views.ProductoImagen.objects.filter", return_value=[])
    @patch(
        "core.views.listar_productos",
        return_value={
            "content": [
                {
                    "idProducto": 31,
                    "nombre": "Torta sin foto",
                    "categoria": "torta",
                    "precioBase": 150,
                },
                {
                    "idProducto": 32,
                    "nombre": "Producto inactivo",
                    "categoria": "torta",
                    "precioBase": 160,
                    "activo": False,
                },
            ],
            "totalPages": 1,
            "totalElements": 1,
            "number": 0,
        },
    )
    def test_producto_sin_foto_se_conserva_en_el_catalogo(self, listar, imagenes):
        response = self.client.get(reverse("catalogo_productos_json"))

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()["content"][0]["idProducto"], 31)
        self.assertEqual(response.json()["content"][0]["nombre"], "Torta sin foto")
        self.assertTrue(response.json()["content"][0]["activo"])
        self.assertFalse(response.json()["content"][1]["activo"])
        self.assertIn("no-store", response["Cache-Control"])
        self.assertNotIn("imagenUrl", response.json()["content"][0])

    @patch("core.views.ProductoImagen.objects.filter")
    @patch("core.views.ProductoImagen.objects.get")
    @patch("core.views.ProductoImagen.objects.update_or_create")
    def test_subir_ver_reemplazar_y_eliminar_foto(self, actualizar, obtener, filtrar):
        actualizar.side_effect = self._guardar_imagen
        obtener.side_effect = self._obtener_imagen
        filtrar.side_effect = self._filtrar_imagenes
        url = reverse("catalogo_producto_imagen", kwargs={"producto_id": 25})

        subida = self.client.post(url, {"imagen": self._foto_png()})
        self.assertEqual(subida.status_code, 200)
        self.assertEqual(subida.json()["contentType"], "image/webp")

        foto = self.client.get(url)
        self.assertEqual(foto.status_code, 200)
        self.assertEqual(foto["Content-Type"], "image/webp")
        self.assertEqual(Image.open(BytesIO(foto.content)).format, "WEBP")

        with patch(
            "core.views.listar_productos",
            return_value={
                "content": [{"idProducto": 25, "nombre": "Torta", "precioBase": 180}],
                "totalPages": 1,
                "totalElements": 1,
                "number": 0,
            },
        ):
            catalogo = self.client.get(reverse("catalogo_productos_json"))
        self.assertEqual(
            catalogo.json()["content"][0]["imagenUrl"],
            reverse("catalogo_producto_imagen", kwargs={"producto_id": 25})
            + "?v=123.456789",
        )

        reemplazo = self.client.post(url, {"imagen": self._foto_png("reemplazo.png")})
        self.assertEqual(reemplazo.status_code, 200)
        self.assertEqual(actualizar.call_count, 2)

        eliminacion = self.client.post(url, {"eliminar": "true"})
        self.assertEqual(eliminacion.status_code, 200)
        self.assertNotIn("25", self.imagenes)
        no_encontrada = self.client.get(url)
        self.assertEqual(no_encontrada.status_code, 404)

    @patch("core.views.ProductoImagen.objects.update_or_create")
    def test_foto_invalida_y_sin_sesion_se_rechazan(self, actualizar):
        url = reverse("catalogo_producto_imagen", kwargs={"producto_id": 42})

        invalida = self.client.post(
            url,
            {"imagen": SimpleUploadedFile("texto.png", b"no es una imagen", content_type="image/png")},
        )
        self.assertEqual(invalida.status_code, 400)
        actualizar.assert_not_called()

        self.client.cookies.pop(settings.SESSION_COOKIE_NAME, None)
        sin_sesion = self.client.post(url, {"imagen": self._foto_png()})
        self.assertEqual(sin_sesion.status_code, 401)
