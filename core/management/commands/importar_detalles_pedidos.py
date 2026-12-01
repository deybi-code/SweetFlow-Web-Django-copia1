"""Importa productos históricos desde un Excel a PedidoDetalle."""

import re
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path

from django.core.management.base import BaseCommand, CommandError
from django.db import connections, transaction
from openpyxl import load_workbook

from core.models import PedidoDetalle


PLACEHOLDER = "detalle de productos no disponible"


def _normalizar_cabecera(valor):
    texto = unicodedata.normalize("NFKD", str(valor or ""))
    texto = "".join(caracter for caracter in texto if not unicodedata.combining(caracter))
    return re.sub(r"[^a-z0-9]+", "", texto.lower())


def _columnas_normalizadas(fila):
    aliases = {
        "iddelpedido": "idpedido",
        "nombreproducto": "producto",
    }
    resultado = {}
    for indice, valor in enumerate(fila):
        cabecera = _normalizar_cabecera(valor)
        resultado[aliases.get(cabecera, cabecera)] = indice
    return resultado


def _decimal_excel(valor, campo, numero_fila):
    if valor in (None, ""):
        return None
    try:
        numero = Decimal(str(valor))
    except (InvalidOperation, ValueError):
        raise CommandError(f"El valor {campo!r} no es numérico en la fila {numero_fila}.")
    if not numero.is_finite() or numero < 0:
        raise CommandError(f"El valor {campo!r} no es válido en la fila {numero_fila}.")
    return format(numero.quantize(Decimal("0.01")), "f")


def leer_detalles_excel(ruta):
    """Lee la hoja Productos, valida las sumas y devuelve detalles JSON-serializables."""
    ruta = Path(ruta)
    if not ruta.is_file():
        raise CommandError(f"No se encontró el archivo: {ruta}")
    try:
        libro = load_workbook(ruta, read_only=True, data_only=True)
    except (OSError, ValueError) as exc:
        raise CommandError(f"No se pudo abrir el Excel: {exc}") from exc
    try:
        return _leer_detalles_libro(libro)
    finally:
        libro.close()


def _leer_detalles_libro(libro):
    if "Productos" not in libro.sheetnames:
        raise CommandError("El archivo debe tener una hoja llamada 'Productos'.")

    hoja = libro["Productos"]
    fila_cabecera = None
    cabeceras = {}
    requeridas = {"idpedido", "producto", "cantidad", "preciounitario", "subtotal"}
    for numero_fila, fila in enumerate(hoja.iter_rows(values_only=True), start=1):
        normalizadas = _columnas_normalizadas(fila)
        if requeridas.issubset(normalizadas):
            fila_cabecera = numero_fila
            cabeceras = normalizadas
            break
    if fila_cabecera is None:
        raise CommandError("No se encontró una cabecera válida en la hoja 'Productos'.")

    campos = {
        "id": "idpedido",
        "nombre": "producto",
        "tipo": "tipo",
        "descripcion": "descripcionextras",
        "cantidad": "cantidad",
        "precio": "preciounitario",
        "extras": "costoextras",
        "subtotal": "subtotal",
        "origen": "origendeldetalle",
    }
    columnas = {
        clave: cabeceras[cabecera]
        for clave, cabecera in campos.items()
        if cabecera in cabeceras
    }
    detalle_por_pedido = {}
    for numero_fila, fila in enumerate(
        hoja.iter_rows(min_row=fila_cabecera + 1, values_only=True),
        start=fila_cabecera + 1,
    ):
        pedido_id = str(fila[columnas["id"]] or "").strip()
        nombre = str(fila[columnas["nombre"]] or "").strip()
        if not pedido_id or not nombre or nombre.lower() == PLACEHOLDER:
            continue

        cantidad_raw = fila[columnas["cantidad"]]
        cantidad = None
        if cantidad_raw not in (None, ""):
            try:
                cantidad_decimal = Decimal(str(cantidad_raw))
            except (InvalidOperation, ValueError):
                raise CommandError(f"La cantidad no es válida en la fila {numero_fila}.")
            if not cantidad_decimal.is_finite() or cantidad_decimal <= 0 or cantidad_decimal != cantidad_decimal.to_integral_value():
                raise CommandError(f"La cantidad debe ser un entero positivo en la fila {numero_fila}.")
            cantidad = int(cantidad_decimal)

        origen = str(fila[columnas["origen"]] or "").strip() if "origen" in columnas else ""
        producto = {
            "nombre": nombre,
            "tipoProducto": str(fila[columnas["tipo"]] or "").strip() if "tipo" in columnas else "",
            "descripcion": str(fila[columnas["descripcion"]] or "").strip() if "descripcion" in columnas else "",
            "cantidad": cantidad,
            "precioUnitario": _decimal_excel(fila[columnas["precio"]], "precio unitario", numero_fila),
            "costoExtras": _decimal_excel(fila[columnas["extras"]], "costo de extras", numero_fila)
            if "extras" in columnas else None,
            "subtotal": _decimal_excel(fila[columnas["subtotal"]], "subtotal", numero_fila),
        }
        if _normalizar_cabecera(origen).startswith("ficticio"):
            producto["esDemo"] = True
        detalle_por_pedido.setdefault(pedido_id, []).append(producto)

    if not detalle_por_pedido:
        raise CommandError("No hay filas con productos para importar.")

    totales_por_pedido = _leer_totales_pedidos(libro)
    for pedido_id, productos in detalle_por_pedido.items():
        if pedido_id not in totales_por_pedido:
            continue
        total_detalle = sum(
            (Decimal(producto["subtotal"] or "0") for producto in productos),
            Decimal("0"),
        )
        total_pedido = totales_por_pedido[pedido_id]
        if total_detalle != total_pedido:
            raise CommandError(
                f"El detalle del pedido {pedido_id} suma {total_detalle}, "
                f"pero el total indicado es {total_pedido}."
            )
    return detalle_por_pedido


def _leer_totales_pedidos(libro):
    if "Pedidos" not in libro.sheetnames:
        return {}
    hoja = libro["Pedidos"]
    cabecera = None
    for numero_fila, fila in enumerate(hoja.iter_rows(values_only=True), start=1):
        normalizadas = _columnas_normalizadas(fila)
        if {"idpedido", "total"}.issubset(normalizadas):
            cabecera = (numero_fila, normalizadas)
            break
    if cabecera is None:
        return {}
    fila_cabecera, columnas = cabecera
    totales = {}
    for fila in hoja.iter_rows(min_row=fila_cabecera + 1, values_only=True):
        pedido_id = str(fila[columnas["idpedido"]] or "").strip()
        valor = fila[columnas["total"]]
        if pedido_id and valor not in (None, ""):
            try:
                totales[pedido_id] = Decimal(str(valor)).quantize(Decimal("0.01"))
            except (InvalidOperation, ValueError):
                raise CommandError(f"El total del pedido {pedido_id} no es válido.")
    return totales


class Command(BaseCommand):
    help = (
        "Importa detalles de productos históricos desde un Excel. "
        "Por defecto solo valida y muestra el resultado; use --apply para escribir."
    )

    def add_arguments(self, parser):
        parser.add_argument("archivo", help="Ruta al archivo .xlsx")
        parser.add_argument("--apply", action="store_true", help="Escribe los detalles en la base de datos.")
        parser.add_argument(
            "--replace-existing",
            action="store_true",
            help="Reemplaza detalles que ya existan para los pedidos del archivo.",
        )
        parser.add_argument(
            "--confirmar-demo",
            action="store_true",
            help="Permite importar productos marcados como ficticios/de demostración.",
        )
        parser.add_argument(
            "--confirmar-base-remota",
            action="store_true",
            help="Confirma explícitamente que se escribirá en una base de datos remota.",
        )
        parser.add_argument(
            "--database",
            default="default",
            help="Alias de la base configurada en Django (por defecto: default).",
        )

    def handle(self, *args, **options):
        detalles = leer_detalles_excel(options["archivo"])
        tiene_demo = any(
            producto.get("esDemo")
            for productos in detalles.values()
            for producto in productos
        )
        if tiene_demo and not options["confirmar_demo"]:
            raise CommandError(
                "El archivo contiene datos ficticios. Vuelva a ejecutar con --confirmar-demo."
            )

        alias = options["database"]
        if alias not in connections:
            raise CommandError(f"No existe la base de datos configurada con alias {alias!r}.")
        db_settings = connections[alias].settings_dict
        host = str(db_settings.get("HOST") or "").strip().lower()
        es_remota = host not in ("", "localhost", "127.0.0.1", "::1")
        if options["apply"] and es_remota and not options["confirmar_base_remota"]:
            raise CommandError(
                f"La base configurada es remota (host {host}). "
                "No se escribió nada. Agregue --confirmar-base-remota solo tras verificar el destino."
            )

        queryset = PedidoDetalle.objects.using(alias)
        existentes = set(
            queryset.filter(pedido_id__in=detalles).values_list("pedido_id", flat=True)
        )
        reemplazar = options["replace_existing"]
        nuevos = [pedido_id for pedido_id in detalles if pedido_id not in existentes]
        omitidos = [pedido_id for pedido_id in detalles if pedido_id in existentes and not reemplazar]

        if not options["apply"]:
            self.stdout.write(
                f"Validación correcta: {len(detalles)} pedidos con detalle; "
                f"{len(nuevos)} nuevos, {len(omitidos)} ya existentes."
            )
            self.stdout.write("Modo de solo lectura: no se modificó ninguna fila.")
            if es_remota:
                self.stdout.write(f"Base configurada como remota: {host}")
            return

        escritos = 0
        with transaction.atomic(using=alias):
            for pedido_id, productos in detalles.items():
                if pedido_id in existentes and not reemplazar:
                    continue
                queryset.update_or_create(
                    pedido_id=pedido_id,
                    defaults={"productos": productos},
                )
                escritos += 1
        self.stdout.write(self.style.SUCCESS(f"Se guardaron detalles para {escritos} pedidos."))
        if omitidos:
            self.stdout.write(f"Se conservaron sin cambios {len(omitidos)} pedidos que ya tenían detalle.")
