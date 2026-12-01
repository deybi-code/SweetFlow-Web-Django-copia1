"""Carga pedidos ficticios en las tablas compartidas de la API SweetFlow."""

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from django.core.management.base import BaseCommand, CommandError
from django.db import connections, transaction
from openpyxl import load_workbook

from core.management.commands.importar_detalles_pedidos import (
    _columnas_normalizadas,
    _decimal_excel,
    leer_detalles_excel,
)

PRODUCTOS_DEMO = {
    "torta tem?tica de fondant": "Torta temática de fondant",
}

CREAR_TABLA_PRODUCTO_PEDIDO = """
CREATE TABLE IF NOT EXISTS pedido_producto (
    id_pedido_producto BIGSERIAL PRIMARY KEY,
    id_pedido BIGINT NOT NULL REFERENCES pedido (id_pedido) ON DELETE CASCADE,
    id_producto BIGINT,
    nombre VARCHAR(120) NOT NULL,
    tipo_producto VARCHAR(40) NOT NULL,
    descripcion VARCHAR(1000),
    cantidad INTEGER NOT NULL CHECK (cantidad > 0),
    precio_unitario NUMERIC(10, 2) NOT NULL CHECK (precio_unitario >= 0),
    costo_extras NUMERIC(10, 2) NOT NULL DEFAULT 0 CHECK (costo_extras >= 0),
    subtotal NUMERIC(10, 2) NOT NULL CHECK (subtotal >= 0)
)
"""

CREAR_INDICE_PRODUCTO_PEDIDO = """
CREATE INDEX IF NOT EXISTS idx_pedido_producto_pedido
ON pedido_producto (id_pedido)
"""


def leer_pedidos_excel(ruta):
    ruta = Path(ruta)
    if not ruta.is_file():
        raise CommandError(f"No se encontró el archivo: {ruta}")
    try:
        libro = load_workbook(ruta, read_only=True, data_only=True)
    except (OSError, ValueError) as exc:
        raise CommandError(f"No se pudo abrir el Excel: {exc}") from exc

    try:
        if "Pedidos" not in libro.sheetnames:
            raise CommandError("El archivo debe tener una hoja llamada 'Pedidos'.")
        hoja = libro["Pedidos"]
        cabecera = None
        requeridas = {
            "idpedido", "cliente", "telefono", "fechadeentrega",
            "horario", "estado", "total", "adelanto",
        }
        for numero_fila, fila in enumerate(hoja.iter_rows(values_only=True), start=1):
            columnas = _columnas_normalizadas(fila)
            if requeridas.issubset(columnas):
                cabecera = numero_fila, columnas
                break
        if cabecera is None:
            raise CommandError("No se encontró una cabecera válida en la hoja 'Pedidos'.")

        fila_cabecera, columnas = cabecera
        pedidos = []
        ids = set()
        nombres_por_telefono = {}
        for numero_fila, fila in enumerate(
            hoja.iter_rows(min_row=fila_cabecera + 1, values_only=True),
            start=fila_cabecera + 1,
        ):
            pedido_id = str(fila[columnas["idpedido"]] or "").strip()
            if not pedido_id:
                continue
            cliente = str(fila[columnas["cliente"]] or "").strip()
            telefono = str(fila[columnas["telefono"]] or "").strip()
            fecha_raw = fila[columnas["fechadeentrega"]]
            horario = str(fila[columnas["horario"]] or "").strip()
            estado = str(fila[columnas["estado"]] or "").strip()
            if not all((cliente, telefono, fecha_raw, horario, estado)):
                raise CommandError(f"Faltan datos obligatorios del pedido en la fila {numero_fila}.")
            if len(cliente) > 100 or len(telefono) > 20 or len(horario) > 50 or len(estado) > 30:
                raise CommandError(f"Un campo excede el tamaño de la base en la fila {numero_fila}.")
            if telefono in nombres_por_telefono and nombres_por_telefono[telefono] != cliente:
                raise CommandError(
                    f"El teléfono {telefono} tiene nombres distintos en la hoja Pedidos."
                )
            nombres_por_telefono[telefono] = cliente

            if isinstance(fecha_raw, datetime):
                fecha_entrega = fecha_raw.date()
            elif isinstance(fecha_raw, date):
                fecha_entrega = fecha_raw
            else:
                try:
                    fecha_entrega = datetime.strptime(str(fecha_raw)[:10], "%Y-%m-%d").date()
                except ValueError as exc:
                    raise CommandError(
                        f"La fecha de entrega no es válida en la fila {numero_fila}."
                    ) from exc

            if pedido_id in ids:
                raise CommandError(f"El ID de pedido {pedido_id} está repetido en el Excel.")
            ids.add(pedido_id)
            total = _decimal_excel(fila[columnas["total"]], "total del pedido", numero_fila)
            adelanto = _decimal_excel(fila[columnas["adelanto"]], "adelanto", numero_fila)
            if total is None or adelanto is None or Decimal(adelanto) > Decimal(total):
                raise CommandError(f"Total o adelanto inválido en la fila {numero_fila}.")
            pedidos.append({
                "excel_id": pedido_id,
                "cliente": cliente,
                "telefono": telefono,
                "fecha_entrega": fecha_entrega,
                "franja_horaria": horario,
                "estado": estado,
                "monto_total": total,
                "monto_adelanto": adelanto,
            })
        if not pedidos:
            raise CommandError("No hay pedidos para cargar en el archivo.")
        return pedidos
    finally:
        libro.close()


def preparar_carga_demo(ruta):
    pedidos = leer_pedidos_excel(ruta)
    productos_por_excel_id = leer_detalles_excel(ruta)
    ids_pedidos = {pedido["excel_id"] for pedido in pedidos}
    if ids_pedidos != set(productos_por_excel_id):
        raise CommandError("Los IDs de pedidos y productos no coinciden entre las dos hojas.")

    for producto_id, productos in productos_por_excel_id.items():
        pedido = next(item for item in pedidos if item["excel_id"] == producto_id)
        total_detalle = sum(
            (Decimal(producto["subtotal"] or "0") for producto in productos),
            Decimal("0"),
        )
        if total_detalle != Decimal(pedido["monto_total"]):
            raise CommandError(
                f"Los productos del pedido {producto_id} no coinciden con su total."
            )
        for producto in productos:
            nombre = PRODUCTOS_DEMO.get(producto["nombre"].lower(), producto["nombre"])
            if len(nombre) > 120:
                raise CommandError(f"El nombre del producto excede 120 caracteres en el pedido {producto_id}.")
            tipo = producto["tipoProducto"] or "Producto"
            descripcion = producto["descripcion"] or None
            if len(tipo) > 40 or (descripcion is not None and len(descripcion) > 1000):
                raise CommandError(f"Tipo o descripción demasiado largos en el pedido {producto_id}.")
            producto["nombre"] = nombre
            producto["tipoProducto"] = tipo
            producto["descripcion"] = descripcion
            producto["costoExtras"] = producto["costoExtras"] or "0.00"
            producto["esDemo"] = True
    return pedidos, productos_por_excel_id


def _firma_pedido_db(telefono, nombre, estado, fecha, franja, total, adelanto):
    return (
        str(telefono),
        str(nombre),
        str(estado),
        str(fecha)[:10],
        str(franja),
        f"{Decimal(str(total)):.2f}",
        f"{Decimal(str(adelanto)):.2f}",
    )


def _firmas_excel(pedidos):
    return {
        _firma_pedido_db(
            pedido["telefono"],
            pedido["cliente"],
            pedido["estado"],
            pedido["fecha_entrega"],
            pedido["franja_horaria"],
            pedido["monto_total"],
            pedido["monto_adelanto"],
        )
        for pedido in pedidos
    }


def _validar_sin_pedidos_duplicados(cursor, pedidos):
    expected = _firmas_excel(pedidos)
    cursor.execute(
        """
        SELECT cliente.telefono, cliente.nombre, pedido.estado, pedido.fecha_entrega,
               pedido.franja_horaria, pedido.monto_total, pedido.monto_adelanto
        FROM pedido
        JOIN cliente ON cliente.id_cliente = pedido.id_cliente
        """
    )
    coincidencias = sum(
        1
        for fila in cursor.fetchall()
        if _firma_pedido_db(*fila) in expected
    )
    if coincidencias:
        raise CommandError(
            f"Se detectaron {coincidencias} pedidos que ya coinciden con el Excel. "
            "Se canceló para evitar duplicados."
        )


def _clientes_existentes(cursor, pedidos):
    cursor.execute("SELECT id_cliente, nombre, telefono FROM cliente")
    por_telefono = {}
    for cliente_id, nombre, telefono in cursor.fetchall():
        telefono = str(telefono)
        if telefono in por_telefono:
            raise CommandError("Hay teléfonos duplicados en cliente; no se puede asignar con seguridad.")
        por_telefono[telefono] = (cliente_id, str(nombre))

    nombres_excel = {}
    for pedido in pedidos:
        telefono = pedido["telefono"]
        nombre = pedido["cliente"]
        if telefono in nombres_excel and nombres_excel[telefono] != nombre:
            raise CommandError("El Excel asigna nombres distintos al mismo teléfono.")
        nombres_excel[telefono] = nombre
    conflictos = [
        telefono
        for telefono, nombre in nombres_excel.items()
        if telefono in por_telefono and por_telefono[telefono][1] != nombre
    ]
    if conflictos:
        raise CommandError(
            f"{len(conflictos)} teléfonos del Excel ya existen asociados a otro nombre; "
            "no se cambió ningún cliente."
        )
    return por_telefono


class Command(BaseCommand):
    help = (
        "Carga el Excel ficticio en cliente, pedido y pedido_producto. "
        "Por defecto valida sin escribir."
    )

    def add_arguments(self, parser):
        parser.add_argument("archivo", help="Ruta del Excel demo con las hojas Pedidos y Productos.")
        parser.add_argument("--apply", action="store_true", help="Crea la tabla de detalle si falta e inserta filas.")
        parser.add_argument("--confirmar-demo", action="store_true", help="Confirma que los datos son ficticios.")
        parser.add_argument(
            "--confirmar-base-remota",
            action="store_true",
            help="Confirma la escritura en la base PostgreSQL remota de Render.",
        )
        parser.add_argument("--database", default="default", help="Alias Django de la conexión.")

    def handle(self, *args, **options):
        pedidos, productos_por_excel_id = preparar_carga_demo(options["archivo"])
        if not options["confirmar_demo"]:
            raise CommandError("La carga contiene datos ficticios; añade --confirmar-demo.")

        alias = options["database"]
        if alias not in connections:
            raise CommandError(f"No existe la conexión Django {alias!r}.")
        configuracion = connections[alias].settings_dict
        host = str(configuracion.get("HOST") or "").lower()
        es_host_local = host in {"", "localhost", "127.0.0.1", "::1"}
        if options["apply"] and not es_host_local and not options["confirmar_base_remota"]:
            raise CommandError("La carga remota requiere --confirmar-base-remota.")

        with connections[alias].cursor() as cursor:
            tables = set(connections[alias].introspection.get_table_list(cursor))
            names = {table.name for table in tables}
            if not {"cliente", "pedido", "producto"}.issubset(names):
                raise CommandError("Faltan tablas base esperadas; no se puede continuar.")
            if "pedido_producto" in names:
                columnas = {
                    column.name
                    for column in connections[alias].introspection.get_table_description(
                        cursor, "pedido_producto"
                    )
                }
                requeridas = {
                    "id_pedido", "id_producto", "nombre", "tipo_producto", "descripcion",
                    "cantidad", "precio_unitario", "costo_extras", "subtotal",
                }
                if not requeridas.issubset(columnas):
                    raise CommandError("La tabla pedido_producto existe con columnas inesperadas.")
            _validar_sin_pedidos_duplicados(cursor, pedidos)
            clientes_existentes = _clientes_existentes(cursor, pedidos)
            cantidad_clientes = len({pedido["telefono"] for pedido in pedidos})
            clientes_nuevos = cantidad_clientes - sum(
                telefono in clientes_existentes
                for telefono in {pedido["telefono"] for pedido in pedidos}
            )

        cantidad_productos = sum(len(lineas) for lineas in productos_por_excel_id.values())
        self.stdout.write(
            f"Validación correcta para {nombre_db}@{host}: "
            f"{cantidad_clientes} clientes ({clientes_nuevos} nuevos, "
            f"{cantidad_clientes - clientes_nuevos} reutilizados), "
            f"{len(pedidos)} pedidos nuevos, {cantidad_productos} productos."
        )
        if not options["apply"]:
            self.stdout.write("Modo de solo lectura: no se creó tabla ni se insertaron filas.")
            return

        conexiones = connections[alias]
        mapeo_clientes = {}
        mapeo_pedidos = {}
        with transaction.atomic(using=alias):
            with conexiones.cursor() as cursor:
                _validar_sin_pedidos_duplicados(cursor, pedidos)
                clientes_existentes = _clientes_existentes(cursor, pedidos)
                cursor.execute(CREAR_TABLA_PRODUCTO_PEDIDO)
                cursor.execute(CREAR_INDICE_PRODUCTO_PEDIDO)
                mapeo_clientes.update(
                    {
                        telefono: datos[0]
                        for telefono, datos in clientes_existentes.items()
                        if telefono in {pedido["telefono"] for pedido in pedidos}
                    }
                )
                for pedido in pedidos:
                    telefono = pedido["telefono"]
                    if telefono not in mapeo_clientes:
                        cursor.execute(
                            "INSERT INTO cliente (nombre, telefono) VALUES (%s, %s) RETURNING id_cliente",
                            [pedido["cliente"], telefono],
                        )
                        mapeo_clientes[telefono] = cursor.fetchone()[0]

                for pedido in pedidos:
                    cursor.execute(
                        """
                        INSERT INTO pedido (
                            estado, fecha_entrega, franja_horaria,
                            monto_adelanto, monto_total, id_cliente
                        ) VALUES (%s, %s, %s, %s, %s, %s)
                        RETURNING id_pedido
                        """,
                        [
                            pedido["estado"],
                            pedido["fecha_entrega"],
                            pedido["franja_horaria"],
                            pedido["monto_adelanto"],
                            pedido["monto_total"],
                            mapeo_clientes[pedido["telefono"]],
                        ],
                    )
                    mapeo_pedidos[pedido["excel_id"]] = cursor.fetchone()[0]

                for excel_id, productos in productos_por_excel_id.items():
                    for producto in productos:
                        cursor.execute(
                            """
                            INSERT INTO pedido_producto (
                                id_pedido, id_producto, nombre, tipo_producto, descripcion,
                                cantidad, precio_unitario, costo_extras, subtotal
                            ) VALUES (%s, NULL, %s, %s, %s, %s, %s, %s, %s)
                            """,
                            [
                                mapeo_pedidos[excel_id],
                                producto["nombre"],
                                producto["tipoProducto"],
                                producto["descripcion"],
                                producto["cantidad"],
                                producto["precioUnitario"],
                                producto["costoExtras"],
                                producto["subtotal"],
                            ],
                        )
        self.stdout.write(
            self.style.SUCCESS(
                f"Carga completada: {cantidad_clientes} clientes, "
                f"{len(pedidos)} pedidos nuevos y {cantidad_productos} líneas ficticias. "
                f"Se reutilizaron {cantidad_clientes - clientes_nuevos} clientes existentes."
            )
        )
