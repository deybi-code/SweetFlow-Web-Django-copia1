import json

from django.http import JsonResponse
from django.views.decorators.csrf import csrf_exempt


@csrf_exempt
def mock_pedidos_api(request):
    """
    Solo para pruebas locales.
    Simula lo que hará la API real de Spring Boot (POST /api/pedidos)
    mientras el equipo de backend todavía no la termina.

    NO debe copiarse al proyecto final ni subirse como parte del ticket
    SCRUM-81; es únicamente para verificar que el flujo completo
    (formulario -> validación -> envío -> mensaje de éxito) funciona
    de punta a punta en tu máquina.
    """
    if request.method != "POST":
        return JsonResponse({"error": "Método no permitido"}, status=405)

    try:
        data = json.loads(request.body.decode("utf-8"))
    except json.JSONDecodeError:
        return JsonResponse({"error": "JSON inválido"}, status=400)

    print("=== Pedido recibido en el mock de Spring Boot ===")
    print(json.dumps(data, indent=2, ensure_ascii=False))

    # Simula una respuesta exitosa de creación, como haría el backend real.
    return JsonResponse({"mensaje": "Pedido registrado (mock)", "pedido": data}, status=201)


# Solo para pruebas locales.
# SCRUM-124/125 - Mock en memoria del catálogo de productos, mientras el
# backend real (epic SCRUM-121) no está listo. Se reinicia cada vez que
# reinicias el servidor de Django (runserver). Para usarlo: apunta
# SPRING_BOOT_API_URL (en core/.env) a http://127.0.0.1:8000/mock-api en
# vez de a Spring Boot, mientras pruebas el flujo end-to-end.
_PRODUCTOS_MOCK = [
    {"idProducto": 1, "nombre": "Torta de chocolate 1kg", "categoria": "torta", "precioBase": 120.0, "activo": True},
    {"idProducto": 2, "nombre": "Cupcakes temáticos (x12)", "categoria": "dulce_tematico", "precioBase": 90.0, "activo": True},
    {"idProducto": 3, "nombre": "Bocaditos salados (x50)", "categoria": "bocadito", "precioBase": 150.0, "activo": True},
]
_SIGUIENTE_ID_PRODUCTO = 4


@csrf_exempt
def mock_productos_api(request):
    """Simula GET/POST /api/productos para pruebas locales."""
    global _SIGUIENTE_ID_PRODUCTO

    if request.method == "GET":
        try:
            page = int(request.GET.get("page", 0))
            size = int(request.GET.get("size", 10))
        except ValueError:
            page = 0
            size = 10

        productos = _PRODUCTOS_MOCK
        if request.GET.get("activos") == "true":
            productos = [p for p in productos if p["activo"]]

        inicio = page * size
        contenido = productos[inicio:inicio + size]
        total_paginas = max(1, (len(productos) + size - 1) // size)

        return JsonResponse({
            "content": contenido,
            "totalPages": total_paginas,
            "totalElements": len(productos),
            "number": page,
        })

    if request.method == "POST":
        try:
            data = json.loads(request.body.decode("utf-8"))
        except json.JSONDecodeError:
            return JsonResponse({"error": "JSON inválido"}, status=400)

        nuevo = {
            "idProducto": _SIGUIENTE_ID_PRODUCTO,
            "nombre": data.get("nombre"),
            "categoria": data.get("categoria"),
            "precioBase": data.get("precioBase"),
            "activo": data.get("activo", True),
        }
        _SIGUIENTE_ID_PRODUCTO += 1
        _PRODUCTOS_MOCK.append(nuevo)
        return JsonResponse(nuevo, status=201)

    return JsonResponse({"error": "Método no permitido"}, status=405)


@csrf_exempt
def mock_producto_detalle_api(request, producto_id):
    """Simula PUT /api/productos/{id} para pruebas locales."""
    if request.method != "PUT":
        return JsonResponse({"error": "Método no permitido"}, status=405)

    try:
        data = json.loads(request.body.decode("utf-8"))
    except json.JSONDecodeError:
        return JsonResponse({"error": "JSON inválido"}, status=400)

    for producto in _PRODUCTOS_MOCK:
        if str(producto["idProducto"]) == str(producto_id):
            producto.update({
                "nombre": data.get("nombre", producto["nombre"]),
                "categoria": data.get("categoria", producto["categoria"]),
                "precioBase": data.get("precioBase", producto["precioBase"]),
                "activo": data.get("activo", producto["activo"]),
            })
            return JsonResponse(producto)

    return JsonResponse({"error": "Producto no encontrado"}, status=404)
