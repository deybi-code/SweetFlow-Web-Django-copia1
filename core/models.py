from django.db import models


class ProductoImagen(models.Model):
    producto_id = models.CharField(max_length=100, unique=True)
    imagen = models.BinaryField()
    content_type = models.CharField(max_length=20)
    actualizado_en = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = "imagen de producto"
        verbose_name_plural = "imágenes de productos"

    def __str__(self):
        return f"Imagen del producto {self.producto_id}"


class PedidoDetalle(models.Model):
    pedido_id = models.CharField(max_length=100, unique=True)
    firma = models.CharField(max_length=300, blank=True, db_index=True)
    productos = models.JSONField(default=list)
    actualizado_en = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = "detalle de productos del pedido"
        verbose_name_plural = "detalles de productos de los pedidos"

    def __str__(self):
        return f"Productos del pedido {self.pedido_id}"
