import datetime
import json
from decimal import Decimal

from django import forms

TIPO_PRODUCTO_CHOICES = [
    ("", "Selecciona un tipo de producto"),
    ("torta", "Torta"),
    ("dulce_tematico", "Dulce temático"),
    ("bocadito", "Bocadito"),
]

DIAS_MINIMOS_ANTICIPACION = 7


class LoginForm(forms.Form):
    """Formulario de inicio de sesión contra la API REST (Spring Boot)."""

    email = forms.EmailField(
        label="Correo",
        required=True,
        error_messages={"required": "El correo es obligatorio."},
        widget=forms.EmailInput(attrs={"placeholder": "admin@sweetflow.com"}),
    )

    password = forms.CharField(
        label="Contraseña",
        required=True,
        error_messages={"required": "La contraseña es obligatoria."},
        widget=forms.PasswordInput(attrs={"placeholder": "••••••••"}),
    )

    captcha = forms.CharField(
        label="Verificación de seguridad",
        required=False,
        widget=forms.TextInput(attrs={
            "placeholder": "Escribe lo que ves en la imagen",
            "inputmode": "text",
            "autocapitalize": "characters",
        }),
    )

    def __init__(self, *args, captcha_required=False, prompt=None, answer=None, **kwargs):
        super().__init__(*args, **kwargs)
        self.captcha_required = captcha_required
        self.captcha_prompt = prompt or ""
        self.captcha_answer = answer or ""
        if self.captcha_required:
            self.fields["captcha"].required = True
            self.fields["captcha"].label = "Verificación de seguridad"
            self.fields["captcha"].help_text = "Escribe lo que ves en la imagen."
            self.fields["captcha"].widget.attrs["autocomplete"] = "off"
        else:
            self.fields.pop("captcha")

    def clean_captcha(self):
        value = (self.cleaned_data.get("captcha") or "").strip()
        if not self.captcha_required:
            return value
        if value == "":
            raise forms.ValidationError("Debes completar la verificación de seguridad.")
        if str(self.captcha_answer or "").strip().lower() != str(value).strip().lower():
            raise forms.ValidationError("La verificación de seguridad es incorrecta.")
        return value


class PedidoForm(forms.Form):
    """
    Formulario de captura de pedidos para el Panel Web (Django).
    Los datos capturados aquí se envían a la API de Spring Boot
    mediante POST /api/pedidos (arquitectura tri-repositorio SweetFlow).
    """

    nombre_cliente = forms.CharField(
        label="Nombre del cliente",
        max_length=120,
        required=True,
        error_messages={"required": "El nombre del cliente es obligatorio."},
        widget=forms.TextInput(attrs={"placeholder": "Ej. María Pérez"}),
    )

    telefono_cliente = forms.CharField(
        label="Teléfono / WhatsApp",
        max_length=20,
        required=True,
        error_messages={"required": "El teléfono del cliente es obligatorio."},
        widget=forms.TextInput(attrs={"placeholder": "Ej. 987654321"}),
    )

    productos_json = forms.CharField(
        label="Productos",
        required=True,
        widget=forms.HiddenInput(),
        error_messages={"required": "Agrega al menos un producto al pedido."},
    )

    fecha_entrega = forms.DateField(
        label="Fecha de entrega",
        required=True,
        error_messages={"required": "La fecha de entrega es obligatoria."},
        widget=forms.DateInput(attrs={"type": "date"}),
    )

    horario_entrega = forms.TimeField(
        label="Hora de entrega",
        required=True,
        error_messages={"required": "La hora de entrega es obligatoria."},
        widget=forms.TimeInput(attrs={"type": "time"}),
    )

    adelanto_pagado = forms.BooleanField(
        label="Adelanto del 50% confirmado",
        required=False,
    )

    def clean_productos_json(self):
        raw_products = self.cleaned_data["productos_json"]
        try:
            products = json.loads(raw_products)
        except (TypeError, json.JSONDecodeError) as exc:
            raise forms.ValidationError("La lista de productos no es válida.") from exc

        if not isinstance(products, list) or not products:
            raise forms.ValidationError("Agrega al menos un producto al pedido.")
        if len(products) > 50:
            raise forms.ValidationError("Un pedido puede tener como máximo 50 productos diferentes.")

        validated = []
        for index, product in enumerate(products, start=1):
            if not isinstance(product, dict):
                raise forms.ValidationError(f"El producto {index} no es válido.")

            name = str(product.get("nombre", "")).strip()
            category = product.get("tipoProducto")
            description = str(product.get("descripcion", "")).strip()
            if not name or len(name) > 120:
                raise forms.ValidationError(f"Ingresa un nombre válido para el producto {index}.")
            if not isinstance(category, str) or category not in dict(TIPO_PRODUCTO_CHOICES[1:]):
                raise forms.ValidationError(f"Selecciona un tipo válido para el producto {index}.")
            if len(description) > 1000:
                raise forms.ValidationError(f"La descripción del producto {index} es demasiado larga.")
            if isinstance(product.get("cantidad"), bool):
                raise forms.ValidationError(f"Revisa la cantidad y el precio del producto {index}.")

            try:
                quantity = forms.IntegerField(min_value=1, max_value=999).clean(product.get("cantidad"))
                unit_price = forms.DecimalField(
                    min_value=Decimal("0.01"), max_digits=8, decimal_places=2
                ).clean(product.get("precioUnitario"))
                extras_cost = forms.DecimalField(
                    min_value=Decimal("0.00"), max_digits=8, decimal_places=2
                ).clean(product.get("costoExtras", 0))
            except forms.ValidationError as exc:
                raise forms.ValidationError(f"Revisa la cantidad, el precio y el costo de extras del producto {index}.") from exc

            item = {
                "nombre": name,
                "tipoProducto": category,
                "descripcion": description,
                "cantidad": quantity,
                "precioUnitario": unit_price,
                "costoExtras": extras_cost,
                "subtotal": (unit_price * quantity) + extras_cost,
            }
            product_id = product.get("idProducto")
            if product_id not in (None, ""):
                if isinstance(product_id, bool):
                    raise forms.ValidationError(f"El producto {index} del catálogo no es válido.")
                try:
                    item["idProducto"] = forms.IntegerField(min_value=1).clean(product_id)
                except forms.ValidationError as exc:
                    raise forms.ValidationError(f"El producto {index} del catálogo no es válido.") from exc
            validated.append(item)

        total = sum((item["subtotal"] for item in validated), Decimal("0"))
        try:
            total = forms.DecimalField(max_value=Decimal("999999.99"), max_digits=8, decimal_places=2).clean(total)
        except forms.ValidationError as exc:
            raise forms.ValidationError("El total del pedido supera el monto permitido.") from exc

        self.cleaned_data["monto_total_productos"] = total
        return validated

    def clean_fecha_entrega(self):
        fecha_entrega = self.cleaned_data.get("fecha_entrega")
        if fecha_entrega:
            zona_peru = datetime.timezone(datetime.timedelta(hours=-5))
            hoy = datetime.datetime.now(tz=zona_peru).date()
            dias_restantes = (fecha_entrega - hoy).days
            if dias_restantes < 0:
                raise forms.ValidationError("La fecha de entrega no puede ser anterior a hoy.")
            if dias_restantes < DIAS_MINIMOS_ANTICIPACION:
                raise forms.ValidationError(
                    f"El pedido debe solicitarse con al menos {DIAS_MINIMOS_ANTICIPACION} "
                    "días de anticipación (regla del negocio)."
                )
        return fecha_entrega

    def clean(self):
        cleaned_data = super().clean()
        fecha_entrega = cleaned_data.get("fecha_entrega")
        horario_entrega = cleaned_data.get("horario_entrega")
        if fecha_entrega and horario_entrega:
            zona_peru = datetime.timezone(datetime.timedelta(hours=-5))
            hoy = datetime.datetime.now(tz=zona_peru)
            fecha_hoy = hoy.date()
            if fecha_entrega == fecha_hoy and horario_entrega < hoy.time():
                raise forms.ValidationError("Si la entrega es hoy, la hora no puede ser anterior a la hora actual.")
        return cleaned_data

    def to_api_payload(self):
        """
        Transforma los datos limpios del formulario al JSON PLANO que espera
        el PedidoRequest real del backend Spring Boot (nombreCliente,
        telefonoCliente, fechaEntrega, franjaHoraria, montoTotal, montoAdelanto).
        """
        data = self.cleaned_data
        precio_total = data["monto_total_productos"]
        monto_adelanto = (precio_total / 2) if data["adelanto_pagado"] else 0
        return {
            "nombreCliente": data["nombre_cliente"],
            "telefonoCliente": data["telefono_cliente"],
            "fechaEntrega": data["fecha_entrega"].isoformat(),
            "franjaHoraria": data["horario_entrega"].strftime("%H:%M"),
            "montoTotal": float(precio_total),
            "montoAdelanto": float(monto_adelanto),
            "productos": [
                {
                    **(
                        {"idProducto": item["idProducto"]}
                        if "idProducto" in item
                        else {}
                    ),
                    "nombre": item["nombre"],
                    "tipoProducto": item["tipoProducto"],
                    "descripcion": item["descripcion"],
                    "cantidad": item["cantidad"],
                    "precioUnitario": float(item["precioUnitario"]),
                    "costoExtras": float(item.get("costoExtras", 0)),
                    "subtotal": float(item["subtotal"]),
                }
                for item in data["productos_json"]
            ],
        }


# SCRUM-97 - Métodos de pago aceptados por el negocio (definidos en la
# entrevista con el cliente: Vizio's Catering & Pastelería Fina).
METODO_PAGO_CHOICES = [
    ("", "Selecciona un método de pago"),
    ("YAPE", "Yape"),
    ("PLIN", "Plin"),
    ("EFECTIVO", "Efectivo"),
    ("TRANSFERENCIA", "Transferencia"),
]


class RegistroPagoForm(forms.Form):
    """
    SCRUM-97 - Formulario del modal para registrar el método de pago
    (Yape/Plin/Efectivo/Transferencia) y el monto cobrado sobre un pedido.
    Se envía a la API REST (Spring Boot) para liquidar el saldo del pedido.
    """

    metodo_pago = forms.ChoiceField(
        label="Método de pago",
        choices=METODO_PAGO_CHOICES,
        required=True,
        error_messages={"required": "Debes seleccionar el método de pago."},
    )

    monto_cobrado = forms.DecimalField(
        label="Monto cobrado (S/)",
        required=True,
        min_value=0.01,
        max_digits=8,
        decimal_places=2,
        error_messages={
            "required": "El monto cobrado es obligatorio.",
            "min_value": "El monto cobrado debe ser mayor a S/ 0.00.",
        },
        widget=forms.NumberInput(attrs={"placeholder": "Ej. 120.00", "step": "0.01"}),
    )

    def to_api_payload(self):
        """
        Transforma los datos limpios al JSON que espera el endpoint de
        liquidación de pagos del backend Spring Boot (PagoRequest:
        metodoPago, montoPago).

        SCRUM-99 (fix conexión, parte 2) - Se corrige la clave "montoCobrado"
        a "montoPago": es el nombre real del campo en PagoRequest.java. Con
        la clave antigua, Spring recibía montoPago = null y rechazaba el pago.
        """
        data = self.cleaned_data
        return {
            "metodoPago": data["metodo_pago"],
            "montoPago": float(data["monto_cobrado"]),
        }


class ReprogramarPedidoForm(forms.Form):
    fecha_entrega = forms.DateField(
        label="Nueva fecha de entrega",
        required=True,
        input_formats=["%Y-%m-%d"],
        error_messages={
            "required": "Selecciona la nueva fecha de entrega.",
            "invalid": "Selecciona una fecha válida.",
        },
    )

    def to_api_payload(self):
        return {"fechaEntrega": self.cleaned_data["fecha_entrega"].isoformat()}


class ProductoForm(forms.Form):
    """
    SCRUM-124 - Formulario del modal de registro/edición del catálogo de
    productos y precios base.

    Contrato con el backend Spring Boot: POST/PUT sobre /api/productos con
    el payload {nombre, categoria, precioBase, activo}.
    """

    nombre = forms.CharField(
        label="Nombre del producto",
        max_length=120,
        required=True,
        error_messages={"required": "El nombre del producto es obligatorio."},
        widget=forms.TextInput(attrs={"placeholder": "Ej. Torta de chocolate 1kg"}),
    )

    categoria = forms.ChoiceField(
        label="Categoría",
        choices=TIPO_PRODUCTO_CHOICES,
        required=True,
        error_messages={"required": "Debes seleccionar una categoría."},
    )

    precio_base = forms.DecimalField(
        label="Precio base (S/)",
        required=True,
        min_value=0.01,
        max_digits=8,
        decimal_places=2,
        error_messages={
            "required": "El precio base es obligatorio.",
            "min_value": "El precio base debe ser mayor a S/ 0.00.",
        },
        widget=forms.NumberInput(attrs={"placeholder": "Ej. 180.00", "step": "0.01"}),
    )

    activo = forms.BooleanField(
        label="Disponible en el catálogo",
        required=False,
        initial=True,
        help_text="Solo los productos activos aparecen al crear un pedido nuevo (SCRUM-125).",
    )

    def to_api_payload(self):
        data = self.cleaned_data
        return {
            "nombre": data["nombre"],
            "categoria": data["categoria"],
            "precioBase": float(data["precio_base"]),
            "activo": data["activo"],
        }