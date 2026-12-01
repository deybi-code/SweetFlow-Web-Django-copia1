<div align="center">

<img width="300" alt="logo-proyect" src="https://github.com/user-attachments/assets/5779bed8-8f11-47ba-9708-9305a1cdc992" />

<br/>
# SweetFlow — Panel Web

### Sistema Integral de Gestión para Vizio's Catering & Pastelería Fina

[![Django](https://img.shields.io/badge/Django-6.1-092E20?style=for-the-badge&logo=django&logoColor=white)](https://www.djangoproject.com/)
[![Python](https://img.shields.io/badge/Python-3.13-E8637A?style=for-the-badge&logo=python&logoColor=white)](https://www.python.org/)
[![PostgreSQL](https://img.shields.io/badge/PostgreSQL-17-C94960?style=for-the-badge&logo=postgresql&logoColor=white)](https://www.postgresql.org/)
[![Versión](https://img.shields.io/badge/Versi%C3%B3n-2.2.0-E8637A?style=for-the-badge)](#versiones)
[![Estado](https://img.shields.io/badge/Estado-En%20desarrollo-F7D6DC?style=for-the-badge)](#)
[![Licencia](https://img.shields.io/badge/Licencia-Privada-7A5C46?style=for-the-badge)](#)

</div>

<br/>

##  Descripción

**SweetFlow** es el módulo de panel administrativo web dentro de una arquitectura
de tres repositorios (**Panel Web · API REST · App Móvil**), desarrollado para
digitalizar y centralizar la operación de **Vizio's Catering & Pastelería Fina**:
captura de pedidos, seguimiento de estado y control de la identidad visual de
marca en todas las plataformas del negocio.

Este repositorio corresponde específicamente al **Panel Web**, construido en
**Django**, encargado de la captura de pedidos y su comunicación vía HTTP con
la API de orquestación desarrollada en **Spring Boot**.

<br/>

## Versiones

### 2.2.0 — Pedidos y pagos más seguros

- Se pueden registrar pagos parciales; se rechazan pagos superiores al saldo y
  el recibo se habilita solo cuando el pedido está completamente pagado.
- La fecha de entrega se puede reprogramar hasta dos días antes o después de
  la fecha original, sin ampliar el límite con cambios sucesivos.
- Cada pedido conserva el nombre del cliente ingresado al registrarlo,
  independientemente de los datos compartidos por teléfono.
- Los reportes aceptan rangos personalizados y exportan a Excel el mismo
  periodo seleccionado.
- Se mejoró el diseño adaptable del calendario, los formularios y las tablas,
  y se añadieron mensajes y páginas de error más claros.
- Se retiró la música de fondo del panel.

### 2.1.3 — Gestión de estados desde el calendario

- Se pueden cambiar manualmente los estados de los pedidos desde el calendario,
  usando los valores que acepta la API.
- Los pedidos conservan un color según su estado, independientemente de si
  tienen pagos pendientes.
- Se reorganizó el detalle del pedido en un diseño de dos columnas para
  computadora que se adapta a una columna en pantallas pequeñas.

### 2.1.0 — Mejoras de gestión y experiencia del panel

- Se refinó la identidad visual del panel con una presentación más consistente,
  adaptable a escritorio y móvil.
- El calendario permite filtrar pedidos por estado y consultar el detalle de
  productos; se mejoraron los datos de productos en los recibos, junto con el
  método de pago.
- Se conserva en Django el detalle de productos de los pedidos para recuperarlo
  en calendarios y recibos cuando la API no lo devuelve. La migración
  `core.0002_pedido_detalle_persistente` añade esa persistencia.
- Se reforzaron el catálogo y el formulario de pedidos, incluidas las imágenes
  de productos y la disponibilidad de los productos en el catálogo.
- Se añadieron controles de seguridad al inicio de sesión, incluida una
  verificación CAPTCHA tras varios intentos fallidos, y se reforzó la
  protección de las vistas internas.
- Se mejoraron los recibos PDF, los reportes y el arqueo de caja, además de
  incorporar exportaciones de los reportes.
- Se añadieron animaciones respetuosas con la preferencia de movimiento
  reducido y un reproductor opcional de música con controles de reproducción y
  volumen.

Esta versión menor incorpora mejoras funcionales compatibles con la línea 2.x.

<br/>

## Arquitectura del sistema

| Repositorio | Tecnología | Responsabilidad |
|---|---|---|
| **SweetFlow-Web-Django** *(este repo)* | Django + PostgreSQL | Panel web: captura y gestión de pedidos |
| SweetFlow-API | Spring Boot | Orquestación, lógica de negocio y persistencia central |
| SweetFlow-Android | Kotlin | App móvil para el equipo operativo |

Los tres repositorios se comunican mediante una **API REST** común, con
autenticación basada en tokens (JWT) y un contrato de datos compartido.

<br/>

##  Características principales

-  **Autenticación y seguridad de sesión** — módulos de acceso seguros vía
  consumo de servicios REST con autenticación basada en tokens y control de
  roles y permisos.
-  **Gestión de pedidos en tiempo real** — captura, seguimiento y
  actualización del estado de pedidos de pastelería y catering.
-  **Integración nativa con arquitectura multirepo** — comunicación
  desacoplada vía HTTP (`requests`) con la API de orquestación en Spring Boot.
-  **Persistencia robusta** — conexión a PostgreSQL para el almacenamiento
  seguro de transacciones, catálogos y registros de clientes.
- **Estandarización UI/UX** — paleta de colores e identidad visual
  unificada entre el Panel Web y la App Móvil (acordado en retro de Sprint 1).
-  **Validaciones de negocio** — reglas reales del cliente aplicadas en
  formulario (ej. anticipación mínima de 7 días para tortas, confirmación de
  adelanto del 50%).

<br/>

##  Stack tecnológico

| Categoría | Tecnología |
|---|---|
| Backend / Framework | Django 6.1 |
| Lenguaje | Python 3.13 |
| Base de datos | PostgreSQL |
| Comunicación HTTP | `requests` |
| Gestión de imágenes | Pillow |
| Variables de entorno | `python-dotenv` |
| Control de versiones | Git / GitHub |
| Gestión ágil | Jira (Scrum) |

<br/>

##  Identidad de marca

| Color | Uso | Código |
|---|---|---|
|  Rosa frosting | Color principal de marca | `#E8637A` |
|  Marrón chocolate | Textos y detalles | `#7A5C46` |
|  Crema | Fondo general | `#FFF8F2` |
| Rosa pastel | Fondos suaves / énfasis | `#F7D6DC` |

Definidos como variables CSS en `static/css/colors.css`, compartidos con el
equipo de Android para mantener una sola identidad visual en ambas
plataformas.

<br/>

##  Estructura del proyecto

```
SweetFlow-Web-Django-/
├── core/
│   ├── forms.py          # Formulario de captura de pedidos (PedidoForm)
│   ├── services.py       # Cliente HTTP hacia la API (Spring Boot)
│   ├── views.py
│   ├── urls.py
│   └── mock_api.py       # Mock temporal mientras la API real no está lista
├── sweetflow_web/
│   ├── settings.py
│   └── urls.py
├── static/css/
│   └── colors.css        # Paleta de colores unificada
├── templates/
│   ├── base.html
│   └── core/pedido_form.html
├── requirements.txt
└── .env.example
```

<br/>

##  Instalación y configuración

```bash
# 1. Clonar el repositorio
git clone https://github.com/deybi-code/SweetFlow-Web-Django-.git
cd SweetFlow-Web-Django-

# 2. Crear entorno virtual
python -m venv venv
venv\Scripts\activate        # Windows
# source venv/bin/activate   # macOS / Linux

# 3. Instalar dependencias
pip install -r requirements.txt

# 4. Configurar variables de entorno
copy .env.example .env       # Windows
# cp .env.example .env       # macOS / Linux
# Completa tus credenciales de PostgreSQL y una SECRET_KEY propia

# 5. Ejecutar migraciones
python manage.py migrate

# 6. Levantar el servidor
python manage.py runserver
```

Visita **http://127.0.0.1:8000/pedidos/nuevo/**

<br/>

##  Variables de entorno

| Variable | Descripción |
|---|---|
| `DB_NAME` | Nombre de la base de datos PostgreSQL |
| `DB_USER` | Usuario de la base de datos |
| `DB_PASSWORD` | Contraseña de la base de datos |
| `DB_HOST` | Host de la base de datos |
| `DB_PORT` | Puerto (default `5432`) |
| `SECRET_KEY` | Clave secreta de Django (única por entorno) |

>  El archivo `.env` nunca debe subirse al repositorio. Usa `.env.example`
> como plantilla.

<br/>

##  Reglas de negocio implementadas

- Las **tortas** deben solicitarse con un mínimo de **7 días de anticipación**.
- Un pedido solo se considera confirmado con el **50% de adelanto pagado**.
- Todos los campos marcados como obligatorios deben completarse antes de
  enviar el pedido a la API.
- Los detalles de productos recibidos de la API se guardan en Django para
  conservarlos entre sesiones y generar recibos actualizados. Para instalar
  esta persistencia, ejecuta `python manage.py migrate`.
- Para importar productos históricos desde un Excel con hojas `Pedidos` y
  `Productos`, primero valida el archivo sin escribir:

  ```powershell
  python manage.py importar_detalles_pedidos "C:\ruta\historial_pedidos.xlsx"
  ```

  La importación es de solo lectura por defecto, valida que los subtotales
  coincidan con el total de cada pedido, y conserva detalles existentes. Para
  confirmar la escritura en una base local:

  ```powershell
  python manage.py importar_detalles_pedidos "C:\ruta\historial_pedidos.xlsx" --apply
  ```

  Si el archivo contiene detalles ficticios de demostración, se requiere
  añadir `--confirmar-demo`. El comando se niega a escribir en una base remota
  salvo que también se indique explícitamente `--confirmar-base-remota`.
  Aplica migraciones antes de importar; en los calendarios y recibos, Django
  recupera el detalle guardado cuando la API no lo incluye. Los datos no
  disponibles deben recuperarse o completarse: no se pueden reconstruir
  automáticamente.

<br/>

## 🗺️ Roadmap / Pendientes

- [ ] Retirar `core/mock_api.py` cuando la API real (Spring Boot) esté
      desplegada en el entorno compartido.
- [ ] Vista de login contra la API (`core/services.py` ya expone `login()`).
- [ ] Listado y seguimiento de estado de pedidos.

<br/>

##  Colaboradores

<table>
  <tr>
    <td align="center">
      <a href="https://github.com/deybi-code">
        <img src="https://github.com/deybi-code.png" width="90" style="border-radius:50%"/><br/>
        <b>Deybi</b>
      </a>
    </td>
    <td align="center">
      <a href="https://github.com/">
        <img src="https://github.com/identicons/gabriel.png" width="90" style="border-radius:50%"/><br/>
        <b>Gabriel</b>
      </a>
    </td>
    <td align="center">
      <a href="https://github.com/">
        <img src="https://github.com/identicons/fabricio.png" width="90" style="border-radius:50%"/><br/>
        <b>Fabricio</b>
      </a>
    </td>
  </tr>
</table>

.

<br/>

##  Licencia

Proyecto privado desarrollado para **Vizio's Catering & Pastelería Fina**.
Uso interno — todos los derechos reservados.

<div align="center">

*Hecho con 🩷 por el equipo SweetFlow*

</div>
