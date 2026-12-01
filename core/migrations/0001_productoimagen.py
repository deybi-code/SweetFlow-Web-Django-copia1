from django.db import migrations, models


class Migration(migrations.Migration):
    initial = True

    dependencies = []

    operations = [
        migrations.CreateModel(
            name="ProductoImagen",
            fields=[
                ("id", models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name="ID")),
                ("producto_id", models.CharField(max_length=100, unique=True)),
                ("imagen", models.BinaryField()),
                ("content_type", models.CharField(max_length=20)),
                ("actualizado_en", models.DateTimeField(auto_now=True)),
            ],
            options={
                "verbose_name": "imagen de producto",
                "verbose_name_plural": "imágenes de productos",
            },
        ),
    ]
