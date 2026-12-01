# Proyecto_tunkuluchu (Version 0.5.0)

# Cambios de Precio semanales

Siguiendo las observaciones del sistema original (Revisar los lanzamientos), mantenemos el pipeline presentado, pero reduciendo el scope, con la idea de mantener la propuesta inicial, el pipeline actual sigue los siguientes pasos:

1. Convierte un archivo de excel en **un solo archivo HTML** 
2. Fisicamente se revisan las promociones
3. Se manda por WhatsApp o correo, y se abre **sin internet y sin hosting**.

El HTML muestra los SKUs cuyo precio cambió en la última semana, separados en **Promociones**, **Bajaron** y **Subieron**.

## Archivos necasarios:

| Archivo | Para qué sirve |
|---|---|
| `Consulta de sql interna de cambios de precios` | Trae solo los SKUs que cambiaron de precio en los últimos 7 días. |
| `Archivo plantilla de excel` | Se cargan los resultados de la consulta de SQL y se señalan las promociones |
| `convertidor.py` + `plantilla_cambios.html` | Convertidor de archivos con la idea de generar el archivo final de HTML. |

## Estructura del Excel

| Columna | Qué poner |
|---|---|
| SKU | Clave del artículo |
| Descripcion | Nombre del artículo |
| Precio_Antes | Precio de hace una semana |
| Precio_Actual | Precio vigente |
| Fecha_Cambio | Fecha de la última actualización (se muestra debajo del SKU) |
| Direccion | SUBIO / BAJO. Solo para filtrar en Excel; el HTML lo calcula solo |
| **Promocion** | **Sí** = va a la sección Promociones. Vacío o No = va a Bajaron o Subieron |
| Categoria_Promo | Solo si es promoción. Lista desplegable (hoja Categorias), pero puedes escribir otra |

## Reglas del HTML

- Los productos marcados como promoción salen **solo** en la sección Promociones (no se repiten en Bajaron/Subieron).
- Bajaron y Subieron se ordenan del mayor al menor % de cambio.
- Hay buscador por SKU o descripción, y filtros Todo / Promociones / Bajaron / Subieron (también al tocar los recuadros de arriba).
- El convertidor avisa si un SKU está repetido, si tiene el mismo precio antes y ahora (no se incluye) o si está marcado como promoción pero subió.

## Modulo de actualización propia

El modulo de update_files.py nos permite actualizar los datos de manera automatica de nuestro archivo de excel, por medio de la funcion refresh_all_connections

**Punto importante, debido al excel y sus errores extraños, el modulo cierra cualquier instancia de excel abierto**

**Full Changelog**: https://github.com/EmirBurgosPaz/Proyecto_tunkuluchu/compare/v0.0.1...v0.5.0