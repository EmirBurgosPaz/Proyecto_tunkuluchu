# Proyecto_tunkuluchu (Version 0.0.1)

# Tarjeta del Asesor: guía rápida

Con esto conviertes tu Excel en **un solo archivo HTML** que mandas por WhatsApp o correo. El asesor lo abre en su tableta, **sin internet y sin hosting**.

## Qué hay en la carpeta

| Archivo | Para qué sirve |
|---|---|
| `datos_tarjeta_asesor.xlsx` | Plantilla de Excel con datos de ejemplo. Aquí capturas tu información. |
| `convertidor.html` | **El convertidor sin instalar nada.** Ábrelo con Chrome o Edge en tu computadora. |
| `convertidor.py` + `plantilla_tarjeta.html` | El mismo convertidor como script de Python (opcional, por si quieres automatizarlo). |
| `ejemplo/tarjeta_asesor.html` | Resultado de ejemplo con todos los asesores. |
| `ejemplo/tarjeta_AS-01.html` | Resultado de ejemplo de un solo asesor. |

## Paso a paso (cada vez que actualices)

1. Abre `datos_tarjeta_asesor.xlsx`, actualiza los datos y **guarda**.
2. Abre `convertidor.html` (doble clic) y arrastra el Excel a la caja punteada.
3. Revisa el resumen y los avisos (si hay un ID mal escrito, ahí te lo dice con la fila).
4. Descarga:
   - **tarjeta_asesor.html**: un archivo con todos los asesores, o
   - **un archivo por asesor**: cada quien recibe solo **sus** clientes (recomendado, porque el crédito es información sensible).
5. Manda el HTML por WhatsApp o correo. En la tableta se abre con el navegador (en WhatsApp: tocar el archivo → abrir con Chrome).

La fecha de actualización aparece arriba en la tarjeta para que el asesor sepa si tiene la versión vigente.

## Estructura del Excel

Reglas generales: **no cambies los nombres de las hojas ni los encabezados** (fila 1). Puedes agregar o borrar filas libremente, usar fórmulas o pegar datos de tu sistema. Mayúsculas y acentos en los encabezados no importan.

### Config
| Dato | Valor |
|---|---|
| Empresa | Nombre que sale en el encabezado |
| Fecha_Actualizacion | Fecha que verán los asesores. Si la dejas vacía, se usa la fecha en que conviertes. |

### Asesores (una fila por asesor)
`ID_Asesor` · `Nombre` · `Zona`

### Clientes (una fila por cliente)
| Columna | Qué poner |
|---|---|
| ID_Cliente | Clave única, ej. CLI-003 |
| Nombre | Razón social o nombre comercial |
| ID_Asesor | Debe existir en la hoja Asesores (la celda tiene lista desplegable) |
| Linea_Credito | Línea total autorizada |
| Credito_Usado | Saldo usado |
| Credito_Vencido | Saldo vencido (0 si está al corriente) |
| Dias_Vencido | Días de atraso. **Más de 30 muestra “Alerta crítica”.** |
| Credito_Por_Vencer | Saldo próximo a vencer |
| Dias_Por_Vencer | Días que faltan para el vencimiento |

El **crédito disponible** y el **% de utilización** se calculan solos (Línea − Usado).

### Top10_Cliente / Top10_Asesor
Una fila por cliente (o por asesor). Columna A = ID, columnas `1` a `10` = productos en orden de ranking. Puedes dejar huecos al final si tiene menos de 10.

### Top10_Compania
`Posicion` · `Producto` (10 filas, una lista para toda la empresa).

En la tarjeta se **resaltan en amarillo** los productos del cliente que también están en el Top del asesor o de la compañía.

### Productos_Nuevos
`SKU` · `Descripcion` · `Precio`

### Promociones
`Categoria` · `SKU` · `Descripcion` · `Precio_Antes` · `Precio_Actual`

La categoría es texto libre (Básicas, Rompeprecios, Flash, Sabadazos…). Cada categoría distinta sale como una tarjeta con su botón de filtro. El **ahorro** ($ y %) se calcula solo.

## Opción con Python (opcional)

Solo si prefieres automatizarlo, por ejemplo para correrlo en tu servidor cada mañana:

```
pip install openpyxl
python convertidor.py datos_tarjeta_asesor.xlsx --por-asesor --json
```

Deja los archivos en la carpeta `salida/`. `--por-asesor` genera un archivo por asesor y `--json` genera `datos.json` (por si algún día lo publicas en un servidor en lugar de mandar el archivo).

## Sobre la seguridad de los datos de crédito

- El HTML **no tiene contraseña**: quien tenga el archivo puede verlo. Por eso conviene mandar **un archivo por asesor**.
- Pide a los asesores borrar la versión anterior cuando reciban la nueva.
- Si más adelante necesitas control de acceso real (contraseña, revocar acceso), el siguiente paso sería publicarlo en un servidor con usuario y contraseña, usando el `datos.json`.

**Full Changelog**: https://github.com/EmirBurgosPaz/Open_Source_Project_Manager/compare/v0.0.0...v0.0.1