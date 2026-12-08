#!/usr/bin/env python3
r"""
Convertidor Excel -> Cambios de Precio (HTML autocontenido)

Uso:
    py.exe .\convertidor_html.py datos_cambios_precio.xlsx
    py.exe .\convertidor_html.py datos_cambios_precio.xlsx --json
    py.exe .\convertidor_html.py datos_cambios_precio.xlsx reporte_diciembre
        (el segundo dato es el nombre del HTML; si no lo pones se llama Bitacora_precios.html)
    py.exe .\convertidor_html.py datos_cambios_precio.xlsx --desde 01/12/2026
    py.exe .\convertidor_html.py datos_cambios_precio.xlsx --no-abrir
        (al terminar abre el HTML en el navegador; --no-abrir lo evita)

Genera en la carpeta "salida/":
    Bitacora_precios.html -> un solo archivo con todos los datos (se abre sin internet)
    datos.json            -> (con --json) los datos sueltos

Requisito unico: pip install openpyxl
La plantilla (plantilla_cambios.html) debe estar en la misma carpeta que este script.
"""
import argparse
import datetime as dt
import json
import sys
import unicodedata
import logging
import webbrowser
import openpyxl
import datetime as dt

from pathlib import Path
from update_files import refresh_all_connections


logging.basicConfig(
    level=logging.DEBUG,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.FileHandler("app.log", encoding="utf-8"),  # al archivo
        logging.StreamHandler(),                          # a la terminal
    ],
    force=True,
)
logger = logging.getLogger(__name__)

PATH_ORIGEN = Path(__file__).resolve().parent
DATA_HARDCODED = "/*__DATOS__*/"
MARCADOR_PROMO = {"si", "s", "x", "1", "true", "verdadero", "yes", "y", "promo", "promocion"}
NOMBRE_DEFAULT = "Bitacora_precios"
avisos = []

def a_fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = texto(v).split(" ")[0]
    for f in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None

def clave(texto):
    """'Precio_Antes ' -> 'precioantes' (tolera acentos, espacios y mayusculas)."""
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return "".join(ch for ch in t.lower() if ch.isalnum())


def hoja(wb, nombre, obligatoria=True):
    for ws in wb.worksheets:
        if clave(ws.title) == clave(nombre):
            return ws
    if obligatoria:
        sys.exit(f"ERROR: no encontre la hoja '{nombre}' en el Excel.")
    return None


def filas(ws):
    it = ws.iter_rows(values_only=True)
    try:
        enc = [clave(h) for h in next(it)]
    except StopIteration:
        return []
    salida = []
    for n, fila in enumerate(it, start=2):
        if fila is None or all(v is None or str(v).strip() == "" for v in fila):
            continue
        d = {enc[i]: v for i, v in enumerate(fila) if i < len(enc) and enc[i]}
        d["_fila"] = n
        salida.append(d)
    return salida


def texto(v):
    if v is None:
        return ""
    if isinstance(v, (dt.date, dt.datetime)):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def numero(v, fila, col):
    if v is None or str(v).strip() == "":
        avisos.append(f"Hoja Cambios, fila {fila}: '{col}' esta vacio, se uso 0.")
        return 0
    if isinstance(v, (int, float)):
        return v
    s = str(v).replace("$", "").replace(",", "").replace("MXN", "").strip()
    try:
        return float(s)
    except ValueError:
        avisos.append(f"Hoja Cambios, fila {fila}: '{col}' no es numero ('{v}'), se uso 0.")
        return 0


def leer(ruta, desde=None):
    wb = openpyxl.load_workbook(ruta, data_only=True)

    empresa, actualizado, periodo = "", "", ""
    ws = hoja(wb, "Config", obligatoria=False)
    if ws:
        for f in filas(ws):
            k, v = clave(f.get("dato")), f.get("valor")
            if k == "empresa":
                empresa = texto(v)
            elif k in ("fechaactualizacion", "actualizado", "fecha"):
                actualizado = texto(v)
            elif k == "periodo":
                periodo = texto(v)
    if not actualizado:
        actualizado = dt.datetime.now().strftime("%d/%m/%Y %H:%M")

    items, vistos = [], set()
    for f in filas(hoja(wb, "Cambios")):
        sku, fl = texto(f.get("sku")), f["_fila"]
        if not sku:
            continue
        if sku in vistos:
            avisos.append(f"Hoja Cambios, fila {fl}: el SKU '{sku}' esta repetido.")
        vistos.add(sku)
        if desde:
            fc = a_fecha(f.get("fechacambio"))
            if fc is None:
                avisos.append(f"Hoja Cambios, fila {fl}: {sku} no tiene Fecha_Cambio valida; no se incluyo (usaste --desde).")
                continue
            if fc < desde:
                continue
        antes = numero(f.get("precioantes"), fl, "Precio_Antes")
        ahora = numero(f.get("precioactual"), fl, "Precio_Actual")
        # NUEVO: mismo precio solo se incluye si Direccion = REGRESO (cambio en el mes y volvio)
        regreso = antes == ahora
        if regreso and "regres" not in clave(f.get("direccion")):
            avisos.append(f"Hoja Cambios, fila {fl}: {sku} tiene el mismo precio antes y ahora; no se incluyo "
                          "(si cambio en el mes y regreso, pon REGRESO en Direccion).")
            continue
        promo = clave(f.get("promocion")) in MARCADOR_PROMO
        if promo and ahora > antes:
            avisos.append(f"Hoja Cambios, fila {fl}: {sku} esta marcado como promocion pero SUBIO de precio.")
        items.append({
            "sku": sku, "desc": texto(f.get("descripcion")),
            "antes": antes, "ahora": ahora, "fecha": texto(f.get("fechacambio")),
            "promo": promo, "regreso": regreso,
            "cat": (texto(f.get("categoriapromo")) or "Promoción") if promo else "",
        })

    return {"empresa": empresa, "actualizado": actualizado, "periodo": periodo, "items": items}


def generar_html(plantilla, datos):
    js = json.dumps(datos, ensure_ascii=False).replace("</", "<\\/")
    return plantilla.replace(DATA_HARDCODED, js)



def main():
    ap = argparse.ArgumentParser(description="Convierte el Excel de Cambios de Precio en HTML.")
    ap.add_argument("excel", help="Ruta del archivo .xlsx")
    ap.add_argument("nombre", nargs="?", default=NOMBRE_DEFAULT,
                    help=f"Nombre del HTML de salida (opcional, por defecto: {NOMBRE_DEFAULT})")
    ap.add_argument("--json", action="store_true", help="Genera ademas datos.json")
    ap.add_argument("--salida", default="salida", help="Carpeta de salida (por defecto: salida)")
    ap.add_argument("--no-abrir", action="store_true", help="No abrir el HTML en el navegador al terminar")
    ap.add_argument("--desde", help="Solo SKUs con Fecha_Cambio igual o posterior a esta fecha")
    input_user = ap.parse_args()

    desde = None
    if input_user.desde:
        desde = a_fecha(input_user.desde)
        if desde is None:
            sys.exit(f"ERROR: no entendi la fecha '{input_user.desde}'. Usa DD/MM/AAAA.")

    ruta_pl = PATH_ORIGEN / "plantilla_cambios.html"
    if not ruta_pl.exists():
        sys.exit(f"ERROR: falta {ruta_pl.name} junto al convertidor.")

    # Se refresca ANTES de leer, para que el HTML lleve los datos ya actualizados
    refresh_all_connections(PATH_ORIGEN/input_user.excel)
    datos = leer(input_user.excel, desde)
    if desde and not datos["periodo"]:
        datos["periodo"] = "Cambios desde el " + desde.strftime("%d/%m/%Y")

    out = Path(input_user.salida)
    out.mkdir(parents=True, exist_ok=True)

    nombre = input_user.nombre.strip() or NOMBRE_DEFAULT
    if not nombre.lower().endswith((".html", ".htm")):
        nombre += ".html"
    f = Path(nombre) if Path(nombre).parent != Path(".") else out / nombre
    f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text(generar_html(ruta_pl.read_text(encoding="utf-8"), datos), encoding="utf-8")
    it = datos["items"]
    sube = sum(1 for p in it if not p["promo"] and p["ahora"] > p["antes"])
    baja = sum(1 for p in it if not p["promo"] and p["ahora"] < p["antes"])
    reg = sum(1 for p in it if not p["promo"] and p["regreso"])
    logger.info(f"OK  {f}  ({len(it)} SKUs: {baja} bajaron, {sube} subieron, {reg} regresaron, "
                f"{len(it) - sube - baja - reg} en promocion)")
    if input_user.json:
        (out / "datos.json").write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
        logger.info(f"OK  {out / 'datos.json'}")
    if avisos:
        print("\n")
        logger.warning("REVISA ESTOS AVISOS:")
        for x in avisos:
            logger.debug("  - " + x)

    if not input_user.no_abrir:
        try:
            webbrowser.open(f.resolve().as_uri())
            logger.info(f"Abriendo {f.name} en el navegador")
        except Exception as e:
            logger.warning(f"No se pudo abrir el navegador ({e}). Abre a mano: {f.resolve()}")



if __name__ == "__main__":
    main()
