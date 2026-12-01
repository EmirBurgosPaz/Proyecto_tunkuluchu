#!/usr/bin/env python3
"""
Convertidor Excel -> Cambios de Precio (HTML autocontenido)

Uso:
    py.exe .\convertidor_html.py datos_cambios_precio.xlsx
    py.exe .\convertidor_html.py datos_cambios_precio.xlsx --json

Genera en la carpeta "salida/":
    cambios_precio.html   -> un solo archivo con todos los datos (se abre sin internet)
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
import openpyxl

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
avisos = []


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


def leer(ruta):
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
        antes = numero(f.get("precioantes"), fl, "Precio_Antes")
        ahora = numero(f.get("precioactual"), fl, "Precio_Actual")
        if antes == ahora:
            avisos.append(f"Hoja Cambios, fila {fl}: {sku} tiene el mismo precio antes y ahora; no se incluyo.")
            continue
        promo = clave(f.get("promocion")) in MARCADOR_PROMO
        if promo and ahora > antes:
            avisos.append(f"Hoja Cambios, fila {fl}: {sku} esta marcado como promocion pero SUBIO de precio.")
        items.append({
            "sku": sku, "desc": texto(f.get("descripcion")),
            "antes": antes, "ahora": ahora, "fecha": texto(f.get("fechacambio")),
            "promo": promo, "cat": (texto(f.get("categoriapromo")) or "Promoción") if promo else "",
        })

    return {"empresa": empresa, "actualizado": actualizado, "periodo": periodo, "items": items}


def generar_html(plantilla, datos):
    js = json.dumps(datos, ensure_ascii=False).replace("</", "<\\/")
    return plantilla.replace(DATA_HARDCODED, js)


def main():
    ap = argparse.ArgumentParser(description="Convierte el Excel de Cambios de Precio en HTML.")
    ap.add_argument("excel", help="Ruta del archivo .xlsx")
    ap.add_argument("--json", action="store_true", help="Genera ademas datos.json")
    ap.add_argument("--salida", default="salida", help="Carpeta de salida (por defecto: salida)")
    a = ap.parse_args()
    
    ruta_pl = PATH_ORIGEN / "plantilla_cambios.html"
    if not ruta_pl.exists():
        sys.exit(f"ERROR: falta {ruta_pl.name} junto al convertidor.")
    datos = leer(a.excel)
    refresh_all_connections(PATH_ORIGEN/a.excel)
    out = Path(a.salida)
    out.mkdir(parents=True, exist_ok=True)

    f = out / "cambios_precio.html"
    f.write_text(generar_html(ruta_pl.read_text(encoding="utf-8"), datos), encoding="utf-8")
    it = datos["items"]
    sube = sum(1 for p in it if not p["promo"] and p["ahora"] > p["antes"])
    baja = sum(1 for p in it if not p["promo"] and p["ahora"] < p["antes"])
    logger.info(f"OK  {f}  ({len(it)} SKUs: {baja} bajaron, {sube} subieron, {len(it) - sube - baja} en promocion)")
    if a.json:
        (out / "datos.json").write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
        logger.info(f"OK  {out / 'datos.json'}")
    if avisos:
        print("\n")
        logger.warning("REVISA ESTOS AVISOS:")
        for x in avisos:
            logger.debug("  - " + x)



if __name__ == "__main__":
    main()
