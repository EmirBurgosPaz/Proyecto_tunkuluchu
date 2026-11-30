#!/usr/bin/env python3
"""
Convertidor Excel -> Tarjeta del Asesor (HTML autocontenido)

Uso:
    python convertidor.py datos_tarjeta_asesor.xlsx
    python convertidor.py datos_tarjeta_asesor.xlsx --por-asesor
    python convertidor.py datos_tarjeta_asesor.xlsx --json

Genera en la carpeta "salida/":
    tarjeta_asesor.html          -> un solo archivo con todos los datos (se abre sin internet)
    tarjeta_AS-01.html, ...       -> (con --por-asesor) un archivo por asesor, solo con SUS clientes
    datos.json                    -> (con --json) los datos sueltos, por si algun dia lo subes a un servidor

Requisito unico: pip install openpyxl
La plantilla de diseno (plantilla_tarjeta.html) debe estar en la misma carpeta que este script.
"""
import argparse
import datetime as dt
import json
import sys
import unicodedata
from pathlib import Path

try:
    import openpyxl
except ImportError:
    sys.exit("Falta la libreria openpyxl. Instalala con:  pip install openpyxl")

AQUI = Path(__file__).resolve().parent
MARCA = "/*__DATOS__*/"
avisos = []


def clave(texto):
    """'Línea_Crédito ' -> 'lineacredito' (para tolerar acentos, espacios y mayusculas)."""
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
    """Devuelve una lista de diccionarios {encabezado_normalizado: valor}, saltando filas vacias."""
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
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def numero(v, hoja_, fila, col):
    if v is None or str(v).strip() == "":
        return 0
    if isinstance(v, (int, float)):
        return v
    s = str(v).replace("$", "").replace(",", "").replace("MXN", "").strip()
    try:
        return float(s)
    except ValueError:
        avisos.append(f"Hoja {hoja_}, fila {fila}: '{col}' no es numero ('{v}'), se uso 0.")
        return 0


def top_ancho(ws, col_id):
    """Hoja con columnas ID, 1, 2, ... 10  ->  {id: [prod1, prod2, ...]}"""
    res = {}
    for f in filas(ws):
        i = texto(f.get(clave(col_id)))
        if not i:
            continue
        prods = [texto(f.get(str(k))) for k in range(1, 11)]
        while prods and not prods[-1]:
            prods.pop()
        res[i] = prods
    return res


def leer(ruta):
    wb = openpyxl.load_workbook(ruta, data_only=True)  # data_only: toma el resultado de las formulas

    # Config (opcional)
    empresa, actualizado = "", ""
    ws = hoja(wb, "Config", obligatoria=False)
    if ws:
        for f in filas(ws):
            k, v = clave(f.get("dato")), f.get("valor")
            if k == "empresa":
                empresa = texto(v)
            elif k in ("fechaactualizacion", "actualizado", "fecha"):
                actualizado = v.strftime("%d/%m/%Y") if isinstance(v, (dt.date, dt.datetime)) else texto(v)
    if not actualizado:
        actualizado = dt.datetime.now().strftime("%d/%m/%Y %H:%M")

    asesores = []
    for f in filas(hoja(wb, "Asesores")):
        i = texto(f.get("idasesor"))
        if i:
            asesores.append({"id": i, "nombre": texto(f.get("nombre")), "zona": texto(f.get("zona"))})
    ids_asesor = {a["id"] for a in asesores}

    clientes, vistos = [], set()
    for f in filas(hoja(wb, "Clientes")):
        i, fl = texto(f.get("idcliente")), f["_fila"]
        if not i:
            continue
        if i in vistos:
            avisos.append(f"Hoja Clientes, fila {fl}: el ID '{i}' esta repetido.")
        vistos.add(i)
        a = texto(f.get("idasesor"))
        if a not in ids_asesor:
            avisos.append(f"Hoja Clientes, fila {fl}: el asesor '{a}' no existe en la hoja Asesores.")
        dpv = f.get("diasporvencer")
        clientes.append({
            "id": i, "nombre": texto(f.get("nombre")), "asesor": a,
            "linea": numero(f.get("lineacredito"), "Clientes", fl, "Linea_Credito"),
            "usado": numero(f.get("creditousado"), "Clientes", fl, "Credito_Usado"),
            "vencido": numero(f.get("creditovencido"), "Clientes", fl, "Credito_Vencido"),
            "diasVencido": numero(f.get("diasvencido"), "Clientes", fl, "Dias_Vencido"),
            "porVencer": numero(f.get("creditoporvencer"), "Clientes", fl, "Credito_Por_Vencer"),
            "diasPorVencer": "" if dpv in (None, "") else numero(dpv, "Clientes", fl, "Dias_Por_Vencer"),
        })

    ws = hoja(wb, "Top10_Compania")
    top_cia = [texto(f.get("producto")) for f in sorted(filas(ws), key=lambda f: numero(f.get("posicion"), "", 0, ""))]

    nuevos = []
    for f in filas(hoja(wb, "Productos_Nuevos")):
        if texto(f.get("sku")):
            nuevos.append({"sku": texto(f.get("sku")), "desc": texto(f.get("descripcion")),
                           "precio": numero(f.get("precio"), "Productos_Nuevos", f["_fila"], "Precio")})

    promos = []
    for f in filas(hoja(wb, "Promociones")):
        if texto(f.get("sku")):
            fl = f["_fila"]
            p = {"cat": texto(f.get("categoria")) or "General", "sku": texto(f.get("sku")),
                 "desc": texto(f.get("descripcion")),
                 "antes": numero(f.get("precioantes"), "Promociones", fl, "Precio_Antes"),
                 "ahora": numero(f.get("precioactual"), "Promociones", fl, "Precio_Actual")}
            if p["ahora"] > p["antes"]:
                avisos.append(f"Hoja Promociones, fila {fl}: el precio actual es MAYOR que el anterior ({p['sku']}).")
            promos.append(p)

    return {
        "empresa": empresa, "actualizado": actualizado,
        "asesores": asesores, "clientes": clientes,
        "top10Cliente": top_ancho(hoja(wb, "Top10_Cliente"), "ID_Cliente"),
        "top10Asesor": top_ancho(hoja(wb, "Top10_Asesor"), "ID_Asesor"),
        "top10Compania": top_cia, "nuevos": nuevos, "promos": promos,
    }


def solo_asesor(datos, aid):
    d = dict(datos)
    d["asesores"] = [a for a in datos["asesores"] if a["id"] == aid]
    d["clientes"] = [c for c in datos["clientes"] if c["asesor"] == aid]
    ids = {c["id"] for c in d["clientes"]}
    d["top10Cliente"] = {k: v for k, v in datos["top10Cliente"].items() if k in ids}
    d["top10Asesor"] = {k: v for k, v in datos["top10Asesor"].items() if k == aid}
    return d


def generar_html(plantilla, datos):
    js = json.dumps(datos, ensure_ascii=False).replace("</", "<\\/")
    return plantilla.replace(MARCA, js)


def main():
    ap = argparse.ArgumentParser(description="Convierte el Excel de la Tarjeta del Asesor en HTML.")
    ap.add_argument("excel", help="Ruta del archivo .xlsx")
    ap.add_argument("--por-asesor", action="store_true", help="Genera ademas un HTML por asesor con solo sus clientes")
    ap.add_argument("--json", action="store_true", help="Genera ademas datos.json")
    ap.add_argument("--salida", default="salida", help="Carpeta de salida (por defecto: salida)")
    a = ap.parse_args()

    ruta_pl = AQUI / "plantilla_tarjeta.html"
    if not ruta_pl.exists():
        sys.exit(f"ERROR: falta {ruta_pl.name} junto al convertidor.")
    plantilla = ruta_pl.read_text(encoding="utf-8")

    datos = leer(a.excel)
    out = Path(a.salida)
    out.mkdir(parents=True, exist_ok=True)

    (out / "tarjeta_asesor.html").write_text(generar_html(plantilla, datos), encoding="utf-8")
    print(f"OK  {out / 'tarjeta_asesor.html'}  ({len(datos['asesores'])} asesores, {len(datos['clientes'])} clientes)")

    if a.por_asesor:
        for ase in datos["asesores"]:
            f = out / f"tarjeta_{ase['id']}.html"
            f.write_text(generar_html(plantilla, solo_asesor(datos, ase["id"])), encoding="utf-8")
            print(f"OK  {f}")
    if a.json:
        (out / "datos.json").write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"OK  {out / 'datos.json'}")

    if avisos:
        print("\nREVISA ESTOS AVISOS:")
        for x in avisos:
            print("  - " + x)


if __name__ == "__main__":
    main()
