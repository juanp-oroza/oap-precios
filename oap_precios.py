"""
Precios mayoristas diarios de productos agropecuarios (OAP - Bolivia)
=====================================================================

Descarga los "Boletines de Evolución de precios diarios" del Observatorio
Agroambiental y Productivo (OAP), extrae las tablas de cada PDF y arma una
base de datos en formato largo:

    fecha, ciudad, categoria, producto, unidad, precio_bs, boletin

Cada boletín trae la semana en curso (lunes a viernes) para varias ciudades.
Como un mismo día aparece en varios boletines de la semana, para cada
(fecha, ciudad, producto) se conserva el dato del boletín más reciente.

Uso:
    python oap_precios.py               # boletines nuevos (uso diario)
    python oap_precios.py --historico   # recorre todo el listado
    python oap_precios.py --reprocesar  # rehace data/raw desde data/pdf (sin internet)
    python oap_precios.py --consolidar  # solo regenera los CSV/Excel desde data/raw

Fuente: https://oap.produccion.gob.bo/boletin-diario-page/
Autor:  Juan Pablo Oroza Zambrana
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
import time
import unicodedata
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import pdfplumber
import requests

BASE = "https://oap.produccion.gob.bo"
LISTADO = BASE + "/boletin-diario-page/"
UA = {"User-Agent": "Mozilla/5.0 (oap-precios; investigacion academica)"}

RAIZ = Path(__file__).resolve().parent
DATA = RAIZ / "data"
PDF_DIR = DATA / "pdf"          # PDFs originales (no se suben a git)
RAW_DIR = DATA / "raw"          # un CSV por boletín, tal como viene en el PDF
REGISTRO = DATA / "registro_descargas.csv"
SALIDA = DATA / "precios_diarios.csv"
CATALOGO = DATA / "productos.csv"
EXCEL = RAIZ / "OAP_precios.xlsx"

# algunos archivos traen sufijo: BOLETIN_DIARIO_2026-10-02-1.pdf
RE_PDF = re.compile(r'href="(https://oap\.produccion\.gob\.bo/wp-content/uploads/[^"]*?/'
                    r'(BOLETIN_DIARIO_\d{4}-\d{2}-\d{2}[^"/]*?)\.pdf)"', re.I)
RE_FECHA = re.compile(r"^\d{1,2}/\d{1,2}/\d{4}$")
CAMPOS_RAW = ["fecha", "ciudad", "categoria", "producto", "unidad", "precio_bs"]


# --------------------------------------------------------------------------- #
# Descarga
# --------------------------------------------------------------------------- #
def _get(url: str, intentos: int = 3, **kw) -> requests.Response:
    for i in range(intentos):
        try:
            r = requests.get(url, headers=UA, timeout=60, **kw)
            if r.status_code in (200, 404):
                return r
        except requests.RequestException:
            pass
        time.sleep(2 * (i + 1))
    raise RuntimeError(f"No se pudo descargar {url}")


def listar_boletines(conocidos: set[str], historico: bool) -> list[tuple[str, str]]:
    """Devuelve [(boletin, url_pdf)] recorriendo el listado paginado.
    En modo diario se detiene en la primera página sin boletines nuevos."""
    encontrados: dict[str, str] = {}
    pagina = 1
    while True:
        url = LISTADO if pagina == 1 else f"{LISTADO}page/{pagina}/"
        r = _get(url)
        if r.status_code == 404:
            break
        en_pagina = {m.group(2).upper(): m.group(1) for m in RE_PDF.finditer(r.text)}
        if not en_pagina:
            break
        nuevos = {k: v for k, v in en_pagina.items() if k not in encontrados}
        if not nuevos:          # la paginación se repite: fin del listado
            break
        encontrados.update(nuevos)
        if not historico and all(k in conocidos for k in en_pagina):
            break
        pagina += 1
        time.sleep(0.5)
    return sorted(encontrados.items())


def leer_registro() -> dict[str, dict]:
    if not REGISTRO.exists():
        return {}
    with REGISTRO.open(encoding="utf-8") as f:
        return {r["boletin"]: r for r in csv.DictReader(f)}


def guardar_registro(reg: dict[str, dict]) -> None:
    campos = ["boletin", "url", "estado", "registros", "fecha_proceso"]
    with REGISTRO.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=campos)
        w.writeheader()
        for k in sorted(reg):
            w.writerow({c: reg[k].get(c, "") for c in campos})


# --------------------------------------------------------------------------- #
# Lectura del PDF
# --------------------------------------------------------------------------- #
def _numero(s: str) -> float | None:
    s = re.sub(r"\s+", "", s)
    if s in ("", "n.s.r.", "-"):
        return None
    if s.count(".") > 1:                       # 1.050.00 -> 1050.00
        i = s.rfind(".")
        s = s[:i].replace(".", "") + s[i:]
    s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def _iso(d: str) -> str:
    dd, mm, yy = d.strip().split("/")
    return f"{yy}-{int(mm):02d}-{int(dd):02d}"


def parsear_pdf(ruta: Path) -> tuple[list[dict], list[str]]:
    """Extrae los precios de un boletín. Devuelve (registros, advertencias).

    Cada página tiene dos ciudades lado a lado; cada ciudad, una columna por día
    (lunes a viernes) y una de variación semanal que se descarta. Los valores se
    asignan a la columna del día según su posición horizontal, tomando como
    referencia la fila de fechas del encabezado."""
    registros, avisos = [], []
    with pdfplumber.open(ruta) as pdf:
        for npag, pag in enumerate(pdf.pages, 1):
            pal = [w for w in pag.extract_words(keep_blank_chars=True, x_tolerance=1.5)
                   if w["text"].strip()]
            fechas = sorted((w for w in pal if RE_FECHA.match(w["text"].strip())),
                            key=lambda w: w["x0"])
            if not fechas or len(fechas) % 2:
                avisos.append(f"p{npag}: {len(fechas)} fechas en el encabezado")
                continue
            top_f = fechas[0]["top"]
            ciudades = [w["text"].strip() for w in sorted(pal, key=lambda w: w["x0"])
                        # fila de ciudades: ~17 pt sobre las fechas (los días están a ~9 pt)
                        if 12 < top_f - w["top"] < 24
                        and not re.search(r"PRODUCTOS|UNIDAD|VARIACI|SEMANA", w["text"])]
            if len(ciudades) != 2:
                avisos.append(f"p{npag}: ciudades no identificadas {ciudades}")
                continue

            nd = len(fechas) // 2
            cols = []
            for k, f in enumerate(fechas):
                j = k % nd
                hi = fechas[k + 1]["x0"] - 12 if j < nd - 1 else f["x0"] + 38
                cols.append({"lado": k // nd, "fecha": _iso(f["text"]),
                             "lo": f["x0"] - 12, "hi": hi})

            pie = min((w["top"] for w in pal if w["text"].startswith("Fuente")),
                      default=pag.height)
            filas: dict[int, list] = defaultdict(list)
            for w in pal:
                if top_f + 3 < w["top"] < pie - 2:
                    filas[round(w["top"])].append(w)

            categoria = None
            for y in sorted(filas):
                fila = sorted(filas[y], key=lambda w: w["x0"])
                etiqueta = " ".join(w["text"].strip() for w in fila if w["x0"] < 100)
                if not etiqueta:
                    continue
                resto = [w for w in fila if w["x0"] >= 100]
                if not resto:
                    categoria = etiqueta
                    continue
                unidad = " ".join(w["text"].strip() for w in resto if w["x0"] < 235)
                # un valor puede venir partido en varias palabras ("1 " + ".050.00"):
                # se juntan todas las piezas que caen en la misma columna
                piezas: list[list[str]] = [[] for _ in cols]
                for w in resto:
                    t = w["text"].strip()
                    if w["x0"] < 235 or t == "-" or t in "↑↓=" or t.endswith("%"):
                        continue
                    for c, col in enumerate(cols):
                        if col["lo"] <= w["x0"] < col["hi"]:
                            piezas[c].append(t)
                            break
                for c, col in enumerate(cols):
                    if not piezas[c]:    # sin dato = día aún no publicado ("-")
                        continue
                    texto = "".join(piezas[c])
                    valor = _numero(texto)
                    if valor is None and "n.s.r." not in texto:
                        avisos.append(f"p{npag} {etiqueta}: valor ilegible '{texto}'")
                    registros.append({
                        "fecha": col["fecha"], "ciudad": ciudades[col["lado"]],
                        "categoria": categoria, "producto": etiqueta,
                        "unidad": unidad, "precio_bs": valor})
    return registros, avisos


def guardar_raw(boletin: str, registros: list[dict]) -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    with (RAW_DIR / f"{boletin}.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=CAMPOS_RAW)
        w.writeheader()
        w.writerows(registros)


# --------------------------------------------------------------------------- #
# Consolidación
# --------------------------------------------------------------------------- #
def _sin_tildes(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s)
                   if unicodedata.category(c) != "Mn")


def normalizar_ciudad(c: str) -> str:
    return _sin_tildes(c).upper().strip()


def normalizar_unidad(u: str) -> str:
    u = re.sub(r"\s+", " ", u).strip()
    u = re.sub(r"(?i)^kg\.?$", "1 Kg.", u)
    u = re.sub(r"(?i)^1 kg\.?$", "1 Kg.", u)
    if u in ("@", "qq."):
        u = "1 " + u
    return u


def consolidar(excel: bool = True) -> int:
    mejores: dict[tuple, dict] = {}
    for ruta in sorted(RAW_DIR.glob("BOLETIN_DIARIO_*.csv")):   # orden cronológico
        boletin = ruta.stem
        with ruta.open(encoding="utf-8") as f:
            for r in csv.DictReader(f):
                r["ciudad"] = normalizar_ciudad(r["ciudad"])
                r["unidad"] = normalizar_unidad(r["unidad"])
                r["precio_bs"] = r["precio_bs"] or ""
                r["boletin"] = boletin
                k = (r["fecha"], r["ciudad"], r["producto"])
                previo = mejores.get(k)
                # el boletín más reciente manda, salvo que no traiga dato y el anterior sí
                if previo is None or r["precio_bs"] != "" or previo["precio_bs"] == "":
                    mejores[k] = r

    filas = sorted(mejores.values(), key=lambda r: (r["fecha"], r["ciudad"], r["categoria"], r["producto"]))
    campos = ["fecha", "ciudad", "categoria", "producto", "unidad", "precio_bs", "boletin"]
    with SALIDA.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=campos)
        w.writeheader()
        w.writerows(filas)

    cat: dict[tuple, dict] = {}
    for r in filas:
        k = (r["categoria"], r["producto"], r["unidad"])
        c = cat.setdefault(k, {"categoria": k[0], "producto": k[1], "unidad": k[2],
                               "desde": r["fecha"], "hasta": r["fecha"], "ciudades": set()})
        c["desde"] = min(c["desde"], r["fecha"])
        c["hasta"] = max(c["hasta"], r["fecha"])
        c["ciudades"].add(r["ciudad"])
    with CATALOGO.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["categoria", "producto", "unidad", "desde", "hasta", "ciudades"])
        w.writeheader()
        for c in sorted(cat.values(), key=lambda c: (c["categoria"], c["producto"], c["desde"])):
            w.writerow({**c, "ciudades": ";".join(sorted(c["ciudades"]))})

    if excel:
        exportar_excel(filas)
    return len(filas)


def exportar_excel(filas: list[dict]) -> None:
    try:
        import pandas as pd
    except ImportError:
        print("  (pandas no instalado: se omite el Excel)")
        return
    df = pd.DataFrame(filas)
    df["precio_bs"] = pd.to_numeric(df["precio_bs"], errors="coerce")
    df["fecha"] = pd.to_datetime(df["fecha"])
    with pd.ExcelWriter(EXCEL, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="datos_largo", index=False)
        for ciudad in sorted(df["ciudad"].unique()):
            sub = df[df["ciudad"] == ciudad]
            ancho = sub.pivot_table(index="fecha", columns=["producto"], values="precio_bs", aggfunc="last")
            ancho.index = ancho.index.date
            ancho.to_excel(xw, sheet_name=ciudad[:31])


# --------------------------------------------------------------------------- #
# Programa principal
# --------------------------------------------------------------------------- #
def procesar(boletin: str, ruta_pdf: Path, reg: dict, url: str = "") -> None:
    registros, avisos = parsear_pdf(ruta_pdf)
    guardar_raw(boletin, registros)
    for a in avisos[:5]:
        print(f"    aviso {boletin}: {a}")
    reg[boletin] = {"boletin": boletin, "url": url or reg.get(boletin, {}).get("url", ""),
                    "estado": "ok" if registros else "sin_datos",
                    "registros": len(registros),
                    "fecha_proceso": datetime.now().isoformat(timespec="seconds")}
    print(f"  {boletin}: {len(registros)} registros")


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--historico", action="store_true", help="recorrer todo el listado de boletines")
    ap.add_argument("--reprocesar", action="store_true", help="volver a leer los PDF de data/pdf")
    ap.add_argument("--consolidar", action="store_true", help="solo regenerar las salidas desde data/raw")
    ap.add_argument("--reintentar", action="store_true", help="volver a intentar boletines con error/404")
    ap.add_argument("--sin-excel", action="store_true")
    a = ap.parse_args()

    for d in (DATA, PDF_DIR, RAW_DIR):
        d.mkdir(parents=True, exist_ok=True)
    reg = leer_registro()

    if a.reprocesar:
        for ruta in sorted(PDF_DIR.glob("BOLETIN_DIARIO_*.pdf")):
            procesar(ruta.stem.upper(), ruta, reg)
        guardar_registro(reg)
    elif not a.consolidar:
        hechos = {k for k, v in reg.items() if v["estado"] == "ok"
                  or (v["estado"] == "404" and not a.reintentar)}
        lista = listar_boletines(hechos, a.historico)
        pendientes = [(b, u) for b, u in lista if b not in hechos]
        print(f"Boletines en el listado: {len(lista)} · pendientes: {len(pendientes)}")
        for boletin, url in pendientes:
            r = _get(url)
            if r.status_code == 404:
                reg[boletin] = {"boletin": boletin, "url": url, "estado": "404", "registros": 0,
                                "fecha_proceso": datetime.now().isoformat(timespec="seconds")}
                print(f"  {boletin}: el PDF no existe en el servidor (404)")
                continue
            ruta = PDF_DIR / f"{boletin}.pdf"
            ruta.write_bytes(r.content)
            try:
                procesar(boletin, ruta, reg, url)
            except Exception as e:                       # PDF dañado o formato nuevo
                reg[boletin] = {"boletin": boletin, "url": url, "estado": f"error: {e}"[:200],
                                "registros": 0, "fecha_proceso": datetime.now().isoformat(timespec="seconds")}
                print(f"  {boletin}: ERROR {e}")
            time.sleep(1.5)     # el servidor del OAP se satura con muchas descargas seguidas
        guardar_registro(reg)

    n = consolidar(excel=not a.sin_excel)
    print(f"precios_diarios.csv: {n} filas")


if __name__ == "__main__":
    sys.exit(main())
