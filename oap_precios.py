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
import json
import logging
import shutil
import subprocess
import traceback
from logging.handlers import RotatingFileHandler
from datetime import datetime, timedelta, timezone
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
STATUS = RAIZ / "status.json"
LOG_DIR = RAIZ / "logs"
LOG = LOG_DIR / "oap_precios.log"
# registro central de scrapers (solo existe en la PC del autor; en GitHub Actions se omite)
REGISTRY = RAIZ.parent / "scrapers_registry.json"
DIAS_MAX_SIN_DATOS = 7      # si el dato más reciente es más viejo, la corrida no es "ok"

log = logging.getLogger("oap_precios")


def configurar_log(ruta: Path = LOG) -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s", "%Y-%m-%d %H:%M:%S")
    archivo = RotatingFileHandler(ruta, maxBytes=2_000_000, backupCount=5, encoding="utf-8")
    archivo.setFormatter(fmt)
    consola = logging.StreamHandler(sys.stdout)
    consola.setFormatter(logging.Formatter("%(message)s"))
    log.handlers[:] = [archivo, consola]
    log.setLevel(logging.INFO)

TZ_BO = timezone(timedelta(hours=-4))          # Bolivia no tiene horario de verano
CAMPOS_CRITICOS = ["fecha", "ciudad", "producto", "unidad", "precio_bs"]
CIUDADES = ["LA PAZ", "SANTA CRUZ", "EL ALTO", "COCHABAMBA", "TARIJA", "SUCRE",
            "POTOSI", "ORURO", "COBIJA", "TRINIDAD"]

# algunos archivos traen sufijo: BOLETIN_DIARIO_2026-10-02-1.pdf
RE_PDF = re.compile(r'href="(https://oap\.produccion\.gob\.bo/wp-content/uploads/[^"]*?/'
                    r'(BOLETIN_DIARIO_\d{4}-\d{2}-\d{2}[^"/]*?)\.pdf)"', re.I)
RE_FECHA = re.compile(r"^\d{1,2}/\d{1,2}/\d{4}$")
CAMPOS_RAW = ["fecha", "ciudad", "categoria", "producto", "unidad", "precio_bs"]


# --------------------------------------------------------------------------- #
# Descarga
# --------------------------------------------------------------------------- #
def _get(url: str, intentos: int = 4, **kw) -> requests.Response:
    for i in range(intentos):
        try:
            r = requests.get(url, headers=UA, timeout=60, **kw)
            if r.status_code in (200, 404):
                return r
        except requests.RequestException:
            pass
        time.sleep(2 ** (i + 1))       # 2, 4, 8 s
    raise RuntimeError(f"No se pudo descargar {url} tras {intentos} intentos")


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


def _fecha_boletin(boletin: str) -> str:
    """BOLETIN_DIARIO_2026-12-16-3 -> 2026-12-16 (el sufijo -N es una nueva subida del mismo día)."""
    m = re.search(r"\d{4}-\d{2}-\d{2}", boletin)
    return m.group(0) if m else ""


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
    global FECHA_MAS_RECIENTE, FILAS
    FILAS = filas
    con_precio = [r["fecha"] for r in filas if r["precio_bs"] != ""]
    FECHA_MAS_RECIENTE = max(con_precio) if con_precio else None
    return len(filas)


FECHA_MAS_RECIENTE: str | None = None
FILAS: list[dict] = []
LISTADO_VISTO: list[tuple[str, str]] = []   # boletines vistos en el listado del OAP en esta corrida
PCT_VACIO_MAX = 15.0        # % de precio_bs vacío en la última fecha a partir del cual la corrida es "parcial"


def exportar_excel(filas: list[dict]) -> None:
    try:
        import pandas as pd
    except ImportError:
        log.info("  (pandas no instalado: se omite el Excel)")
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
def procesar(boletin: str, ruta_pdf: Path, reg: dict, url: str = "") -> tuple[list[dict], list[str]]:
    registros, avisos = parsear_pdf(ruta_pdf)
    guardar_raw(boletin, registros)
    for a in avisos[:5]:
        log.info(f"    aviso {boletin}: {a}")
    reg[boletin] = {"boletin": boletin, "url": url or reg.get(boletin, {}).get("url", ""),
                    "estado": "ok" if registros else "sin_datos",
                    "registros": len(registros),
                    "fecha_proceso": datetime.now().isoformat(timespec="seconds")}
    log.info(f"  {boletin}: {len(registros)} registros")
    return registros, avisos


def dias_habiles_sin_boletin(ultima: str, hoy) -> list[str]:
    """Días hábiles (lunes a viernes) después de `ultima` y antes de `hoy` que no tienen dato.

    El día de hoy no cuenta: el OAP suele publicar el boletín del día recién en la noche o al
    día siguiente. No conoce feriados; un feriado aparece como día faltante."""
    d = datetime.strptime(ultima, "%Y-%m-%d").date() + timedelta(days=1)
    faltan = []
    while d < hoy:
        if d.weekday() < 5:
            faltan.append(d.isoformat())
        d += timedelta(days=1)
    return faltan


# --------------------------------------------------------------------------- #
# Estado de la corrida (status.json)
# --------------------------------------------------------------------------- #
def _ahora() -> str:
    return datetime.now(TZ_BO).isoformat(timespec="seconds")


def revisar_campos(registros: list[dict], filas: list[dict]) -> tuple[list[str], list[str]]:
    """Campos críticos vacíos o fallidos. Devuelve (campos, alertas).

    - fecha, ciudad, producto, unidad: se listan si vienen vacíos en algún registro leído en esta corrida.
    - precio_bs: siempre se informa el % vacío ("n.s.r.") en la fecha más reciente del CSV consolidado,
      con la mediana de los 20 días hábiles anteriores como referencia. Hay alerta si pasa de
      PCT_VACIO_MAX, si una ciudad no trae ningún precio ese día o si una ciudad no aparece."""
    faltan = [c for c in CAMPOS_CRITICOS[:-1] if any(not str(r.get(c) or "").strip() for r in registros)]
    alertas = [f"{c} vacío en registros nuevos" for c in faltan]
    if not filas:
        return faltan, alertas
    por_fecha: dict[str, list] = defaultdict(list)
    for r in filas:
        por_fecha[r["fecha"]].append(r)
    fechas = sorted(por_fecha)
    ultima = fechas[-1]

    def pct(fs):
        return 100 * sum(1 for r in fs if r["precio_bs"] == "") / len(fs)

    del_dia = por_fecha[ultima]
    p = pct(del_dia)
    previos = sorted(pct(por_fecha[f]) for f in fechas[-21:-1])
    ref = f"; mediana 20 días previos {previos[len(previos) // 2]:.1f}%" if previos else ""
    vacios = sum(1 for r in del_dia if r["precio_bs"] == "")
    faltan.append(f"precio_bs: {p:.1f}% vacío el {ultima} ({vacios} de {len(del_dia)}{ref})")
    if p > PCT_VACIO_MAX:
        alertas.append(f"precio_bs {p:.1f}% vacío el {ultima} (límite {PCT_VACIO_MAX:.0f}%)")
    por_ciudad: dict[str, list] = defaultdict(list)
    for r in del_dia:
        por_ciudad[r["ciudad"]].append(r["precio_bs"])
    for c in CIUDADES:
        if c not in por_ciudad:
            faltan.append(f"ciudad: {c} ausente el {ultima}")
            alertas.append(f"{c} ausente el {ultima}")
        elif all(v == "" for v in por_ciudad[c]):
            faltan.append(f"precio_bs: {c} sin ningún precio el {ultima}")
            alertas.append(f"{c} sin ningún precio el {ultima}")
    return faltan, alertas


def escribir_status(estado: dict) -> None:
    STATUS.write_text(json.dumps(estado, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


# --------------------------------------------------------------------------- #
# Sincronización local (tarea de Windows): trae lo que corrió GitHub Actions
# --------------------------------------------------------------------------- #
SYNC_LOG = LOG_DIR / "sincronizar.log"
SYNC_ESTADO = LOG_DIR / "ultima_sincronizacion.json"   # logs/ no se sube a git
HORA_BOT = (19, 40)          # cron de GitHub Actions: lunes a viernes 19:40 (hora de Bolivia)
GRACIA_BOT_H = 12            # GitHub suele atrasar las corridas programadas varias horas


def _git() -> str:
    for c in (shutil.which("git"), r"C:\Program Files\Git\cmd\git.exe", r"C:\Program Files\Git\bin\git.exe"):
        if c and Path(c).exists():
            return c
    raise FileNotFoundError("no se encontró git.exe")


def ultima_corrida_esperada(ahora: datetime) -> datetime:
    """Última corrida programada del bot (L–V 19:40) que ya debería haber terminado, con la gracia incluida."""
    t = ahora - timedelta(hours=GRACIA_BOT_H)
    c = t.replace(hour=HORA_BOT[0], minute=HORA_BOT[1], second=0, microsecond=0)
    if c > t:
        c -= timedelta(days=1)
    while c.weekday() >= 5:
        c -= timedelta(days=1)
    return c


def sincronizar() -> int:
    """git pull --ff-only y revisión del status.json que dejó el bot. No modifica status.json
    (es un archivo versionado: tocarlo rompería el próximo pull). Códigos: 0 ok, 1 falla del pull
    o status en error, 2 el bot no ha corrido cuando debía."""
    inicio = _ahora()
    resultado = {"inicio": inicio, "pull": None, "estado_bot": None, "status_fin": None,
                 "fecha_dato_mas_reciente": None, "codigo": 0, "mensaje": None}
    try:
        git = _git()
        for intento in range(3):
            p = subprocess.run([git, "pull", "--ff-only"], cwd=RAIZ, capture_output=True,
                               text=True, encoding="utf-8", errors="replace", timeout=180)
            salida = (p.stdout + p.stderr).strip()
            log.info(f"git pull (intento {intento + 1}): código {p.returncode} · {salida[-300:]}")
            if p.returncode == 0:
                break
            time.sleep(10 * 2 ** intento)       # 10, 20, 40 s
        resultado["pull"] = "ok" if p.returncode == 0 else f"falló: {salida[-200:]}"
        if p.returncode != 0:
            resultado["codigo"] = 1
            resultado["mensaje"] = "git pull falló"
        st = json.loads(STATUS.read_text(encoding="utf-8"))
        resultado.update(estado_bot=st.get("estado"), status_fin=st.get("ultima_ejecucion_fin"),
                         fecha_dato_mas_reciente=st.get("fecha_dato_mas_reciente"))
        fin = datetime.fromisoformat(st["ultima_ejecucion_fin"])
        esperada = ultima_corrida_esperada(datetime.now(TZ_BO))
        if fin < esperada - timedelta(hours=1):
            resultado["codigo"] = resultado["codigo"] or 2
            resultado["mensaje"] = (resultado["mensaje"] or "") + (
                f" el bot no corre desde {st['ultima_ejecucion_fin']} (se esperaba una corrida el "
                f"{esperada:%Y-%m-%d %H:%M}); revisar la pestaña Actions del repo").strip()
        if st.get("estado") == "error":
            resultado["codigo"] = 1
            resultado["mensaje"] = (resultado["mensaje"] or "") + f" status.json del bot en error: {st.get('mensaje_error')}"
        elif st.get("estado") == "parcial":
            log.warning(f"status.json del bot en parcial: {st.get('mensaje_error')}")
    except Exception as e:
        resultado["codigo"] = 1
        resultado["mensaje"] = f"{type(e).__name__}: {e}"[:300]
        log.error("Falla de la sincronización:\n%s", traceback.format_exc())
    resultado["fin"] = _ahora()
    SYNC_ESTADO.write_text(json.dumps(resultado, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    nivel = logging.INFO if resultado["codigo"] == 0 else logging.ERROR
    log.log(nivel, f"sincronización: código {resultado['codigo']} · bot {resultado['estado_bot']} · "
                   f"dato más reciente {resultado['fecha_dato_mas_reciente']}"
                   + (f" · {resultado['mensaje']}" if resultado["mensaje"] else ""))
    return resultado["codigo"]


# --------------------------------------------------------------------------- #
# Registro central de scrapers (scrapers_registry.json)
# --------------------------------------------------------------------------- #
ENTRADA_REGISTRO = {
    "id": "oap-precios",
    "nombre": "OAP – Precios mayoristas diarios de productos agropecuarios",
    "fuente": LISTADO,
    # El scraper corre en GitHub Actions; la tarea de Windows solo trae los datos con git pull
    "tarea_windows": "\\Scraping\\OAP sincronizar",
    "horario_programado": "02:15 todos los días (America/La_Paz): oap_precios.py --sincronizar (git pull y "
                          "revisión de status.json). El scraper corre en GitHub Actions L–V 19:40",
    "ejecucion": "GitHub Actions: .github/workflows/actualizar.yml (repo juanp-oroza/oap-precios) escribe "
                 "status.json y los datos; la tarea de Windows los baja a la PC",
    "ruta_proyecto": str(RAIZ),
    "ruta_logs": str(LOG_DIR),
    "archivo_sincronizacion": str(SYNC_ESTADO),
    "archivo_status": str(STATUS),
    "archivos_salida": [str(SALIDA), str(CATALOGO), str(REGISTRO), str(EXCEL)],
    "frecuencia_esperada": "diaria, lunes a viernes a las 19:40 (hora de Bolivia); "
                           "el OAP publica un boletín por día hábil",
    "campos_criticos": CAMPOS_CRITICOS,
    "campo_fecha_dato": "fecha",
    "clave_primaria": ["fecha", "ciudad", "producto"],
    "regla_estado": "error = excepción en la corrida o CSV sin precios (código 1); parcial = boletín con "
                    "404/error/sin datos, aviso del lector, campo crítico vacío, precio_bs vacío en más del "
                    f"{PCT_VACIO_MAX:.0f}% de la última fecha, una ciudad sin ningún precio o ausente ese día, o "
                    f"dato más reciente con más de {DIAS_MAX_SIN_DATOS} días (este último, código 2); ok = lo demás. "
                    "campos_faltantes_o_nulos siempre trae el % de precio_bs vacío de la última fecha",
}


def registrar(ruta: Path = REGISTRY) -> None:
    """Agrega o actualiza SOLO la entrada de este scraper; las demás quedan intactas."""
    if ruta.exists():
        datos = json.loads(ruta.read_text(encoding="utf-8-sig"))
    else:
        datos = {"scrapers": []}
    lista = datos if isinstance(datos, list) else datos.setdefault("scrapers", [])
    if not isinstance(lista, list):
        raise ValueError(f"Formato inesperado en {ruta}: 'scrapers' no es una lista")
    for i, e in enumerate(lista):
        if isinstance(e, dict) and (e.get("id") or e.get("nombre")) == ENTRADA_REGISTRO["id"]:
            lista[i] = {**e, **ENTRADA_REGISTRO}
            break
    else:
        lista.append(ENTRADA_REGISTRO)
    tmp = ruta.with_name(ruta.name + ".tmp")
    tmp.write_text(json.dumps(datos, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tmp.replace(ruta)
    log.info(f"Entrada '{ENTRADA_REGISTRO['id']}' actualizada en {ruta}")


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--historico", action="store_true", help="recorrer todo el listado de boletines")
    ap.add_argument("--reprocesar", action="store_true", help="volver a leer los PDF de data/pdf")
    ap.add_argument("--consolidar", action="store_true", help="solo regenerar las salidas desde data/raw")
    ap.add_argument("--reintentar", action="store_true", help="volver a intentar boletines con error/404")
    ap.add_argument("--desde", metavar="AAAA-MM-DD",
                    help="volver a descargar y leer los boletines desde esa fecha (incluida)")
    ap.add_argument("--sin-excel", action="store_true")
    ap.add_argument("--sincronizar", action="store_true",
                    help="solo git pull y revisión de status.json (lo usa la tarea de Windows)")
    ap.add_argument("--registrar", action="store_true",
                    help="solo agregar/actualizar la entrada en scrapers_registry.json")
    a = ap.parse_args()
    if a.sincronizar:
        configurar_log(SYNC_LOG)
        return sincronizar()
    configurar_log()
    if a.registrar:
        registrar()
        return 0

    inicio = _ahora()
    leidos: list[dict] = []        # registros leídos de los PDF en esta corrida
    problemas: list[str] = []      # boletines con 404, error o sin datos, y avisos del lector
    error = None
    try:
        for d in (DATA, PDF_DIR, RAW_DIR):
            d.mkdir(parents=True, exist_ok=True)
        reg = leer_registro()

        if a.reprocesar:
            for ruta in sorted(PDF_DIR.glob("BOLETIN_DIARIO_*.pdf")):
                recs, avisos = procesar(ruta.stem.upper(), ruta, reg)
                leidos += recs
                problemas += [f"{ruta.stem}: {x}" for x in avisos]
            guardar_registro(reg)
        elif not a.consolidar:
            hechos = {k for k, v in reg.items() if v["estado"] == "ok"
                      or (v["estado"] == "404" and not a.reintentar)}
            if a.desde:
                rehacer = {k for k in hechos if _fecha_boletin(k) >= a.desde}
                hechos -= rehacer
                log.info(f"--desde {a.desde}: se vuelven a descargar {len(rehacer)} boletines")
            lista = listar_boletines(hechos, a.historico)
            LISTADO_VISTO[:] = lista
            pendientes = [(b, u) for b, u in lista if b not in hechos]
            log.info(f"Boletines en el listado: {len(lista)} · pendientes: {len(pendientes)}")
            for boletin, url in pendientes:
                r = _get(url)
                if r.status_code == 404:
                    reg[boletin] = {"boletin": boletin, "url": url, "estado": "404", "registros": 0,
                                    "fecha_proceso": datetime.now().isoformat(timespec="seconds")}
                    log.info(f"  {boletin}: el PDF no existe en el servidor (404)")
                    problemas.append(f"{boletin}: 404")
                    continue
                ruta = PDF_DIR / f"{boletin}.pdf"
                ruta.write_bytes(r.content)
                try:
                    recs, avisos = procesar(boletin, ruta, reg, url)
                    leidos += recs
                    problemas += [f"{boletin}: {x}" for x in avisos]
                    if not recs:
                        problemas.append(f"{boletin}: sin datos")
                except Exception as e:                       # PDF dañado o formato nuevo
                    reg[boletin] = {"boletin": boletin, "url": url, "estado": f"error: {e}"[:200],
                                    "registros": 0, "fecha_proceso": datetime.now().isoformat(timespec="seconds")}
                    log.error(f"  {boletin}: ERROR {e}")
                    problemas.append(f"{boletin}: error {e}")
                time.sleep(1.5)     # el servidor del OAP se satura con muchas descargas seguidas
            guardar_registro(reg)

        n = consolidar(excel=not a.sin_excel)
        log.info(f"precios_diarios.csv: {n} filas")
    except Exception as e:
        error = f"{type(e).__name__}: {e}"[:300]
        log.error("Falla de la corrida:\n%s", traceback.format_exc())

    global FECHA_MAS_RECIENTE
    if FECHA_MAS_RECIENTE is None and SALIDA.exists():      # la consolidación falló: usar el CSV anterior
        try:
            with SALIDA.open(encoding="utf-8") as f:
                FECHA_MAS_RECIENTE = max((r["fecha"] for r in csv.DictReader(f) if r["precio_bs"]), default=None)
        except Exception:
            pass
    try:
        campos, alertas = revisar_campos(leidos, FILAS)
    except Exception as e:                      # el status se escribe igual
        campos, alertas = [], [f"no se pudo revisar la calidad: {type(e).__name__}: {e}"]
        log.error("revisar_campos falló:\n%s", traceback.format_exc())
    problemas += alertas
    if FECHA_MAS_RECIENTE is None and error is None:
        error = "No hay ningún precio en precios_diarios.csv"
    elif FECHA_MAS_RECIENTE and error is None:
        atraso = (datetime.now(TZ_BO).date() - datetime.strptime(FECHA_MAS_RECIENTE, "%Y-%m-%d").date()).days
        if atraso > DIAS_MAX_SIN_DATOS:
            problemas.insert(0, f"el dato más reciente tiene {atraso} días (límite {DIAS_MAX_SIN_DATOS})")
        faltan_dias = dias_habiles_sin_boletin(FECHA_MAS_RECIENTE, datetime.now(TZ_BO).date())
        if faltan_dias:
            publicados = {_fecha_boletin(b) for b, _ in LISTADO_VISTO}
            no_pub = [d for d in faltan_dias if d not in publicados]
            detalle = ", ".join(faltan_dias)
            causa = ("el OAP aún no lo publica" if len(no_pub) == len(faltan_dias)
                     else "está en el listado pero no se pudo leer")
            problemas.append(f"falta el boletín de {detalle} ({causa}; puede ser feriado)")
    if error:
        estado = "error"
    elif problemas:
        estado = "parcial"
    else:
        estado = "ok"
    if error is None and problemas:
        error = "; ".join(problemas[:10]) + (f" (y {len(problemas) - 10} más)" if len(problemas) > 10 else "")
    escribir_status({
        "ultima_ejecucion_inicio": inicio,
        "ultima_ejecucion_fin": _ahora(),
        "estado": estado,
        "registros_obtenidos": len(leidos),
        "fecha_dato_mas_reciente": FECHA_MAS_RECIENTE,
        "campos_faltantes_o_nulos": campos,
        "mensaje_error": error,
    })
    nivel = logging.INFO if estado == "ok" else logging.WARNING if estado == "parcial" else logging.ERROR
    log.log(nivel, f"status.json: {estado} · {len(leidos)} registros · dato más reciente {FECHA_MAS_RECIENTE}"
                   + (f" · {error}" if error else ""))
    if estado == "error":
        return 1
    if any(p.startswith("el dato más reciente") for p in problemas):
        return 2                     # no hay datos donde debería haberlos
    return 0


if __name__ == "__main__":
    sys.exit(main())
