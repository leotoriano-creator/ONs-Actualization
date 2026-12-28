# -*- coding: utf-8 -*-
"""
Descarga colocaciones A3 - Mercado primario
Filtro: corporativas / ON privadas

Uso:
    1) Ajustar FECHA_DESDE si hace falta
    2) Ejecutar:
        python bajar_a3_on_corporativas.py

Salida:
    output/a3_on_corporativas.xlsx

Requisitos:
    pip install pandas requests openpyxl
"""

from __future__ import annotations

import io
import os
import re
import sys
import hashlib
import json
import threading
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, date, timedelta
from urllib.parse import quote

import pandas as pd
import requests


# ============================================================
# CONFIG
# ============================================================

# Fecha inicial de descarga.
# La fecha final se calcula automáticamente como hoy.
FECHA_DESDE = "2026-05-12"
# MAE rechaza (HTTP 400) rangos de más de 180 días: se pide por tramos.
MAX_DIAS_POR_CONSULTA = 179

BASE_URL = "https://api.marketdata.mae.com.ar/api/mercado/licitacionesporestado/Todos"

OUTPUT_DIR = Path("DataStorage")
OUTPUT_FILE = OUTPUT_DIR / "a3_on_corporativas.xlsx"

TIMEOUT_SECONDS = 45

# Si querés dejar afuera sólo FF pero incluir variantes ON/VCP, dejalo en True.
INCLUIR_ON_VCP = True

# Cuando se licita PRECIO, valor_Corte no trae la tasa de cupón. Se lee del "Aviso de Resultado"
# que A3 adjunta en el detalle de cada licitación (el listado trae "archivos" vacío).
DETALLE_URL = "https://api.marketdata.mae.com.ar/api/mercado/licitacion/{id}"
LEER_AVISOS_RESULTADO = os.getenv("A3_LEER_AVISOS", "true").strip().lower() not in {"0", "false", "no"}
# Sólo se buscan avisos de licitaciones liquidadas en los últimos N días (subirlo para un backfill).
AVISOS_DIAS = int(os.getenv("A3_AVISOS_DIAS", "60"))
# Liquidaciones recientes cuyo monto se controla siempre contra el Aviso de Resultado.
MONTOS_DIAS = int(os.getenv("A3_MONTOS_DIAS", "15"))
AVISOS_CACHE_FILE = OUTPUT_DIR / "avisos_resultado.json"


# ============================================================
# HELPERS
# ============================================================

def log(msg: str) -> None:
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"{ahora} | {msg}")


def normalizar_texto(x) -> str:
    if x is None:
        return ""
    return str(x).strip()


def construir_endpoint(fecha_desde: str = FECHA_DESDE, fecha_hasta: str | None = None) -> str:
    """
    Construye el endpoint de A3/MAE con fechaHasta dinámica.

    A3 interpreta fechaDesde como inclusiva y fechaHasta como exclusiva.

    Ejemplo final:
        .../Todos?oTitulo={%22estado%22:%22H%22,%22fechaDesde%22:%222026-05-12%22,%22fechaHasta%22:%222026-06-12%22}

    fecha_hasta:
        - Si viene None, usa mañana para incluir las colocaciones de hoy.
        - Formato esperado: YYYY-MM-DD.
    """
    if fecha_hasta is None:
        fecha_hasta = (date.today() + timedelta(days=1)).strftime("%Y-%m-%d")

    payload = {
        "estado": "H",
        "fechaDesde": fecha_desde,
        "fechaHasta": fecha_hasta,
    }

    # compact JSON: sin espacios, como suele esperar este tipo de endpoint.
    payload_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))

    # quote con safe='{}' para dejar las llaves visibles y encodear comillas como %22.
    payload_encoded = quote(payload_json, safe="{}")

    return f"{BASE_URL}?oTitulo={payload_encoded}"


def tramos_fechas(fecha_desde: str, fecha_hasta: str, max_dias: int = MAX_DIAS_POR_CONSULTA):
    """Parte [desde, hasta) en ventanas contiguas, sin huecos entre consultas."""
    inicio = date.fromisoformat(fecha_desde)
    fin_exclusivo = date.fromisoformat(fecha_hasta)
    tramos = []
    while inicio < fin_exclusivo:
        cierre = min(inicio + timedelta(days=max_dias), fin_exclusivo)
        tramos.append((inicio.isoformat(), cierre.isoformat()))
        inicio = cierre
    return tramos


def descargar_periodo(fecha_desde: str = FECHA_DESDE, fecha_hasta: str | None = None) -> list[dict]:
    """Baja [fecha_desde, fecha_hasta) por tramos y elimina repetidos (por id)."""
    if fecha_hasta is None:
        fecha_hasta = (date.today() + timedelta(days=1)).strftime("%Y-%m-%d")
    vistos = set()
    data = []
    for desde, hasta in tramos_fechas(fecha_desde, fecha_hasta):
        for item in descargar_json(construir_endpoint(desde, hasta)):
            clave = item.get("id") if isinstance(item, dict) and item.get("id") is not None                 else json.dumps(item, sort_keys=True, ensure_ascii=False)
            if clave in vistos:
                continue
            vistos.add(clave)
            data.append(item)
    return data


def descargar_json(endpoint_url: str) -> list[dict]:
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0 Safari/537.36"
        ),
        "Accept": "application/json, text/plain, */*",
    }

    log(f"Descargando endpoint: {endpoint_url}")
    response = requests.get(endpoint_url, headers=headers, timeout=TIMEOUT_SECONDS)
    response.raise_for_status()

    data = response.json()

    if isinstance(data, dict):
        # Por si el endpoint devuelve {"data": [...]} o similar.
        for key in ["data", "items", "result", "results"]:
            if key in data and isinstance(data[key], list):
                return data[key]

        raise ValueError(
            "El endpoint devolvió un JSON tipo dict, pero no encontré una lista "
            "en keys típicas: data/items/result/results."
        )

    if not isinstance(data, list):
        raise ValueError(f"Formato inesperado del JSON: {type(data)}")

    return data


def es_on_corporativa(item: dict) -> bool:
    """
    Filtro principal.

    En la muestra de A3 aparecen:
        - tipo = 'Pública' para Tesoro / provincias.
        - tipo = 'Privada - ON' para ON corporativas.
        - tipo = 'Privada - ON/VCP BAJO IMPACTO' para variantes ON/VCP.
        - tipo = 'Privada - FF' para fideicomisos financieros.

    Nos quedamos con privadas que sean ON y excluimos FF.
    """
    tipo = normalizar_texto(item.get("tipo")).upper()
    titulo = normalizar_texto(item.get("titulo")).upper()
    emisor = normalizar_texto(item.get("emisor")).upper()

    es_privada = "PRIVADA" in tipo

    if INCLUIR_ON_VCP:
        es_on = ("ON" in tipo) or titulo.startswith("ON ")
    else:
        es_on = tipo == "PRIVADA - ON" or titulo.startswith("ON ")

    no_es_ff = "FF" not in tipo

    # Doble seguro para sacar sector público si viniera mal clasificado.
    no_es_sector_publico = not any(palabra in emisor for palabra in [
        "MINISTERIO DE ECONOMÍA",
        "MINISTERIO DE ECONOMIA",
        "TESORO NACIONAL",
        "GOBIERNO",
        "PROVINCIA",
        "MUNICIPALIDAD",
    ])

    return es_privada and es_on and no_es_ff and no_es_sector_publico


def parse_fecha_utc_a_fecha(x):
    """
    Convierte strings tipo '2026-05-14T13:00:00Z' a fecha naive.
    Si viene '0001-01-01T00:00:00', lo deja vacío.
    """
    s = normalizar_texto(x)
    if not s or s.startswith("0001-01-01"):
        return pd.NaT

    dt = pd.to_datetime(s, errors="coerce", utc=True)

    if pd.isna(dt):
        return pd.NaT

    # En A3 las fechas vienen con Z. Para Excel conviene dejar date/datetime naive.
    return dt.tz_convert(None)


def extraer_valor_corte_numero(valor_corte: str):
    """
    Extrae el primer número relevante de valor_Corte.
    Ejemplos:
        'TASA DE CORTE: 5.25% N.A.' -> 5.25
        'MARGEN DE CORTE: 2.99%' -> 2.99
        'PRECIO DE CORTE: 0.977275' -> 0.977275
    """
    s = normalizar_texto(valor_corte)
    if not s:
        return pd.NA

    # Busca números con punto o coma decimal.
    matches = re.findall(r"[-+]?\d+(?:[.,]\d+)?", s)
    if not matches:
        return pd.NA

    try:
        return float(matches[0].replace(",", "."))
    except Exception:
        return pd.NA


def clasificar_variable_corte(valor_corte: str, variable_licitar: str):
    s = normalizar_texto(valor_corte).upper()
    v = normalizar_texto(variable_licitar).upper()

    if "MARGEN" in s or "MARGEN" in v:
        return "Margen"
    if "TASA" in s or "TASA" in v:
        return "Tasa"
    if "PRECIO" in s or "PRECIO" in v:
        return "Precio"
    if "TEM" in s or "TEM" in v:
        return "TEM"

    return v.title() if v else ""


# ============================================================
# AVISO DE RESULTADO (tasa de cupón cuando se licita precio)
# ============================================================

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
}

_PCT = r"(\d{1,3}(?:[.,]\d{1,4})?)\s*%"
# "inter.{0,2}s": pypdf a veces devuelve la tilde de "interés" como caracter de reemplazo.
# Según el colocador: "Tasa de Interés ...: 6,25%", "Tasa Aplicable ...: 4,90%" o "Tasa de Corte ...: 5%".
# Después de los dos puntos puede venir texto: "Tasa de Interés: la Tasa de Interés será de 3,25%" (Patagonia).
_ETIQUETA_TASA = re.compile(r"tasa\s+(?:de\s+inter.{0,2}s|aplicable|fija\s+aplicable|de\s+corte)([^:%.]{0,160}):\s*"
                            r"(?:[^:%\d]{0,60}?)" + _PCT, re.I | re.S)
# "la variable financiera de corte es la tasa de interés fija nominal anual, que se fijó en 6%" (John Deere).
_TASA_FIJADA = re.compile(r"(?:se\s+fij.{1,2}\s+en|ser.{1,2}\s+de)\s*" + _PCT, re.I | re.S)
_CLASE_EN_TEXTO = re.compile(r"\b(?:CLASE|SERIE)\s+([A-Z0-9]+)\b", re.I)
_TASA_FIJA_ENCABEZADO = re.compile(r"tasa\s+de\s+inter.{0,2}s\s+fija(?:\s+nominal\s+anual)?\s+(?:de|del)\s*" + _PCT,
                                   re.I | re.S)
_VARIABLE = re.compile(r"MARGEN|TAMAR|BADLAR|SPREAD|DIFERENCIAL|VARIABLE|UVA|CER", re.I)


def es_licitacion_por_precio(item: dict) -> bool:
    return "PRECIO" in normalizar_texto(item.get("variableLicitar")).upper()


def _pct_a_float(token: str):
    try:
        val = float(token.replace(",", "."))
    except ValueError:
        return None
    return val if 0 < val <= 200 else None


def clase_desde_titulo(titulo: str) -> str:
    """'ON ... VACA MUERTA OIL SUR CLASE 1 ADICIONALES' -> '1'."""
    # La última mención: "MUÑOZ CLASE V SERIE II" -> II, "CRESUD SERIE 36 CLASE LIII" -> LIII.
    m = re.findall(r"\b(?:CLASE|SERIE)\s+([A-Z0-9]+)", normalizar_texto(titulo).upper())
    return m[-1] if m else ""


def bloque_de_la_clase(texto: str, clase: str) -> str:
    """En un aviso de varias clases, la parte que corresponde a `clase`; si no hay bloques por clase, el texto completo."""
    texto = re.sub(r"\b(CLASE|SERIE)\s*N\s?[º°O]\.?\s*(?=[A-Z0-9])", r"\1 ", texto, flags=re.I)  # "Clase Nº 8"
    # Avisos con un bloque numerado por clase ("Obligaciones Negociables Clase XI 1. Monto ... 8. Tasa de Corte"):
    # se lee sólo el bloque de la clase del título.
    encabezados = list(re.finditer(r"(?:CLASE|SERIE)\s+([A-Z0-9]+)(?:\s+ADICIONALES)?\s*:?\s+(?:1|a)\s?[.)]\s", texto, re.I))
    if clase and len({m.group(1).upper() for m in encabezados}) >= 2:
        # La última aparición: la introducción también puede nombrar la clase antes de un "1." (Patagonia VI).
        propios = [i for i, m in enumerate(encabezados) if m.group(1).upper() == clase]
        if propios:
            i = propios[-1]
            texto = texto[encabezados[i].start():encabezados[i + 1].start() if i + 1 < len(encabezados) else len(texto)]
    return texto


_ETIQUETA_MONTO = re.compile(
    r"((?:VALOR\s+NOMINAL|V/N|MONTO)(?:(?!RECIBID|OFERTAD|OFRECID|HASTA|CIRCULACI|\d\s?[.)]\s)[^:;$]){0,120}?"
    r"(?:A\s+EMITIRSE|A\s+SER\s+EMITID[OA]S?|EMITID[OA]S?|EMISI[ÓO]N|ADJUDICAD[OA]S?))"
    r"\s*(?:\([^)\d]{0,60}\)\s*)?(?:SER[ÁA]\s+DE|ES\s+DE|DE)?\s*:?\s*(?:V/N\s*)?(?:U\.?\s?S\.?\s?\$|US\s?D|D[ÓO]LARES|AR\s?\$|\$)\s*"
    r"(\d{1,3}(?:[.,]\d{3})+)(?![.,]?\d)", re.I)


def monto_desde_aviso(texto: str, titulo: str = ""):
    """
    Valor nominal emitido que informa el Aviso de Resultado para la clase del título ("Valor nominal a emitirse:
    US$5.003.143"). Si el aviso trae varias clases y no puede decidir cuál es, devuelve None.
    """
    if not texto:
        return None
    clase = clase_desde_titulo(titulo)
    bloque = bloque_de_la_clase(" ".join(texto.split()), clase)
    candidatos = []
    for m in _ETIQUETA_MONTO.finditer(bloque):
        nombradas = _CLASE_EN_TEXTO.findall(m.group(1)) or _CLASE_EN_TEXTO.findall(bloque[max(0, m.start() - 1500):m.start()])[-1:]
        candidatos.append(({str(c).upper() for c in nombradas}, int(re.sub(r"\D", "", m.group(2)))))
    if clase:
        propios = {v for c, v in candidatos if clase in c}
        if len(propios) == 1:
            return propios.pop()
        if any(c for c, _ in candidatos):  # el aviso sólo informa montos de otras clases (ésta quedó desierta) o hay más de uno
            return None
    distintos = {v for _, v in candidatos}
    return distintos.pop() if len(distintos) == 1 else None


def tasa_desde_aviso(texto: str, titulo: str = ""):
    """
    Tasa de interés (en %) que informa un Aviso de Resultado de tasa fija.

    Busca líneas tipo "Tasa de Interés de las Obligaciones Negociables Clase 1 Adicionales: 6,25%".
    Si el aviso informa varias clases con tasas distintas, usa la de la clase del título; si no puede
    decidir, devuelve None. Descarta tasas variables (margen sobre TAMAR/BADLAR, etc.).
    """
    if not texto:
        return None
    clase = clase_desde_titulo(titulo)
    texto = bloque_de_la_clase(texto, clase)
    candidatos = []
    for m in _ETIQUETA_TASA.finditer(texto):
        etiqueta = " ".join(m.group(1).split())
        if _VARIABLE.search(etiqueta):
            continue
        val = _pct_a_float(m.group(2))
        if val is not None and val < 100:  # 100% es un precio de emisión, no una tasa
            if not _CLASE_EN_TEXTO.search(etiqueta):
                # Avisos de varias clases con un bloque por clase ("Clase XXVI: ... 9. Tasa Aplicable: 3,50%"):
                # la clase es la última mencionada antes de la tasa.
                previas = _CLASE_EN_TEXTO.findall(texto[max(0, m.start() - 1500):m.start()])
                if previas:
                    etiqueta = f"{etiqueta} CLASE {previas[-1]}"
            candidatos.append((etiqueta.upper(), val))

    if candidatos:
        if clase:
            de_la_clase = [v for e, v in candidatos if re.search(rf"\b(?:CLASE|SERIE)\s+{re.escape(clase)}\b", e)]
            if len(set(de_la_clase)) == 1:
                return de_la_clase[0]
        distintos = {v for _, v in candidatos}
        return distintos.pop() if len(distintos) == 1 else None

    # Respaldo: el encabezado del aviso ("a tasa de interés fija nominal anual de 6,25%") o "se fijó en 6%".
    for patron in (_TASA_FIJA_ENCABEZADO, _TASA_FIJADA):
        distintos = {v for v in (_pct_a_float(t) for t in patron.findall(texto)) if v is not None}
        if len(distintos) == 1:
            return distintos.pop()
    return None


def elegir_aviso_resultado(archivos: list[dict]):
    """De los adjuntos de la licitación, el Aviso de Resultado (antes que el resumen de A3)."""
    # A3 los sube como "MPA3-RES-...-Aviso de Resultado" o "...-Aviso de Rdos"; el "RESUMEN" es el de A3.
    def nombre(a):
        return normalizar_texto(a.get("nombre")).upper()

    def es_aviso(n):
        return "-RES-" in n or "RESULTADO" in n or re.search(r"\bRDOS?\b", n) is not None

    con_resultado = [a for a in archivos or [] if es_aviso(nombre(a))]
    if not con_resultado:
        return None
    # El rectificatorio (CGC 41) sólo corrige un punto: primero el aviso completo.
    con_resultado.sort(key=lambda a: ("-RES-" not in nombre(a), "AVISO" not in nombre(a), "RESUMEN" in nombre(a),
                                      "RECTIFICATORIO" in nombre(a)))
    return con_resultado[0]


def descargar_pdf_sharepoint(session: requests.Session, url: str) -> bytes:
    # El link anónimo de SharePoint primero deja la cookie FedAuth; recién después sirve el PDF.
    session.get(url, headers=HEADERS, timeout=TIMEOUT_SECONDS)
    sep = "&" if "?" in url else "?"
    resp = session.get(f"{url}{sep}download=1", headers=HEADERS, timeout=TIMEOUT_SECONDS)
    resp.raise_for_status()
    if not resp.content.startswith(b"%PDF"):
        raise ValueError("SharePoint no devolvió un PDF")
    return resp.content


def texto_pdf(contenido: bytes) -> str:
    from pypdf import PdfReader
    reader = PdfReader(io.BytesIO(contenido))
    return "\n".join((p.extract_text() or "") for p in reader.pages)


_OCR_LOCK = threading.Lock()
_OCR_MOTOR = None
_OCR_LEIDOS: dict = {}  # un aviso de varias clases se lee una sola vez
OCR_MAX_PAGINAS = 10


def es_pdf_escaneado(texto: str, paginas: int) -> bool:
    return len("".join(texto.split())) < 100 * max(paginas, 1)


def texto_ocr(contenido: bytes, escala: float = 2) -> str:
    """Texto de un PDF escaneado: convierte cada página en imagen y la lee con OCR."""
    global _OCR_MOTOR
    import pypdfium2
    from rapidocr import RapidOCR

    clave = (hashlib.sha256(contenido).hexdigest(), escala)
    with _OCR_LOCK:
        if clave in _OCR_LEIDOS:
            return _OCR_LEIDOS[clave]
        if _OCR_MOTOR is None:
            _OCR_MOTOR = RapidOCR(params={"Global.use_cls": False, "EngineConfig.onnxruntime.intra_op_num_threads": 4})
        pdf = pypdfium2.PdfDocument(contenido)
        try:
            renglones = []
            for n in range(min(len(pdf), OCR_MAX_PAGINAS)):
                renglones.extend(_OCR_MOTOR(pdf[n].render(scale=escala).to_numpy()).txts or ())
        finally:
            pdf.close()
        _OCR_LEIDOS[clave] = "\n".join(renglones)
        return _OCR_LEIDOS[clave]


def texto_aviso(contenido: bytes) -> tuple[str, bool]:
    """(texto del aviso, True si hubo que leerlo con OCR)."""
    import pypdf

    texto = texto_pdf(contenido)
    if not es_pdf_escaneado(texto, len(pypdf.PdfReader(io.BytesIO(contenido)).pages)):
        return texto, False
    try:
        return texto_ocr(contenido), True
    except Exception as e:
        log(f"  Aviso escaneado: no se pudo leer con OCR ({e!r})")
        return texto, False


def _leer_cache() -> dict:
    try:
        return json.loads(AVISOS_CACHE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _guardar_cache(cache: dict) -> None:
    try:
        AVISOS_CACHE_FILE.write_text(json.dumps(cache, ensure_ascii=False, indent=1), encoding="utf-8")
    except Exception as e:
        log(f"No pude guardar la caché de avisos: {e}")


def completar_tasas_desde_avisos(data: list[dict]) -> None:
    """
    Agrega 'tasa_aviso_resultado' (en %) y 'aviso_resultado_url' a las licitaciones por precio recientes.
    Nunca corta el proceso: si un aviso no se puede leer, la fila queda sin tasa y se informa en el log.
    """
    if not LEER_AVISOS_RESULTADO:
        log("A3_LEER_AVISOS=false: no se leen avisos de resultado.")
        return

    limite = date.today() - timedelta(days=AVISOS_DIAS)
    cache = _leer_cache()
    session = requests.Session()
    leidas = encontradas = 0

    for item in data:
        if not es_licitacion_por_precio(item) or item.get("id") is None:
            continue
        liq = parse_fecha_utc_a_fecha(item.get("fechaLiquidacion"))
        if pd.isna(liq) or liq.date() < limite:
            continue

        clave = str(item["id"])
        if clave in cache and cache[clave].get("tasa") is not None:
            item["tasa_aviso_resultado"] = cache[clave]["tasa"]
            item["aviso_resultado_url"] = cache[clave].get("url")
            continue

        titulo = normalizar_texto(item.get("titulo"))
        try:
            detalle = session.get(DETALLE_URL.format(id=item["id"]), headers=HEADERS, timeout=TIMEOUT_SECONDS)
            detalle.raise_for_status()
            det = detalle.json()
            det = det[0] if isinstance(det, list) and det else det
            aviso = elegir_aviso_resultado(det.get("archivos") if isinstance(det, dict) else [])
            if not aviso:
                log(f"  Aviso de resultado: todavía no está publicado | {titulo}")
                continue
            leidas += 1
            tasa = tasa_desde_aviso(texto_aviso(descargar_pdf_sharepoint(session, aviso["url"]))[0], titulo)
        except Exception as e:
            log(f"  Aviso de resultado: no se pudo leer ({e}) | {titulo}")
            continue

        cache[clave] = {"tasa": tasa, "url": aviso["url"], "archivo": aviso.get("nombre"), "titulo": titulo}
        if tasa is None:
            log(f"  Aviso de resultado: no encontré una tasa fija única | {titulo}")
            continue
        encontradas += 1
        item["tasa_aviso_resultado"] = tasa
        item["aviso_resultado_url"] = aviso["url"]
        log(f"  Aviso de resultado: tasa {tasa}% | {titulo}")

    _guardar_cache(cache)
    log(f"Avisos de resultado leídos: {leidas} | con tasa: {encontradas}")


def _leer_monto_aviso(item: dict):
    """(monto del aviso o None, bloque de la clase o "")."""
    titulo = normalizar_texto(item.get("titulo"))
    try:
        session = requests.Session()
        resp = session.get(DETALLE_URL.format(id=item["id"]), headers=HEADERS, timeout=TIMEOUT_SECONDS)
        resp.raise_for_status()
        det = resp.json()
        det = det[0] if isinstance(det, list) and det else det
        aviso = elegir_aviso_resultado(det.get("archivos") if isinstance(det, dict) else [])
        if not aviso:
            return None, ""
        contenido = descargar_pdf_sharepoint(session, aviso["url"])
        texto, con_ocr = texto_aviso(contenido)
        texto = " ".join(texto.split())
        monto = monto_desde_aviso(texto, titulo)
        if con_ocr:
            log(f"  Aviso escaneado leído con OCR: {monto if monto is None else f'{monto:,}'} | {titulo}")
            # Para contradecir a A3, una segunda lectura a otra resolución tiene que dar lo mismo.
            if monto is not None and monto != pd.to_numeric(item.get("monto_Adjudicado"), errors="coerce") \
                    and monto_desde_aviso(" ".join(texto_ocr(contenido, escala=3).split()), titulo) != monto:
                log(f"  ! Las dos lecturas del aviso escaneado no coinciden | {titulo}")
                return None, ""
        return monto, bloque_de_la_clase(texto, clase_desde_titulo(titulo))
    except Exception as e:
        log(f"  Control de montos: no se pudo leer el aviso ({e}) | {titulo}")
        return None, ""


def controlar_montos(data: list[dict], leer=_leer_monto_aviso) -> None:
    """
    A3 a veces repite el monto de una clase en otra de la misma colocación (Comafi XXVIII y XXIX, 16/12/2026).
    Compara el monto de las emisiones recientes, y de toda colocación con montos repetidos, con el Aviso de Resultado:
      - si no coinciden, vale el del aviso;
      - si el monto está repetido entre clases y el aviso no lo confirma, la fila sale con monto_dudoso=True.
    """
    if not LEER_AVISOS_RESULTADO:
        return
    hoy = date.today()
    validas = []
    for item in data:
        liq = parse_fecha_utc_a_fecha(item.get("fechaLiquidacion"))
        monto = pd.to_numeric(item.get("monto_Adjudicado"), errors="coerce")
        desierta = "DESIERTA" in normalizar_texto(item.get("valor_Corte")).upper()
        if item.get("id") is None or pd.isna(liq) or pd.isna(monto) or monto <= 0 or desierta:
            continue
        if liq.date() >= hoy - timedelta(days=AVISOS_DIAS):
            validas.append((item, liq.date(), int(monto)))

    grupos: dict = {}
    for item, liq, monto in validas:
        grupos.setdefault((normalizar_texto(item.get("emisor")).upper(), liq, monto), []).append(item["id"])
    repetidas = {i for ids in grupos.values() if len(ids) > 1 for i in ids}
    revisar = [v for v in validas if v[0]["id"] in repetidas or v[1] >= hoy - timedelta(days=MONTOS_DIAS)]

    with ThreadPoolExecutor(max_workers=4) as pool:
        leidos = list(pool.map(lambda v: leer(v[0]), revisar))
    corregidas = confirmadas = 0
    for (item, _, monto), (del_aviso, bloque) in zip(revisar, leidos):
        titulo = normalizar_texto(item.get("titulo"))
        repetida = item["id"] in repetidas
        if del_aviso == monto:
            confirmadas += 1
            item["monto_confirmado"] = True
        elif del_aviso is None:
            if repetida:
                item["monto_dudoso"] = True
                log(f"  ! Monto repetido en otra clase y sin confirmar en el aviso: {monto:,} | {titulo}")
        elif repetida or str(monto) not in re.sub(r"(?<=\d)[.,](?=\d{3})", "", bloque):
            item["monto_Adjudicado"] = del_aviso
            item["monto_confirmado"] = True
            corregidas += 1
            log(f"  ~ Monto corregido con el Aviso de Resultado: A3 {monto:,} -> {del_aviso:,} | {titulo}")
        else:
            log(f"  ! Revisar monto: A3 {monto:,}, aviso {del_aviso:,} | {titulo}")
    log(f"Control de montos contra el aviso: {len(revisar)} revisadas | {confirmadas} coinciden | {corregidas} corregidas")


def limpiar_dataframe(data_filtrada: list[dict]) -> pd.DataFrame:
    df = pd.DataFrame(data_filtrada)

    if df.empty:
        return df

    # Aseguramos columnas aunque algún día falten.
    columnas_base = [
        "id",
        "fechaInicio",
        "fechaFin",
        "fechaLiquidacion",
        "fechaVencimiento",
        "fechaVencimientoEspecie",
        "titulo",
        "emisor",
        "industria",
        "moneda",
        "monedaMonto",
        "montoaLicitar",
        "monto_Adjudicado",
        "ampliableHasta",
        "variableLicitar",
        "valor_Corte",
        "duration",
        "rueda",
        "modalidad",
        "liquidador",
        "estado",
        "tipo",
        "colocador",
        "sistema_Adjudicacion",
        "observaciones",
        "comentario",
        "fechaModificacion",
        "plazoEspecie",
        "existeArchivo",
        "tasa_aviso_resultado",
        "aviso_resultado_url",
        "monto_dudoso",
        "monto_confirmado",
    ]

    for col in columnas_base:
        if col not in df.columns:
            df[col] = pd.NA

    # Fechas.
    for col in [
        "fechaInicio",
        "fechaFin",
        "fechaLiquidacion",
        "fechaVencimiento",
        "fechaVencimientoEspecie",
        "fechaModificacion",
    ]:
        df[col] = df[col].apply(parse_fecha_utc_a_fecha)

    # Texto básico.
    for col in [
        "titulo",
        "emisor",
        "industria",
        "moneda",
        "monedaMonto",
        "ampliableHasta",
        "variableLicitar",
        "valor_Corte",
        "duration",
        "rueda",
        "modalidad",
        "liquidador",
        "estado",
        "tipo",
        "colocador",
        "sistema_Adjudicacion",
        "observaciones",
        "comentario",
        "plazoEspecie",
    ]:
        df[col] = df[col].apply(normalizar_texto)

    # Números.
    for col in ["montoaLicitar", "monto_Adjudicado", "tasa_aviso_resultado"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # Campos útiles derivados.
    df["valor_corte_tipo"] = df.apply(
        lambda r: clasificar_variable_corte(r.get("valor_Corte"), r.get("variableLicitar")),
        axis=1,
    )

    df["valor_corte_num"] = df["valor_Corte"].apply(extraer_valor_corte_numero)

    df["es_on_corporativa"] = True
    df["fecha_descarga"] = datetime.now()

    # Orden final más cómodo para análisis.
    columnas_finales = [
        "fechaInicio",
        "fechaLiquidacion",
        "fechaVencimiento",
        "titulo",
        "emisor",
        "tipo",
        "moneda",
        "montoaLicitar",
        "monto_Adjudicado",
        "variableLicitar",
        "valor_Corte",
        "valor_corte_tipo",
        "valor_corte_num",
        "duration",
        "ampliableHasta",
        "observaciones",
        "fechaModificacion",
        "id",
        "tasa_aviso_resultado",
        "aviso_resultado_url",
        "monto_dudoso",
        "monto_confirmado",
    ]

    columnas_finales = [c for c in columnas_finales if c in df.columns]

    df = df[columnas_finales].copy()

    # Orden cronológico.
    df = df.sort_values(
        by=["fechaInicio", "emisor", "titulo"],
        ascending=[True, True, True],
        na_position="last",
    ).reset_index(drop=True)

    return df


def exportar_excel(df: pd.DataFrame, output_file: Path) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="ON_Corporativas", index=False)

        ws = writer.book["ON_Corporativas"]

        # Freeze panes y autofilter.
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        # Anchos básicos.
        widths = {
            "A": 20,   # fechaInicio
            "B": 20,   # fechaLiquidacion
            "C": 20,   # fechaVencimiento
            "D": 55,   # titulo
            "E": 38,   # emisor
            "F": 22,   # tipo
            "G": 14,   # moneda
            "H": 18,   # montoaLicitar
            "I": 20,   # monto_Adjudicado
            "J": 18,   # variableLicitar
            "K": 35,   # valor_Corte
            "L": 16,   # valor_corte_tipo
            "M": 16,   # valor_corte_num
            "N": 16,   # duration
            "O": 28,   # ampliableHasta
            "P": 55,   # observaciones
            "Q": 20,   # fechaModificacion
        }

        for col, width in widths.items():
            ws.column_dimensions[col].width = width

        # Formatos numéricos/fecha simples.
        fecha_cols = ["A", "B", "C", "Q"]
        for col in fecha_cols:
            for cell in ws[col][1:]:
                cell.number_format = "dd/mm/yyyy hh:mm"

        for col in ["H", "I"]:
            for cell in ws[col][1:]:
                cell.number_format = '#,##0'

        for col in ["M"]:
            for cell in ws[col][1:]:
                cell.number_format = '0.00'

    log(f"Excel exportado: {output_file}")


def main() -> int:
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        log(f"Fecha desde: {FECHA_DESDE}")
        log(f"Fecha hasta: {date.today().strftime('%Y-%m-%d')}")

        data = descargar_periodo()

        log(f"Registros totales descargados: {len(data):,}")

        data_filtrada = [item for item in data if es_on_corporativa(item)]

        log(f"Registros filtrados como ON corporativas: {len(data_filtrada):,}")

        completar_tasas_desde_avisos(data_filtrada)
        controlar_montos(data_filtrada)

        df = limpiar_dataframe(data_filtrada)

        if df.empty:
            log("ALERTA: el filtro no dejó registros. Revisión necesaria.")
        else:
            resumen_tipo = df["tipo"].value_counts(dropna=False)
            log("Resumen por tipo filtrado:")
            for tipo, cantidad in resumen_tipo.items():
                log(f"  - {tipo}: {cantidad}")

        exportar_excel(df, OUTPUT_FILE)

        log("Proceso finalizado OK.")
        return 0

    except Exception as e:
        log(f"ERROR: {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
