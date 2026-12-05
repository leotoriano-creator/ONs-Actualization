# -*- coding: utf-8 -*-
"""
Agente de IA que revisa cada propuesta de ON antes de mandarla al monitor.

El lector (PropuestasFlujos.py) es rápido y barato, pero cada emisor escribe el aviso a su manera. El agente:
  1) corre los controles de consistencia sobre la propuesta del lector (los mismos que pide Estación de carga y
     varios más: cronograma, VR, capital 100, vencimiento contra A3, cupón, ISIN, ticker, sector, calificación);
  2) le pasa a un modelo los PDFs (Suscripción y Resultado, también escaneados), la fila de A3 y lo que leyó el
     lector, y le pide los términos correctos de ESA clase, con la cita del aviso para cada cosa que cambie;
  3) arma la ON con esos términos con el mismo código del lector (el cronograma lo calcula Python, no el modelo)
     y vuelve a correr los controles; si algo falla, le devuelve las fallas al modelo una vez más;
  4) se queda con la versión que pasa los controles y deja en las advertencias qué corrigió y de dónde lo sacó.

También resuelve las ON que el lector salteó (tasa variable, escaneadas, UVA, avisos raros). Nada se carga solo:
la propuesta sigue yendo a Estación de carga para que un admin la apruebe.

Variables:
    OPENAI_API_KEY      (sin ella el agente no corre y la propuesta va como la armó el lector)
    AGENTE_ON_MODELO    (default gpt-5.6-sol)
    AGENTE_ON_ESFUERZO  (default high)
"""

from __future__ import annotations

import base64
import json
import os
import re
import time
from datetime import date, timedelta

import requests

API_KEY = os.getenv("OPENAI_API_KEY", "").strip()
MODELO = os.getenv("AGENTE_ON_MODELO", "gpt-5.6-sol").strip()
ESFUERZO = os.getenv("AGENTE_ON_ESFUERZO", "high").strip()
URL = os.getenv("OPENAI_BASE_URL", "https://api.openai.com").rstrip("/") + "/v1/responses"
VN = 100.0
# La pone PropuestasFlujos al cargar el agente: el mismo cálculo de días que arma el cronograma.
fraccion = None

# La taxonomía del monitor (SectorCatalog): una empresa, un sector.
SECTORES = ["Petróleo y Gas", "Electricidad", "Gas", "Finanzas", "Real Estate", "Agroindustria",
            "Alimentos y Bebidas", "Consumo", "Materiales", "Construcción", "Infraestructura",
            "Telecomunicaciones", "Industria", "Tecnología", "Salud", "Entretenimiento", "Diversificado"]


def disponible() -> bool:
    return bool(API_KEY)


# ============================================================
# Controles
# ============================================================

def isin_valido(isin: str | None) -> bool:
    """ISIN de 12 caracteres con el dígito verificador correcto (Luhn sobre las letras pasadas a números)."""
    if not isin or not re.fullmatch(r"[A-Z]{2}[A-Z0-9]{9}\d", isin):
        return False
    digitos = "".join(str(int(c, 36)) for c in isin[:-1])
    total = 0
    for i, ch in enumerate(reversed(digitos)):
        n = int(ch)
        if i % 2 == 0:
            n *= 2
            if n > 9:
                n -= 9
        total += n
    return (10 - total % 10) % 10 == int(isin[-1])


def _fecha(x) -> date | None:
    if not x:
        return None
    if isinstance(x, date):
        return x
    try:
        return date.fromisoformat(str(x)[:10])
    except ValueError:
        return None


def _meses(a: date, b: date) -> int:
    return (b.year - a.year) * 12 + b.month - a.month


FRECUENCIA = {"Mensual": 1, "MENSUAL": 1, "Trimestral": 3, "TRIMESTRAL": 3, "Semestral": 6, "SEMESTRAL": 6,
              "Anual": 12}


def controles(propuesta: dict, a3: dict | None = None) -> list[str]:
    """
    Lo que está mal o falta en la propuesta, en castellano. Vacío = consistente.
    `a3` trae lo que informa A3 de la licitación (moneda, liquidación, vencimiento, monto).
    """
    a3 = a3 or {}
    r = propuesta.get("request") or {}
    tipo = r.get("tipoInstrumento") or ""
    m, t, flujos = r.get("maestro") or {}, r.get("tyc") or {}, r.get("flujos") or []
    fallas: list[str] = []

    ticker = (m.get("ticker") or "").strip().upper()
    if not ticker:
        fallas.append("Falta el ticker.")
    elif not re.fullmatch(r"[A-Z][A-Z0-9]{2,7}", ticker):
        fallas.append(f"El ticker {ticker} no tiene formato de especie de BYMA.")
    isin = (t.get("isin") or "").strip().upper()
    if not isin:
        fallas.append("Falta el ISIN.")
    elif not isin_valido(isin):
        fallas.append(f"El ISIN {isin} no es válido (largo o dígito verificador).")
    if not (t.get("emisor") or "").strip():
        fallas.append("Falta el emisor.")

    emision, vto = _fecha(t.get("fechaEmision")), _fecha(m.get("fechaVencimiento"))
    liq = _fecha(m.get("fechaLiquidacionEmision")) or _fecha(a3.get("fechaLiquidacion"))
    if emision is None:
        fallas.append("Falta la fecha de emisión.")
    if vto is None:
        fallas.append("Falta la fecha de vencimiento.")
    if liq and vto and vto <= liq:
        fallas.append(f"El vencimiento ({vto}) no es posterior a la liquidación ({liq}).")
    a3_vto = _fecha(a3.get("fechaVencimiento"))
    if a3_vto and vto and abs((vto - a3_vto).days) > 5:
        fallas.append(f"El vencimiento ({vto}) no coincide con el que informa A3 ({a3_vto}).")
    reapertura = bool(propuesta.get("esReapertura"))
    if emision and liq and not reapertura and abs((emision - liq).days) > 7:
        fallas.append(f"La fecha de emisión ({emision}) está lejos de la liquidación ({liq}) y no es una reapertura.")

    if not flujos:
        fallas.append("No hay cronograma de pagos.")
    else:
        fechas = [_fecha(f.get("fecha")) for f in flujos]
        if None in fechas:
            fallas.append("Hay un flujo sin fecha.")
        else:
            if fechas != sorted(set(fechas)):
                fallas.append("Las fechas del cronograma están repetidas o desordenadas.")
            if emision and fechas[0] <= emision:
                fallas.append("El primer pago no es posterior a la emisión.")
            if vto and fechas[-1] != vto:
                fallas.append(f"El último pago ({fechas[-1]}) no coincide con el vencimiento ({vto}).")
        capital = sum(float(f.get("capital") or 0) for f in flujos)
        if abs(capital - VN) > 0.02:
            fallas.append(f"El capital del cronograma suma {capital:.4f}, no 100.")
        vr = VN
        for i, f in enumerate(flujos, 1):
            cap, intr, fl = (float(f.get(k) or 0) for k in ("capital", "interes", "flujo"))
            if min(cap, intr, fl) < 0:
                fallas.append(f"Hay valores negativos en el pago {i}.")
                break
            if abs(float(f.get("vr") or 0) - vr) > 0.01:
                fallas.append(f"El valor residual del pago {i} no cierra con las amortizaciones anteriores.")
                break
            if abs(fl - cap - intr) > 1e-6:
                fallas.append(f"En el pago {i} el flujo no es capital + interés.")
                break
            vr -= cap
        pagos = [x for x in fechas if x] if None not in fechas else []
        frec = FRECUENCIA.get(t.get("pagoInteres") or "")
        if frec and len(pagos) >= 3:
            gaps = sorted(_meses(a, b) for a, b in zip(pagos, pagos[1:]))
            mediana = gaps[len(gaps) // 2]
            if mediana and mediana != frec:
                fallas.append(f"El pago de intereses dice {t.get('pagoInteres')} pero las fechas van cada {mediana} meses.")

    precio = m.get("precioEmision")
    if precio is not None and not (50 <= float(precio) <= 150):
        fallas.append(f"El precio de emisión ({precio}) no es razonable.")
    if not m.get("vnoActual"):
        fallas.append("Falta el monto emitido (VNO).")

    if tipo == "ON":
        fijo, desc = t.get("cuponFijoPct"), (t.get("cuponDescripcion") or "").strip()
        if (fijo is None) == (not desc):
            fallas.append("La ON necesita cupón fijo o descripción de cupón (uno de los dos).")
        if fijo is not None and not (0 <= float(fijo) <= 0.30):
            fallas.append(f"El cupón ({float(fijo) * 100:.4g}%) no es razonable para una ON en dólares.")
        if flujos and (fijo or desc) and all(float(f.get("interes") or 0) == 0 for f in flujos):
            fallas.append("Los intereses del cronograma están en cero.")
        if fijo is not None and flujos and emision:
            fallas += _control_intereses(flujos, float(fijo), t.get("baseCalculo") or "ACT/365", emision, frec or 6)
        ajuste = (t.get("tipoAjuste") or "").upper()
        esperado = {"USD": "HARD_DOLLAR", "USD LINK": "DLK"}.get((a3.get("moneda") or "").strip().upper())
        if esperado and ajuste != esperado:
            fallas.append(f"A3 la informa como {esperado} y la propuesta dice {ajuste or 'nada'}.")
        if ajuste == "DLK" and t.get("ley") == "Nueva York":
            fallas.append("Una ON dólar linked no puede ser ley Nueva York.")
        if not (t.get("sector") or "").strip():
            fallas.append("Falta el sector.")
        elif t.get("sector") not in SECTORES:
            fallas.append(f"El sector {t.get('sector')} no es de la taxonomía del monitor.")
        if not (t.get("calificacionRiesgo") or "").strip():
            fallas.append("Falta la calificación de riesgo.")
    elif tipo == "ON_TAMAR":
        spread = t.get("spreadTamar")
        if spread is None:
            fallas.append("Falta el margen sobre TAMAR.")
        elif abs(float(spread)) > 0.20:
            fallas.append(f"El margen sobre TAMAR ({float(spread) * 100:.4g}%) no es razonable.")
    return fallas


def _control_intereses(flujos: list[dict], cupon: float, base: str, emision: date, frec: int) -> list[str]:
    """Recalcula cada interés con el cupón, el VR y la base: el cronograma tiene que ser el de esa tasa."""
    if base == "ACT/ACT" and not frec:
        return []
    previa = emision
    for i, f in enumerate(flujos, 1):
        fecha = _fecha(f["fecha"])
        tasa = float(f.get("cupon") or cupon)
        esperado = float(f.get("vr") or 0) * tasa * fraccion(base, previa, fecha, frec)
        if abs(esperado - float(f.get("interes") or 0)) > max(1e-4, abs(esperado) * 0.005):
            return [f"El interés del pago {i} no corresponde a la tasa y la base de cálculo."]
        previa = fecha
    return []


# ============================================================
# Modelo
# ============================================================

INSTRUCCIONES = """Sos analista de renta fija corporativa argentina y cargás obligaciones negociables (ON) en un sistema.
Te paso los avisos oficiales de UNA licitación (Aviso de Suscripción y/o Aviso de Resultado, en PDF; pueden ser
escaneados), lo que informa A3 Mercados de esa licitación y lo que leyó un lector automático.

Tu tarea: devolver los términos y condiciones EXACTOS de la clase/serie del título de A3, leídos de los avisos.
- Un aviso puede traer varias clases: usá sólo la del título. No mezcles fechas ni tasas de otra clase.
- El Aviso de Resultado manda sobre el de Suscripción (tasa o margen de corte, vencimiento, fechas definitivas,
  ticker, ISIN). A3 es la fuente oficial de la moneda, la liquidación y el monto adjudicado.
- Fechas en formato AAAA-MM-DD. Porcentajes en puntos: 6,25% = 6.25; margen -1,50% = -1.5.
- fechasInteres: TODAS las fechas de pago de intereses, incluida la del vencimiento. Si el aviso sólo da la
  periodicidad, generalas desde el vencimiento hacia atrás hasta la emisión (o como diga el aviso).
- amortizaciones: cada fecha de pago de capital con el porcentaje del valor nominal original; tienen que sumar 100.
- tramosTasa: para tasa fija, un solo tramo desde el inicio de devengamiento; para escalonada, un tramo por cada
  cambio de tasa con la fecha desde la que rige. Para pesos con TAMAR/BADLAR + margen, dejalo vacío y usá
  referencia y margenPct.
- inicioDevengamiento: desde cuándo corren los intereses (en una reapertura, la de las originales si así lo dice).
- ticker: el código de especie de BYMA/A3 si figura en algún aviso; si no figura, null. Nunca lo inventes.
- isin: si figura en algún aviso, tal cual; si no, null.
- calificacion: la de esta clase (ej. "AA(arg)" de FIX), si figura; si no, null.
- sector: elegí el de la empresa entre los de la lista, por su actividad.
- cambios: por cada dato en el que corrijas o completes al lector, el campo, lo que tenía, lo que va y una cita
  textual corta del aviso que lo respalda.
- Si algo no figura o no se puede leer, null y explicalo en dudas. No inventes nada: cada dato sale de los avisos.
- Si además te paso controles que fallaron, corregí lo que los cause; si el aviso realmente dice eso, explicalo
  en dudas con la cita."""


def _nullable(tipo, **extra):
    return {"type": [tipo, "null"], **extra}


def _esquema() -> dict:
    fecha = {"type": ["string", "null"], "description": "AAAA-MM-DD"}
    props = {
        "legible": {"type": "boolean", "description": "si se pudieron leer los términos de la clase"},
        "clase": _nullable("string"),
        "ticker": _nullable("string"),
        "isin": _nullable("string"),
        "moneda": {"type": "string", "enum": ["USD", "ARS", "UVA"]},
        "tipoAjuste": {"type": "string", "enum": ["HARD_DOLLAR", "DLK", "PESOS", "UVA"]},
        "monedaPago": {"type": "string", "enum": ["USD", "ARS"]},
        "ley": {"type": "string", "enum": ["Nacional", "Nueva York", "Otra"]},
        "fechaEmision": fecha,
        "inicioDevengamiento": fecha,
        "vencimiento": fecha,
        "tipoTasa": {"type": "string", "enum": ["FIJA", "ESCALONADA", "VARIABLE", "CERO"]},
        "tramosTasa": {"type": "array", "items": {
            "type": "object", "additionalProperties": False, "required": ["desde", "tasaPct"],
            "properties": {"desde": {"type": "string"}, "tasaPct": {"type": "number"}}}},
        "referencia": {"type": ["string", "null"], "enum": ["TAMAR", "BADLAR", "CAUCION", "OTRA", None]},
        "margenPct": _nullable("number"),
        "base": {"type": "string", "enum": ["30/360", "ACT/365", "ACT/ACT", "ACT/360"]},
        "fechasInteres": {"type": "array", "items": {"type": "string"}},
        "amortizaciones": {"type": "array", "items": {
            "type": "object", "additionalProperties": False, "required": ["fecha", "pct"],
            "properties": {"fecha": {"type": "string"}, "pct": {"type": "number"}}}},
        "reapertura": {"type": "boolean"},
        "emisionOriginales": fecha,
        "calificacion": _nullable("string"),
        "sector": {"type": ["string", "null"], "enum": SECTORES + [None]},
        "cambios": {"type": "array", "items": {
            "type": "object", "additionalProperties": False, "required": ["campo", "antes", "despues", "cita"],
            "properties": {"campo": {"type": "string"}, "antes": {"type": "string"},
                           "despues": {"type": "string"}, "cita": {"type": "string"}}}},
        "dudas": {"type": "array", "items": {"type": "string"}},
    }
    return {"type": "object", "additionalProperties": False, "required": list(props), "properties": props}


def _llamar(entrada: list[dict]) -> tuple[dict, dict]:
    body = {
        "model": MODELO,
        "instructions": INSTRUCCIONES,
        "input": entrada,
        "store": False,
        "reasoning": {"effort": ESFUERZO},
        "text": {"format": {"type": "json_schema", "name": "terminos_on", "strict": True, "schema": _esquema()}},
    }
    for intento in range(3):
        resp = requests.post(URL, json=body, headers={"Authorization": f"Bearer {API_KEY}"}, timeout=600)
        if resp.status_code in (429, 500, 502, 503, 504) and intento < 2:
            time.sleep(10 * (intento + 1))
            continue
        if resp.status_code >= 400:
            raise RuntimeError(f"OpenAI HTTP {resp.status_code}: {resp.text[:300]}")
        data = resp.json()
        texto = "".join(c.get("text", "") for o in data.get("output", []) if o.get("type") == "message"
                        for c in o.get("content", []) if c.get("type") == "output_text")
        return json.loads(texto), data.get("usage") or {}
    raise RuntimeError("OpenAI no respondió")


def _pdf(nombre: str, contenido: bytes) -> dict:
    return {"type": "input_file", "filename": nombre,
            "file_data": "data:application/pdf;base64," + base64.b64encode(contenido).decode()}


# ============================================================
# De los términos del modelo a la propuesta
# ============================================================

def terminos_desde_ia(ia: dict) -> dict:
    """Los términos del modelo en el formato de interpretar_aviso, para armar la ON con el mismo código."""
    venc = _fecha(ia.get("vencimiento"))
    emision = _fecha(ia.get("fechaEmision"))
    originales = _fecha(ia.get("emisionOriginales"))
    inicio = _fecha(ia.get("inicioDevengamiento")) or (originales if ia.get("reapertura") else None) or emision
    fechas = sorted({f for f in (_fecha(x) for x in ia.get("fechasInteres") or []) if f})
    capital: dict[date, float] = {}
    for a in ia.get("amortizaciones") or []:
        f = _fecha(a.get("fecha"))
        if f:
            capital[f] = capital.get(f, 0.0) + float(a.get("pct") or 0)
    gaps = sorted(_meses(a, b) for a, b in zip(fechas, fechas[1:]))
    frec = (gaps[len(gaps) // 2] if gaps else 0) or (_meses(inicio, venc) if inicio and venc and len(fechas) == 1 else 6)
    tramos = [(_fecha(x["desde"]), float(x["tasaPct"])) for x in ia.get("tramosTasa") or [] if _fecha(x.get("desde"))]
    tipo_tasa = ia.get("tipoTasa")
    tasa = None
    if tipo_tasa == "CERO":
        tasa, tipo_tasa = 0.0, "FIJA"
    elif tipo_tasa == "FIJA" and tramos:
        tasa = tramos[0][1]
    moneda = {"HARD_DOLLAR": ("USD", "HARD_DOLLAR", "USD"), "DLK": ("ARS", "DLK", "ARS")}.get(ia.get("tipoAjuste"),
                                                                                             (None, None, None))
    referencia = ia.get("referencia")
    return {
        "referencia": None if referencia == "OTRA" else referencia,
        "margenResultado": ia.get("margenPct"), "margenSuscripcion": None,
        "fechaEmision": emision, "vencimiento": venc, "tasa": tasa, "tipoTasa": tipo_tasa,
        "fechasInteres": fechas, "frecuenciaMeses": frec, "base": ia.get("base") or "ACT/365", "capital": capital,
        "amortizacion": "Bullet" if venc and list(capital) == [venc] else "Amortizable",
        "moneda": moneda[0], "tipoAjuste": moneda[1], "monedaPago": moneda[2],
        "ley": "Nueva York" if ia.get("ley") == "Nueva York" else "Nacional",
        "reapertura": bool(ia.get("reapertura")), "emisionOriginales": originales, "inicioDevengamiento": inicio,
        "advertencias": [], "ticker": (ia.get("ticker") or "").strip().upper() or None,
        "isin": (ia.get("isin") or "").strip().upper() or None,
        "tramos": tramos,
    }


def flujos_escalonados(inicio: date, terminos: dict, tramos: list[tuple[date, float]]) -> list[dict]:
    """Cronograma con la tasa de cada período (la del tramo vigente al inicio del período)."""
    fechas = sorted({f for f in list(terminos["fechasInteres"]) + list(terminos["capital"]) if f and f > inicio})
    tramos = sorted(tramos)
    out, vr, previa = [], VN, inicio
    for f in fechas:
        vigente = [t for d, t in tramos if d <= previa] or [tramos[0][1]]
        tasa = vigente[-1]
        interes = vr * tasa / 100 * fraccion(terminos["base"], previa, f, terminos["frecuenciaMeses"])
        cap = min(terminos["capital"].get(f, 0.0), vr)
        out.append({"fecha": f.isoformat(), "vr": round(vr, 8), "capital": round(cap, 8),
                    "interes": round(interes, 8), "flujo": round(cap + interes, 8), "cupon": round(tasa / 100, 8)})
        vr, previa = max(vr - cap, 0.0), f
    return out


def _sin_relleno(av: list[str]) -> list[str]:
    """Saca las advertencias del lector que el agente ya resolvió (ticker, sector, calificación)."""
    return [a for a in av if not re.match(r"(Falta el ticker|Ticker \w+ tomado)", a)]


def completar(propuesta: dict, ia: dict) -> dict:
    """Ticker, ISIN, sector y calificación del modelo sobre una propuesta (sin pisar lo que ya estaba bien)."""
    r = propuesta["request"]
    m, t = r["maestro"], r["tyc"]
    if ia.get("ticker"):
        m["ticker"] = ia["ticker"].strip().upper()
    if ia.get("isin") and isin_valido(ia["isin"].strip().upper()):
        t["isin"] = ia["isin"].strip().upper()
    if r.get("tipoInstrumento") == "ON":
        if ia.get("sector"):
            t["sector"] = ia["sector"]
        if ia.get("calificacion"):
            t["calificacionRiesgo"] = ia["calificacion"].strip()
    propuesta["advertencias"] = _sin_relleno(propuesta.get("advertencias") or [])
    return propuesta


# ============================================================
# Revisión
# ============================================================

CAMPOS = [("ticker", ("maestro", "ticker")), ("ISIN", ("tyc", "isin")), ("vencimiento", ("maestro", "fechaVencimiento")),
          ("emisión", ("tyc", "fechaEmision")), ("cupón", ("tyc", "cuponFijoPct")), ("margen TAMAR", ("tyc", "spreadTamar")),
          ("base de cálculo", ("tyc", "baseCalculo")), ("pago de intereses", ("tyc", "pagoInteres")),
          ("amortización", ("tyc", "amortizacion")), ("ley", ("tyc", "ley")), ("tipo de ajuste", ("tyc", "tipoAjuste")),
          ("sector", ("tyc", "sector")), ("calificación", ("tyc", "calificacionRiesgo"))]


def diferencias(antes: dict | None, despues: dict) -> list[str]:
    if not antes:
        return []
    out = []
    a, d = antes["request"], despues["request"]
    if a.get("tipoInstrumento") != d.get("tipoInstrumento"):
        out.append(f"familia: {a.get('tipoInstrumento')} → {d.get('tipoInstrumento')}")
    for nombre, (parte, campo) in CAMPOS:
        x, y = (a.get(parte) or {}).get(campo), (d.get(parte) or {}).get(campo)
        if x != y and y is not None:
            out.append(f"{nombre}: {x if x is not None else 'vacío'} → {y}")
    fa = [(f["fecha"], round(float(f["capital"]), 4), round(float(f["interes"]), 4)) for f in a.get("flujos") or []]
    fd = [(f["fecha"], round(float(f["capital"]), 4), round(float(f["interes"]), 4)) for f in d.get("flujos") or []]
    if fa != fd:
        out.append(f"cronograma: {len(fa)} pagos → {len(fd)} pagos")
    return out


def revisar(item: dict, propuesta: dict | None, pdfs: list[tuple[str, bytes]], armar, a3: dict, log) -> dict | None:
    """
    La propuesta revisada (o resuelta, si el lector no pudo), lista para mandar. `armar(item, terminos)` arma la
    ON con el código del lector. Sin clave o sin PDFs, devuelve la del lector con sus controles a la vista.
    """
    titulo = a3.get("titulo") or ""
    fallas_lector = controles(propuesta, a3) if propuesta else ["El lector no pudo armar esta ON."]
    if not disponible() or not pdfs:
        if propuesta and fallas_lector:
            propuesta["advertencias"] = ["Sin revisión de IA" + (" (falta OPENAI_API_KEY)" if not disponible() else
                                         " (no hay avisos para leer)") + ". Controles que fallan: "
                                         + " ".join(fallas_lector)] + propuesta["advertencias"]
        return propuesta

    contexto = {
        "a3": {k: a3.get(k) for k in ("titulo", "emisor", "moneda", "fechaLiquidacion", "fechaVencimiento",
                                      "variableLicitar", "valor_Corte", "monto_Adjudicado")},
        "sectores": SECTORES,
        "lector": propuesta["request"] if propuesta else None,
        "controles_que_fallan_en_el_lector": fallas_lector,
    }
    entrada = [{"role": "user", "content": [
        {"type": "input_text", "text": json.dumps(contexto, ensure_ascii=False, default=str)}]
        + [_pdf(n, b) for n, b in pdfs]}]

    mejor, fallas_mejor, ia_final = None, None, None
    for ronda in range(2):
        try:
            ia, uso = _llamar(entrada)
        except Exception as e:  # el agente nunca frena la corrida: queda la del lector
            log(f"    agente: error ({e}) | {titulo}")
            break
        log(f"    agente: ronda {ronda + 1} entrada={uso.get('input_tokens')} salida={uso.get('output_tokens')} | {titulo}")
        if not ia.get("legible"):
            ia_final = ia
            break
        terminos = terminos_desde_ia(ia)
        nueva = armar(item, terminos)
        if nueva is None:
            ia_final = ia
            break
        if terminos["tipoTasa"] == "ESCALONADA" and terminos["tramos"] and terminos["inicioDevengamiento"]:
            nueva["request"]["flujos"] = flujos_escalonados(terminos["inicioDevengamiento"], terminos, terminos["tramos"])
            tramos_txt = ", ".join(f"{t}% desde {d:%d/%m/%Y}" for d, t in sorted(terminos["tramos"]))
            nueva["request"]["tyc"]["cuponFijoPct"] = None
            nueva["request"]["tyc"]["cuponDescripcion"] = f"Escalonada: {tramos_txt}"
            nueva["advertencias"] = [a for a in nueva["advertencias"] if "escalonada" not in a.lower()]
        completar(nueva, ia)
        fallas = controles(nueva, a3)
        if mejor is None or len(fallas) < len(fallas_mejor):
            mejor, fallas_mejor, ia_final = nueva, fallas, ia
        if not fallas:
            break
        entrada = entrada + [
            {"role": "assistant", "content": [{"type": "output_text", "text": json.dumps(ia, ensure_ascii=False)}]},
            {"role": "user", "content": [{"type": "input_text", "text":
                "Con tus términos, estos controles fallan: " + " ".join(fallas)
                + " Revisá los avisos y devolvé los términos corregidos (o explicá en dudas, con la cita, por qué "
                  "el aviso realmente dice eso)."}]},
        ]

    if propuesta and mejor is None and ia_final is None:
        return revisar_sin_ia(propuesta, fallas_lector)
    if propuesta and (mejor is None or (not fallas_lector and fallas_mejor)):
        # El lector pasa todo y la versión del modelo no (o el modelo no la pudo armar): manda el lector.
        if ia_final:
            completar(propuesta, ia_final)
        fallas = controles(propuesta, a3)
        cabeza = ("Revisada por IA: el lector pasa todos los controles." if not fallas
                  else "Revisada por IA, con controles pendientes: " + " ".join(fallas))
        propuesta["advertencias"] = [cabeza] + _dudas(ia_final) + propuesta["advertencias"]
        return propuesta
    if mejor is None:
        log(f"  [agente] no pudo armar la ON | {titulo}")
        return None

    cambios = diferencias(propuesta, mejor)
    citas = {c["campo"].lower(): c["cita"] for c in (ia_final or {}).get("cambios") or []}
    if fallas_mejor:
        cabeza = "Revisada por IA, con controles pendientes: " + " ".join(fallas_mejor)
    elif propuesta is None:
        cabeza = "Resuelta por IA (el lector no pudo leer esta ON): revisala contra el aviso."
    elif cambios:
        cabeza = "Corregida por IA: pasa todos los controles."
    else:
        cabeza = "Revisada por IA: coincide con el lector y pasa todos los controles."
    detalle = []
    for c in cambios:
        campo = c.split(":")[0].lower()
        cita = next((v for k, v in citas.items() if campo in k or k in campo), None)
        detalle.append(f"Corregido: {c}" + (f" (aviso: \"{cita[:160]}\")" if cita else ""))
    mejor["advertencias"] = [cabeza] + detalle + _dudas(ia_final) + _sin_relleno(mejor["advertencias"])
    if propuesta:
        for k in ("avisoUrl", "avisoNombre"):
            mejor[k] = propuesta.get(k) or mejor.get(k)
    return mejor


def revisar_sin_ia(propuesta: dict, fallas: list[str]) -> dict:
    if fallas:
        propuesta["advertencias"] = ["La IA no pudo revisarla. Controles que fallan: " + " ".join(fallas)] \
            + propuesta["advertencias"]
    return propuesta


def _dudas(ia: dict | None) -> list[str]:
    return [f"Duda de la IA: {d}" for d in (ia or {}).get("dudas") or []]
