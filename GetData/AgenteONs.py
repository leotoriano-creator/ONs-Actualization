# -*- coding: utf-8 -*-
"""
Controles y armado de la revisión de ON que hace Claude (ver REVISION_ON.md y GetData/RevisionClaude.py).

  - controles(): todo lo que tiene que cerrar en una propuesta (los mismos que pide Estación de carga y varios
    más: cronograma, VR, capital 100, vencimiento contra A3, intereses, ISIN, ticker, sector, calificación).
  - terminos_desde_ia(): los términos que escribe Claude (terminos.json) al formato del lector, para que el
    cronograma lo arme el mismo código (no se calcula a mano).
  - cabecera(): las advertencias de la propuesta revisada, con lo que cambió y de dónde salió.
"""

from __future__ import annotations

import re
from datetime import date

VN = 100.0
# La pone PropuestasFlujos al cargar el agente: el mismo cálculo de días que arma el cronograma.
fraccion = None

# La taxonomía del monitor (SectorCatalog): una empresa, un sector.
SECTORES = ["Petróleo y Gas", "Electricidad", "Gas", "Finanzas", "Real Estate", "Agroindustria",
            "Alimentos y Bebidas", "Consumo", "Materiales", "Construcción", "Infraestructura",
            "Telecomunicaciones", "Industria", "Tecnología", "Salud", "Entretenimiento", "Diversificado"]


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
    mae = a3.get("mae") or {}
    mae_ticker = (mae.get("especies") or "").strip().upper()
    mae_isin = (mae.get("codigoISIN") or "").strip().upper()
    if mae_ticker and ticker and ticker not in mae_ticker.split():
        fallas.append(f"El ticker {ticker} no coincide con el de la emisión en MAE ({mae_ticker}).")
    if mae_isin and isin and isin != mae_isin:
        fallas.append(f"El ISIN {isin} no coincide con el de la emisión en MAE ({mae_isin}).")
    if not (t.get("emisor") or "").strip():
        fallas.append("Falta el emisor.")
    previa = ya_cargada(ticker, isin, a3.get("cargadas") or [])
    if previa and not propuesta.get("esReapertura"):
        fallas.append(f"Esta ON ya está cargada en el monitor como {previa['ticker']} "
                      f"({previa.get('emisor') or 's/emisor'}, {previa.get('tabla')}): no se propone de nuevo.")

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
        else:
            fallas += _control_sector(t.get("sector"), a3.get("sectorMonitor"))
        if not (t.get("calificacionRiesgo") or "").strip():
            fallas.append("Falta la calificación de riesgo.")
    elif tipo == "ON_TAMAR":
        spread = t.get("spreadTamar")
        if spread is None:
            fallas.append("Falta el margen sobre TAMAR.")
        elif abs(float(spread)) > 0.20:
            fallas.append(f"El margen sobre TAMAR ({float(spread) * 100:.4g}%) no es razonable.")
    fallas += _control_corte(tipo, t, a3)
    return fallas


def _ticker_comparable(t) -> str:
    """Mayúsculas y sin la confusión 0/O del final (SOC40 cargado a mano por SOC4O)."""
    t = (t or "").strip().upper()
    return t[:-1] + "O" if t.endswith("0") else t


def ya_cargada(ticker, isin, cargadas: list[dict]) -> dict | None:
    """La ON ya cargada en el monitor con este ticker o ISIN, o None."""
    tks = {_ticker_comparable(t) for t in (ticker or "").split()}   # MAE puede traer varias especies
    isin = (isin or "").strip().upper()
    for c in cargadas:
        if _ticker_comparable(c.get("ticker")) in tks or (isin and (c.get("isin") or "").strip().upper() == isin):
            return c
    return None


def _control_sector(sector: str, monitor: dict | None) -> list[str]:
    """Un emisor tiene un solo sector: si ya tiene ON en el monitor, el de la propuesta es el mismo."""
    if not monitor or not monitor.get("sectores"):
        return []
    quien = ", ".join(monitor.get("emisores") or []) or "el emisor"
    tickers = " ".join((monitor.get("tickers") or [])[:6])
    if len(monitor["sectores"]) > 1:
        return [f"{quien} ya está en el monitor con más de un sector ({' / '.join(monitor['sectores'])}; {tickers}): "
                "hay que unificarlo."]
    if sector != monitor["sectores"][0]:
        return [f"El sector {sector} no coincide con el que el monitor ya usa para {quien} "
                f"({monitor['sectores'][0]}; {tickers}): usá ese."]
    return []


def _control_corte(tipo: str, tyc: dict, a3: dict) -> list[str]:
    """La tasa o el margen de la propuesta contra el corte que informa A3: si no coinciden, alguien tiene que mirarlo."""
    licitada = (a3.get("variableLicitar") or "").upper()
    m = re.search(r"(-?\d{1,3}(?:[.,]\d{1,4})?)\s*%", a3.get("valor_Corte") or "")
    if not m:
        return []
    corte = float(m.group(1).replace(",", "."))
    if "TASA" in licitada and tipo == "ON" and tyc.get("cuponFijoPct") is not None:
        propia, que = float(tyc["cuponFijoPct"]) * 100, "La tasa"
    elif "MARGEN" in licitada and tipo == "ON_TAMAR" and tyc.get("spreadTamar") is not None:
        propia, que = float(tyc["spreadTamar"]) * 100, "El margen"
    else:
        return []
    if abs(propia - corte) > 0.005:
        return [f"{que} de la propuesta ({propia:.4g}%) no coincide con el corte que informa A3 ({corte:.4g}%)."]
    return []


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
# De los términos del modelo a la propuesta
# ============================================================

def terminos_desde_ia(ia: dict) -> dict:
    """Los términos de la revisión (terminos.json) en el formato de interpretar_aviso, para armar la ON con el mismo código."""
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
    """Saca las advertencias del lector que la revisión ya resolvió (ticker, sector, calificación)."""
    return [a for a in av if not re.match(r"(Falta el ticker|Ticker \w+ tomado)", a)]


def completar(propuesta: dict, ia: dict) -> dict:
    """Ticker, ISIN, sector y calificación de la revisión sobre una propuesta (sin pisar lo que ya estaba bien)."""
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
            out.append(f"{nombre}: {x if x not in (None, '') else 'vacío'} → {y}")
    fa = [(f["fecha"], round(float(f["capital"]), 4), round(float(f["interes"]), 4)) for f in a.get("flujos") or []]
    fd = [(f["fecha"], round(float(f["capital"]), 4), round(float(f["interes"]), 4)) for f in d.get("flujos") or []]
    if fa != fd:
        out.append(f"cronograma: {len(fa)} pagos → {len(fd)} pagos")
    return out


def cabecera(lector: dict | None, nueva: dict, fallas: list[str], terminos: dict) -> list[str]:
    """Las advertencias de la propuesta revisada: qué hizo la revisión, qué cambió (con la cita) y las dudas."""
    cambios = diferencias(lector, nueva)
    citas = {c["campo"].lower(): c["cita"] for c in terminos.get("cambios") or []}
    if fallas:
        cabeza = "Revisada por Claude, con controles pendientes: " + " ".join(fallas)
    elif lector is None:
        cabeza = "Resuelta por Claude (el lector no pudo leer esta ON): todos los controles pasan."
    elif cambios:
        cabeza = "Corregida por Claude: todos los controles pasan."
    else:
        cabeza = "Revisada por Claude: coincide con el lector y todos los controles pasan."
    detalle = []
    for c in cambios:
        campo = c.split(":")[0].lower()
        cita = next((v for k, v in citas.items() if campo in k or k in campo), None)
        detalle.append(("Completado" if ": vacío →" in c else "Corregido") + f": {c}" + (f" (fuente: \"{cita[:200]}\")" if cita else ""))
    dudas = [f"Nota de la revisión: {d}" for d in terminos.get("dudas") or []]
    return [cabeza] + detalle + dudas
