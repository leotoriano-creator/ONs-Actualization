# -*- coding: utf-8 -*-
"""
Propuestas de flujos de ON desde el Aviso de Suscripción de A3.

Para cada ON corporativa liquidada hace poco (hard dollar, dólar linked o en pesos; las UVA no):
  1) pide el detalle de la licitación a MAE y baja el "Aviso de Suscripción";
  2) lee de ahí fecha de emisión, vencimiento, amortización, tasa, fechas de pago de intereses,
     base de cálculo, moneda y ley (si la tasa se licitó, la toma del Aviso de Resultado);
  3) arma TyC + cronograma por VN 100, como los carga Estación de carga. Las en pesos casi siempre son
     TAMAR + margen (el licitado, del resultado o de A3): van como "ON corporativa TAMAR", con fechas, VR y
     capital (los intereses los proyecta el monitor). Las de tasa fija, BADLAR o caución se avisan igual,
     marcadas, porque el monitor no tiene familia para ellas;
  4) lo manda al monitor como PROPUESTA. No se carga nada: un admin la revisa, completa el ticker
     y la aprueba (o la rechaza) desde Estación de carga. El monitor les avisa con un aviso en la esquina (Novedades, sólo admins).

Uso:
    python GetData/PropuestasFlujos.py            # en seco: imprime las propuestas
    python GetData/PropuestasFlujos.py --apply    # las manda al monitor

Variables:
    MONITOR_BASE_URL    (default https://api.alquimiaconsultora.com)
    AGENT_INGEST_TOKEN  (requerido con --apply; el mismo del agente de primario)
    PROPUESTAS_DIAS     (default 20: liquidaciones de los últimos N días; también incluye las próximas)
    PROPUESTAS_HILOS    (default 8: licitaciones que se leen en paralelo)
    PROPUESTAS_APPLY    (ya no se usa: las propuestas las revisa y manda Claude, ver REVISION_ON.md)
"""

from __future__ import annotations

import argparse
import threading
import time
from concurrent.futures import ThreadPoolExecutor
import calendar
import importlib.util
import json
import os
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import requests

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent
A3_FILE = PROJECT_ROOT / "DataStorage" / "a3_on_corporativas.xlsx"
SALIDA_FILE = PROJECT_ROOT / "DataStorage" / "propuestas_flujos.json"

BASE_URL = os.getenv("MONITOR_BASE_URL", "https://api.alquimiaconsultora.com").rstrip("/")
DIAS = int(os.getenv("PROPUESTAS_DIAS", "20"))
HILOS = max(1, int(os.getenv("PROPUESTAS_HILOS", "8")))
VN = 100.0


def _cargar_a3():
    spec = importlib.util.spec_from_file_location("get_data_from_a3", SCRIPT_DIR / "GetDataFromA3.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


a3 = _cargar_a3()
log = a3.log


def _cargar_agente():
    spec = importlib.util.spec_from_file_location("agente_ons", SCRIPT_DIR / "AgenteONs.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


agente = _cargar_agente()


# ============================================================
# TEXTO
# ============================================================

def plano(texto: str) -> str:
    """Sin tildes, minúsculas. pypdf a veces devuelve la tilde como caracter de reemplazo: se borra."""
    base = unicodedata.normalize("NFD", (texto or "").replace("�", ""))
    out = "".join(c for c in base if not unicodedata.combining(c)).lower()
    # "Clase Nº 8" (Arcor) -> "clase 8", para reconocer la clase igual que en el título.
    return re.sub(r"\b(clase|serie)\s*n\s?[º°o]\.?\s*(?=[a-z0-9])", r"\1 ", out)


def _flex(palabra: str) -> str:
    # pypdf corta palabras con espacios ("dici embre", "20 28"): se toleran entre letras.
    return r"\s?".join(re.escape(c) for c in palabra)


MESES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7, "agosto": 8,
         "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12}
_MES = "|".join(_flex(m) for m in sorted(MESES, key=len, reverse=True))
FECHA = re.compile(rf"(\d\s?\d?)\s*de\s*({_MES})\s*(?:de|del)?\s*(\d\s?\d\s?\d\s?\d)")
PCT = re.compile(r"(\d{1,3}(?:[.,]\d{1,6})?)\s*%")


FECHA_NUMERICA = re.compile(r"(?<![\d/])(\d{1,2})/(\d{1,2})/(\d{4})(?![\d/])")


def fechas_en(texto: str) -> list[date]:
    """Fechas en el orden en que aparecen: "9 de octubre de 2027" o, en los cuadros de pagos (GPAT), "09/10/2027"."""
    out = []
    for m in FECHA.finditer(texto):
        d, mes, y = m.groups()
        try:
            out.append((m.start(), date(int(re.sub(r"\s", "", y)), MESES.get(re.sub(r"\s", "", mes)),
                                        int(re.sub(r"\s", "", d)))))
        except (TypeError, ValueError):
            continue
    for m in FECHA_NUMERICA.finditer(texto):
        try:
            out.append((m.start(), date(int(m.group(3)), int(m.group(2)), int(m.group(1)))))
        except ValueError:
            continue
    return [f for _, f in sorted(out, key=lambda x: x[0])]


def numero(token: str) -> float:
    return float(token.replace(".", "").replace(",", ".")) if "," in token else float(token)


def etiqueta(texto: str, nombre: str) -> re.Match | None:
    """Busca un rótulo de los términos ("Fecha de Vencimiento:") tolerando espacios rotos."""
    # Admite "Fecha de Vencimiento de las Obligaciones Negociables Clase 10:" (avisos de resultado).
    # ... o "Fecha de Vencimiento de la Clase I:" (Gastaldi, un bloque por clase).
    # "clase 1 8:" (Grupo ST): pypdf a veces parte el número de la clase.
    clase = r"(?:" + _flex("clase") + r"|serie)\s?[a-z0-9]+(?:\s[0-9]{1,2})?"
    sufijo = (r"(?:\s*de\s?las\s?obligaciones\s?negociables(?:\s*" + clase + r")?"
              r"(?:\s*" + _flex("adicionales") + r")?|\s*de\s?la\s?" + clase + r")?")
    patron = r"\s*".join(_flex(p) for p in plano(nombre).split()) + sufijo + r"\s*:"
    return re.search(patron, texto)


# Los avisos de suscripción numeran "12) ..." y los de resultado "8. ...".
_PROXIMO_PUNTO = re.compile(r"\n\s*\d{1,2}\s?[.)]\s")
_ENCABEZADO_CLASE = re.compile(r"(?:clase|serie)\s+([a-z0-9]+)(?:\s+adicionales)?\s*:?\s+(?:1|a)\s?[.)]\s")


def bloque_clase(texto: str, titulo: str) -> str:
    """
    En avisos de varias clases con un bloque numerado por clase ("Obligaciones Negociables Clase XXVI: 1. ...
    7. Fecha de Vencimiento ..."), devuelve el bloque de la clase del título. Si no hay bloques, el texto entero.
    """
    clase = a3.clase_desde_titulo(titulo).lower()
    encabezados = list(_ENCABEZADO_CLASE.finditer(texto))
    if not clase or len({m.group(1) for m in encabezados}) < 2:
        return texto
    propios = [i for i, m in enumerate(encabezados) if m.group(1) == clase]
    if not propios:
        return texto
    # La última aparición: la introducción también puede nombrar la clase antes de un "1." (Patagonia VI).
    i = propios[-1]
    fin = encabezados[i + 1].start() if i + 1 < len(encabezados) else len(texto)
    return texto[encabezados[i].start():fin]


def seccion(texto: str, *nombres: str, largo: int = 1500) -> str:
    """Cuerpo de la sección cuyo rótulo es alguno de `nombres`, hasta el próximo punto numerado."""
    for nombre in nombres:
        m = etiqueta(texto, nombre)
        if not m:
            continue
        cuerpo = texto[m.end(): m.end() + largo]
        fin = _PROXIMO_PUNTO.search(cuerpo)
        return cuerpo[: fin.start()] if fin else cuerpo
    return ""


# ============================================================
# TÉRMINOS
# ============================================================

def base_calculo(cuerpo: str) -> str | None:
    c = re.sub(r"\s", "", cuerpo)
    if re.search(r"(real|actual)(es)?/(real|actual)|actual/actual|real/real", c):
        return "ACT/ACT"
    if ("365" in c) and re.search(r"real|actual|transcurrid", c):
        return "ACT/365"
    if "360" in c and ("30" in c or "doce" in c or "mesesde30" in c):
        return "30/360"
    if "365" in c:
        return "ACT/365"
    return None


def frecuencia_meses(texto: str) -> int | None:
    for palabra, meses in (("mensual", 1), ("bimestral", 2), ("trimestral", 3), ("cuatrimestral", 4),
                           ("semestral", 6)):
        if re.search(_flex(palabra), texto):
            return meses
    # "Anual" a secas está en toda tasa ("tasa nominal anual", "variable anual"): sólo cuenta si habla del pago.
    if re.search(r"(?:pag\w*|forma|periodicidad)\W{1,3}(?:\w+\W{1,3}){0,3}anual", texto):
        return 12
    return None


def sumar_meses(d: date, meses: int, dia: int | None = None) -> date:
    total = d.month - 1 + meses
    anio, mes = d.year + total // 12, total % 12 + 1
    return date(anio, mes, min(dia or d.day, calendar.monthrange(anio, mes)[1]))


# Los rótulos largos primero: en las PyME "Amortización:" a secas suele ser la mecánica de pago (Endanik, DQD).
NOMBRES_AMORTIZACION = ("Amortización y Fechas de Pago de Capital", "Amortización y Fecha de Pago de Capital",
                        "Amortización del Capital", "Fechas de Pago de Capital", "Fecha de Pago de Capital",
                        "Fechas de Amortización", "Amortización")


def amortizacion(cuerpo: str, vencimiento: date | None,
                 emision: date | None = None) -> tuple[dict[date, float], str, list[str]]:
    """Capital por fecha (VN 100), etiqueta Bullet/Amortizable y advertencias."""
    avisos: list[str] = []
    c = re.sub(r"\s+", " ", cuerpo)
    c = re.sub(r"\b(\d) (\d{0,2}(?:,\d+)?\s?%)", r"\1\2", c)  # pypdf: "(ii) 2 0% (veinte por ciento)"
    if (re.search(r"unico\s?pago|un\s?solo\s?pago|unica\s?cuota|en\s?su\s?totalidad|una\s?sola\s?cuota|"
                  r"1\s?\(una\)\s?cuota|integramente|forma\s?integra", c)
            or not c.strip()):
        # La sección suele seguir con otros términos y otras fechas: manda el vencimiento.
        fechas = fechas_en(c)
        fecha = vencimiento or (fechas[0] if fechas else None)
        if not c.strip():
            avisos.append("No encontré la sección de amortización: se asumió bullet al vencimiento.")
        return ({fecha: VN} if fecha else {}), "Bullet", avisos

    # Cuotas con porcentaje: "33,33% el 15 de mayo de 2028" o "el 15 de mayo de 2028, el 33,33%".
    cuotas: dict[date, float] = {}
    pcts = list(PCT.finditer(c))
    for k, m in enumerate(pcts):
        pct = numero(m.group(1))
        if not 0 < pct <= 100:
            continue
        # La fecha de la cuota está entre este porcentaje y el siguiente ("(xi) la undécima, por el 10% del
        # capital de las obligaciones negociables, en la fecha de vencimiento ..., es decir, el 8 de ...").
        hasta = pcts[k + 1].start() if k + 1 < len(pcts) else len(c)
        tramo = c[m.end(): min(hasta, m.end() + 300)]
        despues = fechas_en(tramo)
        meses = _MESES_DESDE.search(tramo)
        fecha = despues[0] if despues else None
        if fecha is None and meses and emision:
            # "por el 9% del capital ..., a los 6 (seis) meses contados desde la Fecha de Emisión"
            fecha = sumar_meses(emision, int(meses.group(1)))
        if fecha is None and re.search(r"fecha\s?de\s?vencimiento", tramo):
            fecha = vencimiento
        if fecha is None:
            antes = fechas_en(c[max(0, m.start() - 140): m.start()])
            fecha = antes[-1] if antes else None
        if fecha and fecha not in cuotas:
            cuotas[fecha] = pct
    if cuotas and abs(sum(cuotas.values()) - VN) < 0.02:
        return dict(sorted(cuotas.items())), "Amortizable", avisos

    # Cuotas iguales en las fechas listadas, o "pagaderas en los meses 15, 18, ... y 36 contados desde la emisión".
    fechas = sorted(set(fechas_en(c)))
    lista_meses = re.search(r"meses\s?((?:\d{1,3}\s?,\s?)+\d{1,3}\s?(?:,\s?)?y\s?\d{1,3})\s?,?\s?contad", c)
    if lista_meses and emision:
        fechas = sorted({sumar_meses(emision, int(x)) for x in re.findall(r"\d{1,3}", lista_meses.group(1))})
    if fechas and re.search(r"cuotas?.{0,80}igual|igual.{0,40}cuotas?", c):
        parte = round(VN / len(fechas), 8)
        cuotas = {f: parte for f in fechas}
        cuotas[fechas[-1]] = round(VN - parte * (len(fechas) - 1), 8)
        return cuotas, "Amortizable", avisos
    # Sólo una lista de fechas, sin porcentajes ("9. Fechas de Amortización: 29 de enero de 2027, ..." en Colgas):
    # cuotas iguales, que es lo habitual, con aviso.
    if len(fechas) >= 2 and not pcts and len(re.sub(r"[\s,.;y]", "", FECHA.sub("", c))) < 15:
        parte = round(VN / len(fechas), 8)
        cuotas = {f: parte for f in fechas}
        cuotas[fechas[-1]] = round(VN - parte * (len(fechas) - 1), 8)
        avisos.append(f"El aviso lista {len(fechas)} fechas de amortización sin porcentajes: se asumieron cuotas "
                      "iguales, confirmalo con el prospecto.")
        return cuotas, "Amortizable", avisos

    avisos.append("No pude interpretar la amortización: cargá el capital a mano.")
    return {}, "Amortizable", avisos


def tasa_fija(cuerpo: str) -> tuple[float | None, str]:
    """(tasa en %, tipo): tipo FIJA, LICITAR, VARIABLE o ESCALONADA."""
    c = re.sub(r"\s+", " ", cuerpo)
    if re.search(r"tamar|badlar|margen|spread|diferencial|variable|\buva\b|\bcer\b", c):
        return None, "VARIABLE"
    valores = sorted({numero(v) for v in PCT.findall(c) if 0 < numero(v) <= 100})
    if len(valores) == 1:
        return valores[0], "FIJA"
    if len(valores) > 1:
        return None, "ESCALONADA"
    if re.search(r"licita|determinad|determinara|aviso de resultados", c):
        return None, "LICITAR"
    return None, "DESCONOCIDA"


def moneda_y_ajuste(texto: str, titulo: str = "") -> tuple[str | None, str | None, str | None]:
    """(moneda de emisión, tipo de ajuste, moneda de pago) en el formato de Estación de carga, o Nones si es en pesos."""
    # Sólo el encabezado define si es dólar linked: el cuerpo de los hard dollar también habla de pagar en
    # pesos "al tipo de cambio aplicable" si la empresa no accede a dólares, y eso no las hace linked.
    cabeza = re.sub(r"\s+", " ", texto[:6000])
    mon = re.sub(r"\s+", " ", seccion(texto, "Moneda de Denominación, Suscripción, Integración y Pago",
                                      "Moneda de Denominación", "Moneda de Pago", "Moneda", largo=600))
    junto = f"{cabeza} {mon}"
    # Se mira sólo cerca de "denominadas": VMOS habla de la "tarifa dólar linked" de sus contratos en el
    # encabezado y es hard dollar.
    patron = r"(?<!tarifa )dolar\s?linked|(?:integrad|pagader)[ao]s?\s?(?:y\s?pagader[ao]s?\s?)?en\s?pesos"
    # Cada ventana va de "denominadas" hasta el fin de esa oración (máx. 300 caracteres).
    inicios = [m.start() for m in re.finditer(r"denominad", cabeza)]
    # En avisos de varias clases (Crown Point X hard dollar / XI linked) se miran las de la clase del título.
    clase = a3.clase_desde_titulo(titulo).lower()
    if clase:
        propias = [i for i in inicios
                   # sin otra "clase"/"serie" en el medio: en "Serie I ... Clase II denominadas" manda la II
                   if re.search(rf"(?:clase|serie)\s+{re.escape(clase)}\b(?:(?!clase|serie)[^.]){{0,80}}$",
                                cabeza[max(0, i - 100):i])]
        inicios = propias or inicios
    ventanas = [re.split(r"\.\s", cabeza[i:i + 300], maxsplit=1)[0] for i in inicios]
    if any(re.search(r"\buva\b|\bcer\b|unidades\s?de\s?valor\s?adquisitivo", v) for v in ventanas[:3]):
        return None, None, None  # ajustable por UVA/CER (BST XXX): no es de esta familia
    linked = any(re.search(patron, v) for v in ventanas)
    dolar = r"d[o]lar|u\$s|us\$|usd"
    if ventanas and not any(re.search(dolar, v) for v in ventanas[:3]):
        # "denominadas, a ser suscriptas, integradas y pagaderas en pesos" (Mercado Pago 7/8): es en pesos,
        # aunque el aviso mencione US$ en otro lado (monto del programa, por ejemplo).
        if any(re.search(r"en\s?pesos", v) for v in ventanas[:3]):
            return None, None, None
    if re.search(r"denominad[ao]s?\s?en\s?d[o]lares|dolares\s?estadounidenses|u\$s|us\$", junto):
        if linked:
            return "ARS", "DLK", "ARS"
        return "USD", "HARD_DOLLAR", "USD"
    return None, None, None


def ley_aplicable(texto: str) -> str:
    cuerpo = seccion(texto, "Ley Aplicable", "Ley aplicable y jurisdicción", largo=600)
    return "Nueva York" if re.search(r"nueva\s?york|new\s?york", cuerpo) else "Nacional"


def emision_originales(texto: str) -> date | None:
    """En reaperturas: 'clase 1 originalmente ofrecidas ... emitidas con fecha 22 de septiembre de 2026'."""
    m = re.search(r"emitid[ao]s\s+(?:con\s+fecha|el(?:\s+dia)?|en\s+fecha)\s+" + FECHA.pattern, texto)
    if not m:
        return None
    fechas = fechas_en(m.group(0))
    return fechas[0] if fechas else None


def dias_360(a: date, b: date) -> int:
    d1, d2 = min(a.day, 30), b.day
    if d1 == 30 and d2 == 31:
        d2 = 30
    return (b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1)


def fraccion(base: str, desde: date, hasta: date, frec_meses: int) -> float:
    if base == "30/360":
        return dias_360(desde, hasta) / 360
    if base == "ACT/ACT":
        nominal = (sumar_meses(desde, frec_meses) - desde).days or 1
        return (hasta - desde).days / nominal * frec_meses / 12
    if base == "ACT/360":
        return (hasta - desde).days / 360
    return (hasta - desde).days / 365


agente.fraccion = fraccion


def armar_flujos(inicio: date, fechas_interes: list[date], capital: dict[date, float], tasa_pct: float | None,
                 base: str, frec_meses: int) -> list[dict]:
    fechas = sorted({f for f in list(fechas_interes) + list(capital) if f and f > inicio})
    flujos, vr, previa = [], VN, inicio
    for f in fechas:
        interes = 0.0 if tasa_pct is None else vr * tasa_pct / 100 * fraccion(base, previa, f, frec_meses)
        cap = min(capital.get(f, 0.0), vr)
        flujos.append({
            "fecha": f.isoformat(),
            "vr": round(vr, 8),
            "capital": round(cap, 8),
            "interes": round(interes, 8),
            "flujo": round(cap + interes, 8),
            "cupon": round(tasa_pct / 100, 8) if tasa_pct is not None else 0,
        })
        vr = max(vr - cap, 0.0)
        previa = f
    return flujos


_MESES_DESDE = re.compile(r"(?:a\s?los|se\s?cumplan)\s?(\d{1,3})\s?(?:\([^)]{0,40}\)\s?)?meses")
TASA_MAX_USD = 30.0   # una ON en dólares no paga más que esto: arriba es un precio o un error de lectura
TASA_MAX_ARS = 200.0
MARGEN_MAX = 20.0     # un margen sobre TAMAR de más de 20 puntos es un error de lectura

# "Margen Aplicable: -1,50%", "Margen de Corte de la Clase XX: 3,99%", "Margen Diferencial de Corte: 7,00%",
# "Margen aplicable del 4,00%". El margen puede ser negativo (PyMEs: "-0,50%").
_MARGEN = re.compile(r"margen\s?(?:diferencial\s?)?(?:aplicable|de\s?corte)(?:\s?de\s?(?:la|las|los)\s?[^:%]{1,60})?"
                     r"\s*:?\s*(?:del?\s*)?([-–−]|menos\s?|negativo\s?(?:de\s?|del\s?)?)?\s*"
                     r"\(?(\d{1,2}(?:[.,]\d{1,4})?)\)?\s*%")


def margen_desde(texto: str) -> float | None:
    """Margen sobre la tasa de referencia en puntos porcentuales (-1.5 = -1,50%), o None si no está informado."""
    for m in _MARGEN.finditer(re.sub(r"\s+", " ", texto or "")):
        valor = numero(m.group(2))
        if valor <= MARGEN_MAX:
            return -valor if m.group(1) else valor
    return None


def referencia_pesos(*textos: str) -> str | None:
    """TAMAR, BADLAR o CAUCION según la tasa de referencia que nombre el aviso (el primero que la nombre)."""
    for t in textos:
        c = re.sub(r"\s+", " ", t or "")
        # Algunos la describen sin nombrarla: "promedio de la tasa mayorista argentina para depósitos" (Bizland).
        if re.search(r"tamar|tasa\s?mayorista", c):
            return "TAMAR"
        if "badlar" in c:
            return "BADLAR"
        if re.search(r"caucion", c):
            return "CAUCION"
    return None


# Cuadro de pago de servicios (GPAT, SION): filas "fecha de capital | % amortización | fecha de intereses"; las
# filas sólo de intereses traen una fecha. "09/01/2027 09/04/2027 09/07/2027 09/10/2027 100% 09/10/2027".
_ENCABEZADO_CUADRO = re.compile(r"fechas?\s*de\s*pago\s*de\s*servicios\s*de\s*intereses")
_TOKEN_CUADRO = re.compile(r"\s*(?:(\d{1,2})[/-](\d{1,2})[/-](\d{4})|(\d{1,3}(?:[.,]\d{1,4})?)\s?%)")


def cuadro_servicios(texto: str) -> tuple[list[date], dict[date, float]] | None:
    """(fechas de pago de intereses, capital por fecha en VN 100) del cuadro, o None si no hay cuadro."""
    m = _ENCABEZADO_CUADRO.search(texto or "")
    if not m:
        return None
    pos, tokens = m.end(), []
    while (t := _TOKEN_CUADRO.match(texto, pos)) is not None:
        try:
            tokens.append(date(int(t.group(3)), int(t.group(2)), int(t.group(1))) if t.group(1)
                          else numero(t.group(4)))
        except ValueError:
            return None
        pos = t.end()
    fechas = sorted({x for x in tokens if isinstance(x, date)})
    capital: dict[date, float] = {}
    for previo, x in zip(tokens, tokens[1:]):
        if isinstance(previo, date) and isinstance(x, float):
            capital[previo] = capital.get(previo, 0.0) + x
    return (fechas, capital) if len(fechas) >= 2 else None


def _fecha_seccion(texto: str, *nombres: str) -> date | None:
    return (fechas_en(seccion(texto, *nombres, largo=400)) or [None])[0]


def interpretar_aviso(texto_crudo: str, titulo: str = "", texto_resultado: str = "",
                      liquidacion: date | None = None) -> dict:
    """
    Términos y cronograma a partir del Aviso de Suscripción. El Aviso de Resultado (si ya está) completa lo que
    en una emisión nueva todavía no se sabe al suscribir: fecha de vencimiento, fechas de pago y tasa licitada.
    """
    # En avisos de varias clases cada una tiene su bloque: se lee sólo el de la clase del título.
    texto = plano(texto_crudo)  # los términos comunes (base, ley) quedan fuera de los bloques por clase
    completo = texto
    res = bloque_clase(plano(texto_resultado), titulo)
    if texto_resultado and texto == plano(texto_resultado):
        # Suscripción escaneada o sin publicar: todo sale del resultado, y de él sólo vale el bloque de la clase
        # (Mirgor VII viene después de la VI adicionales, con otras fechas de pago).
        texto = res
    avisos: list[str] = []

    fecha_emision = (_fecha_seccion(texto, "Fecha de Emisión y Liquidación", "Fecha de Emisión")
                     or _fecha_seccion(res, "Fecha de Emisión y Liquidación", "Fecha de Emisión")
                     # Muchos avisos la dan relativa ("a los 3 días hábiles"): la de MAE es la real.
                     or liquidacion)
    # Lo propio de cada clase (vencimiento, tasa, pagos, amortización) se lee en el bloque de la clase del título
    # cuando la suscripción trae uno por clase (Arcor 7 en dólares / 8 en pesos, cada una con su plazo).
    cls = bloque_clase(texto, titulo)
    cuerpo_vto = seccion(cls, "Fecha de Vencimiento", largo=400)
    # El resultado trae la fecha definitiva; la suscripción a veces sólo "a los 36 meses".
    vencimiento = _fecha_seccion(res, "Fecha de Vencimiento") or (fechas_en(cuerpo_vto) or [None])[0]
    if vencimiento is None:
        m = re.search(r"con\s?vencimiento\s?(?:el|en)\s?" + FECHA.pattern, cls)
        vencimiento = fechas_en(m.group(0))[0] if m else None
    if vencimiento is None and fecha_emision:
        # "será a los 48 meses contados desde la Fecha de Emisión y Liquidación"
        # El rótulo puede no tener dos puntos: "7. Fecha de Vencimiento de la Clase 7 el día en que se cumplan 36
        # meses contados desde la Fecha de Emisión" (Arcor), en cualquier parte del bloque.
        cerca = [cls[v.end():v.end() + 250] for v in re.finditer(r"fecha\s?de\s?vencimiento", cls)]
        m = (_MESES_DESDE.search(cuerpo_vto)
             or next((x for x in (_MESES_DESDE.search(re.sub(r"\s+", " ", c)) for c in cerca) if x), None)
             or _MESES_DESDE.search(re.sub(r"\s+", " ", cls[:3000])))
        if m:
            vencimiento = sumar_meses(fecha_emision, int(m.group(1)))
            avisos.append(f"El vencimiento se calculó como {m.group(1)} meses desde la emisión: confirmalo con el aviso de resultado.")
    if fecha_emision is None:
        avisos.append("No encontré la fecha de emisión y liquidación.")
    if vencimiento is None:
        avisos.append("No encontré la fecha de vencimiento.")

    cuerpo_tasa = seccion(cls, "Tasa de Interés", "Tasa de Interés Fija", "Tasa Aplicable", "Intereses", largo=700)
    tasa, tipo_tasa = tasa_fija(cuerpo_tasa)
    if tipo_tasa == "DESCONOCIDA":
        m = re.search(r"tasa\s?de\s?interes\s?fija\s?nominal\s?anual\s?(?:de|del)\s*" + PCT.pattern, texto)
        if m:
            tasa, tipo_tasa = numero(m.group(1)), "FIJA"
    if tasa is not None and tasa > TASA_MAX_USD:
        tasa, tipo_tasa = None, "DESCONOCIDA"

    nombres_pagos = ("Fechas de Pago de Intereses", "Fecha de Pago de Intereses", "Fechas de Pago de Interés",
                     "Pago de Intereses", "Fechas de Pago de Servicios")
    cuerpo_pagos = seccion(cls, *nombres_pagos, largo=2000)
    fechas_interes = sorted(set(fechas_en(cuerpo_pagos)))
    if res:
        del_resultado = sorted(set(fechas_en(seccion(res, *nombres_pagos, largo=2000))))
        if len(del_resultado) > max(1, len(fechas_interes)) or (len(del_resultado) >= 2 and len(fechas_interes) <= 1):
            fechas_interes = del_resultado
            cuerpo_pagos = cuerpo_pagos or seccion(res, *nombres_pagos, largo=2000)
    # "Los intereses serán pagaderos en un único pago, por período vencido, en la Fecha de Vencimiento" (DQD).
    pagos_txt = re.sub(r"\s+", " ", cuerpo_pagos + " " + seccion(res, *nombres_pagos, largo=600))
    pago_unico = bool(len(fechas_interes) <= 1 and vencimiento and "vencimiento" in pagos_txt
                      and re.search(r"unico\s?pago|un\s?solo\s?pago", pagos_txt))
    if pago_unico:
        fechas_interes = [vencimiento]
    cuadro = cuadro_servicios(res) or cuadro_servicios(cls)
    if cuadro and len(cuadro[0]) > len(fechas_interes):
        fechas_interes = cuadro[0]
    if not cuadro and len(fechas_interes) <= 1 and re.search(r"cuadro\s?de\s?pagos?\s?de\s?servicios", res + " " + cls):
        avisos.append("Las fechas de pago están en un cuadro que en el PDF es una imagen (Sola y Brusa): cargá "
                      "las fechas de intereses y amortización a mano.")
    # La periodicidad puede estar en la sección de pagos, en la de tasa ("en forma semestral") o en el encabezado.
    # Sin dos puntos en el rótulo: "10. Fechas de Pago de Intereses de la Clase 8 Los intereses serán pagados
    # trimestralmente" (Arcor).
    cerca_pagos = " ".join(cls[v.end():v.end() + 300] for v in re.finditer(r"fechas?\s?de\s?pago\s?de\s?intereses", cls))
    frec_texto = (frecuencia_meses(cuerpo_pagos) or frecuencia_meses(cuerpo_tasa)
                  or frecuencia_meses(re.sub(r"\s+", " ", cerca_pagos))
                  or frecuencia_meses(re.sub(r"\s+", " ", cls[:3000])))
    frec = frec_texto or 0
    if len(fechas_interes) >= 2 and not frecuencia_meses(cuerpo_pagos):
        gaps = [(b.year - a.year) * 12 + b.month - a.month for a, b in zip(fechas_interes, fechas_interes[1:])]
        frec = sorted(gaps)[len(gaps) // 2] or 6
    frec = frec or 6

    # Sólo por el título: un aviso de varias clases puede hablar de las adicionales de otra (BST XXX / XXXI).
    reapertura = "ADICIONAL" in (titulo or "").upper()
    originales = emision_originales(completo) if reapertura else None  # suele estar en la introducción
    inicio = originales or fecha_emision

    # Si no vienen listadas, se generan hacia atrás desde el vencimiento con la periodicidad del aviso.
    if len(fechas_interes) <= 1 and vencimiento and inicio and frec_texto and not pago_unico:
        f, generadas = vencimiento, []
        while f > inicio:
            generadas.append(f)
            f = sumar_meses(vencimiento, -frec * len(generadas), vencimiento.day)
        fechas_interes = sorted(generadas)
        avisos.append(f"Las fechas de pago de intereses se generaron cada {frec} meses desde el vencimiento: revisalas.")
    if not fechas_interes:
        avisos.append("No encontré las fechas de pago de intereses.")

    # Cualquier rótulo "Base de/para (el) Cálculo/Cómputo ...:" (Central Dock Sud: "Base para el Cálculo de Intereses").
    m_base = re.search(r"base\s?(?:de|para)\s?(?:el\s?)?(?:calculo|computo)[^:]{0,60}:", texto)
    base = base_calculo(seccion(texto, "Base de Cálculo para el Pago de los Intereses", "Base de Cálculo",
                                "Base para el Cómputo de los Días", "Base para el cómputo de intereses",
                                "Base para el cómputo", largo=500)
                        or (re.split(r"\n\s*\d{1,2}\s?[.)]\s", texto[m_base.end():m_base.end() + 500])[0]
                            if m_base else ""))
    if base is None:
        # Sin rótulo propio: "cantidad real de días transcurridos/365" suele estar en la sección de intereses.
        m = re.search(r"(?:transcurridos|corridos|actual|real)\s?/\s?(365|360)|30\s?/\s?360|"
                      r"(?:considerando|tomando)\s*para\s*su\s*calculo\s*(?:un\s*ano\s*de\s*)?(365|360)\s*dias|"
                      r"360\s?dias\s?con\s?(?:12|doce)\s?(?:\(\w+\)\s?)?meses\s?de\s?30", texto)
        if m:
            g = re.sub(r"\s", "", m.group(0))
            base = "30/360" if ("30/360" in g or "mesesde30" in g) else f"ACT/{m.group(1) or m.group(2)}"
    if base is None:
        base = "ACT/365"
        avisos.append("No encontré la base de cálculo: se usó Actual/365.")

    # El resultado lista las fechas reales de amortización; si no se puede leer, la suscripción.
    capital, tipo_amort, av_amort = {}, "Amortizable", ["No pude interpretar la amortización: cargá el capital a mano."]
    for fuente in (res, cls):
        cuerpo = seccion(fuente, *NOMBRES_AMORTIZACION, largo=3000) if fuente else ""
        if not cuerpo.strip():
            continue
        cap, tipo, av = amortizacion(cuerpo, vencimiento, fecha_emision)
        if cap and abs(sum(cap.values()) - VN) < 0.02:
            capital, tipo_amort, av_amort = cap, tipo, av
            break
    else:
        if not seccion(res, *NOMBRES_AMORTIZACION) and not seccion(cls, *NOMBRES_AMORTIZACION):
            capital, tipo_amort, av_amort = amortizacion("", vencimiento, fecha_emision)
    if capital and vencimiento and list(capital) == [vencimiento]:
        tipo_amort = "Bullet"  # "el 100% ... en un pago en la fecha de vencimiento" (Grupo ST 18)
    if cuadro and not capital and abs(sum(cuadro[1].values()) - VN) < 0.02:
        capital, tipo_amort = cuadro[1], ("Bullet" if len(cuadro[1]) == 1 else "Amortizable")
        av_amort = []
    avisos += av_amort

    # Los avisos de resultado de algunos colocadores informan ticker e ISIN.
    # Sólo como punto numerado ("15. Ticker: AFCRO"): en el texto corrido aparecen los de las ON que se
    # entregan en canje (Muñoz V, "Código de Especie BYMA-A3 Mercados: MU32O").
    m_ticker = re.search(r"(?:^|\s)\d{1,2}\s?[.)]\s*(?:ticker|c\s?odigo\s?(?:de\s?)?(?:especie)?[^:\n]{0,25}|especie)"
                         r"\s?:\s?([a-z][a-z0-9]{3,5})\b", res)  # empieza con letra: no el código CVSA
    m_isin = re.search(r"(?:^|\s)\d{1,2}\s?[.)]\s*(?:codigo\s?)?isin\s?:\s?(ar[0-9a-z]{10})\b", res)

    moneda, ajuste, moneda_pago = moneda_y_ajuste(texto, titulo)
    # ON en pesos: tasa de referencia y margen (el del resultado es el licitado; el de la suscripción, si venía fijo).
    sus_clase = bloque_clase(texto, titulo)

    return {
        "referencia": referencia_pesos(res, sus_clase),
        "margenResultado": margen_desde(res), "margenSuscripcion": margen_desde(sus_clase),
        "fechaEmision": fecha_emision, "vencimiento": vencimiento, "tasa": tasa, "tipoTasa": tipo_tasa,
        "fechasInteres": fechas_interes, "frecuenciaMeses": frec, "base": base, "capital": capital,
        "amortizacion": tipo_amort, "moneda": moneda, "tipoAjuste": ajuste, "monedaPago": moneda_pago,
        "ley": ley_aplicable(texto), "reapertura": reapertura, "emisionOriginales": originales,
        "inicioDevengamiento": inicio, "advertencias": avisos,
        "ticker": m_ticker.group(1).upper() if m_ticker else None,
        "isin": m_isin.group(1).upper() if m_isin else None,
    }


PAGO = {1: "Mensual", 3: "Trimestral", 6: "Semestral", 12: "Anual"}
# Moneda de A3 -> (moneda de emisión, tipo de ajuste, moneda de pago) de Estación de carga.
MONEDA_A3 = {"USD": ("USD", "HARD_DOLLAR", "USD"), "USD LINK": ("ARS", "DLK", "ARS")}


def armar_propuesta(item: dict, terminos: dict, tasa_resultado: float | None) -> dict | None:
    """Arma el EstacionCargaRequest (sin ticker) y la propuesta para el monitor. None si no es una ON de esta familia."""
    av = list(terminos["advertencias"])
    titulo = a3.normalizar_texto(item.get("titulo"))
    if es_pesos_a3(item.get("moneda")):
        return armar_propuesta_pesos(item, terminos, tasa_resultado)
    if tasa_resultado is not None and tasa_resultado > TASA_MAX_USD:
        tasa_resultado = None

    # La moneda de A3 es la oficial ("USD" / "USD LINK"); si el aviso dice otra cosa, se avisa y manda A3.
    a3_moneda = MONEDA_A3.get(a3.normalizar_texto(item.get("moneda")).upper())
    if a3_moneda and terminos["moneda"] is not None and a3_moneda[1] != terminos["tipoAjuste"]:
        av.append(f"El aviso parece {terminos['tipoAjuste']} pero A3 la informa como {a3_moneda[1]}: se usó la de A3.")
    if a3_moneda:
        terminos = {**terminos, "moneda": a3_moneda[0], "tipoAjuste": a3_moneda[1], "monedaPago": a3_moneda[2]}
    if terminos["moneda"] is None:
        log(f"  [salteo] no es una ON en dólares / dólar linked | {titulo}")
        return None
    # Si se licitó tasa, la de corte de A3 es el cupón ("TASA DE CORTE: 3.50%"): respaldo del Aviso de Resultado.
    if tasa_resultado is None and "TASA" in a3.normalizar_texto(item.get("variableLicitar")).upper():
        m_corte = re.search(r"(\d{1,2}(?:[.,]\d{1,4})?)\s*%", a3.normalizar_texto(item.get("valor_Corte")))
        if m_corte and 0 < numero(m_corte.group(1).replace(".", ",")) <= TASA_MAX_USD:
            tasa_resultado = numero(m_corte.group(1).replace(".", ","))
            av.append(f"La tasa ({tasa_resultado}%) es la de corte que informa A3.")
    # "Variable" en un aviso de varias clases puede ser de otra (ICBC VIII en pesos / IX en dólares):
    # sólo se saltea si no hay ninguna tasa fija informada.
    if terminos["tipoTasa"] == "VARIABLE" and tasa_resultado is None:
        log(f"  [salteo] tasa variable | {titulo}")
        return None
    if terminos["tipoTasa"] == "VARIABLE":
        terminos = {**terminos, "tipoTasa": "FIJA", "tasa": None}

    # Manda la del resultado: es la definitiva y está separada por clase; la de la suscripción puede ser de otra.
    tasa = terminos["tasa"]
    if tasa_resultado is not None:
        if tasa is not None and abs(tasa - tasa_resultado) > 1e-9:
            av.append(f"La suscripción dice {tasa}% y el resultado {tasa_resultado}%: se usó la del resultado.")
        tasa = tasa_resultado
    if terminos["tipoTasa"] == "ESCALONADA":
        av.append("La tasa es escalonada: los intereses del cronograma quedan en cero, cargalos a mano.")
        tasa = None
    elif tasa is None:
        av.append("No encontré la tasa de interés: los intereses del cronograma quedan en cero.")

    flujos = cronograma(terminos, tasa, av)
    if terminos["tipoAjuste"] == "DLK":
        av.append("El aviso dice que se paga en pesos al tipo de cambio aplicable: se propone como Dólar Linked.")
    inicio = terminos["inicioDevengamiento"]
    liq, monto, precio_emision = datos_licitacion(item)
    vencimiento = terminos["vencimiento"]

    request = {
        "tipoInstrumento": "ON",
        "maestro": {
            "ticker": terminos.get("ticker"),
            "instrumento": "ON",
            "vnoActual": None if pd.isna(monto) else float(monto),
            "fechaVencimiento": vencimiento.isoformat() if vencimiento else None,
            "precioEmision": round(precio_emision, 6),
            "fechaLiquidacionEmision": liq.isoformat() if liq else None,
        },
        "tyc": {
            "isin": terminos.get("isin"),
            "emisor": a3.normalizar_texto(item.get("emisor")),
            "fechaEmision": (inicio or liq).isoformat() if (inicio or liq) else None,
            "monedaEmision": terminos["moneda"],
            "baseCalculo": terminos["base"],
            "amortizacion": terminos["amortizacion"],
            "pagoInteres": ("Al vencimiento" if vencimiento and terminos["fechasInteres"] == [vencimiento]
                            else PAGO.get(terminos["frecuenciaMeses"], "Semestral")),
            "ley": terminos["ley"],
            "cuponFijoPct": round(tasa / 100, 8) if tasa is not None else None,
            "cuponDescripcion": None if tasa is not None else "Ver aviso de suscripción",
            "tipoAjuste": terminos["tipoAjuste"],
            "sector": None,
            "monedaPago": terminos["monedaPago"],
            "calificacionRiesgo": None,
        },
        "flujos": flujos,
    }
    if terminos.get("ticker"):
        av.append(f"Ticker {terminos['ticker']} tomado del Aviso de Resultado: confirmalo. Completá el sector y la calificación.")
    else:
        av.append("Falta el ticker (A3 no lo informa): completalo al aprobar. El sector y la calificación también.")
    return propuesta_final(item, terminos, request, av)


def es_pesos_a3(moneda) -> bool:
    m = a3.normalizar_texto(moneda).upper()
    return m in {"$", "ARS", "PESOS"} or "PESO" in m or m.startswith("ARS")


def cronograma(terminos: dict, tasa: float | None, av: list[str]) -> list[dict]:
    """Cronograma por VN 100 desde el inicio de devengamiento, con los controles comunes a todas las familias."""
    inicio = terminos["inicioDevengamiento"]
    flujos = []
    if inicio and (terminos["fechasInteres"] or terminos["capital"]):
        flujos = armar_flujos(inicio, terminos["fechasInteres"], terminos["capital"], tasa,
                              terminos["base"], terminos["frecuenciaMeses"])
    if flujos and inicio and terminos["fechasInteres"] != [terminos["vencimiento"]]:  # pago único: es todo el plazo
        primer = (date.fromisoformat(flujos[0]["fecha"]) - inicio).days
        if primer > terminos["frecuenciaMeses"] * 30.5 * 1.5:
            av.append(f"El primer cupón es largo ({primer} días desde {inicio:%d/%m/%Y}): revisalo contra el aviso.")
    if flujos and abs(sum(f["capital"] for f in flujos) - VN) > 0.02:
        av.append("El capital del cronograma no suma 100: revisá la amortización.")
    vencimiento = terminos["vencimiento"]
    if vencimiento and flujos and flujos[-1]["fecha"] != vencimiento.isoformat():
        av.append("El último flujo no coincide con la fecha de vencimiento.")
    if terminos["reapertura"]:
        if terminos["emisionOriginales"]:
            av.append(f"Reapertura: los intereses corren desde la emisión de las originales "
                      f"({terminos['emisionOriginales']:%d/%m/%Y}). Si la ON original ya está cargada, "
                      "alcanza con actualizar su VNO en vez de dar un alta nueva.")
        else:
            av.append("Reapertura sin fecha de emisión de las originales: el primer cupón se calculó desde "
                      "la liquidación de las adicionales. Si la ON original ya está cargada, actualizá su VNO.")
    return flujos


def datos_licitacion(item: dict) -> tuple[date | None, float, float]:
    """(fecha de liquidación, monto adjudicado, precio de emisión) que informa A3."""
    precio = pd.to_numeric(item.get("valor_corte_num"), errors="coerce")
    es_precio = "PRECIO" in a3.normalizar_texto(item.get("variableLicitar")).upper()
    precio_emision = (float(precio) * 100 if float(precio) <= 2 else float(precio)) if es_precio and pd.notna(precio) else 100.0
    liq = a3.parse_fecha_utc_a_fecha(item.get("fechaLiquidacion"))
    liq = None if pd.isna(liq) else liq.date()
    monto = pd.to_numeric(item.get("monto_Adjudicado"), errors="coerce")
    return liq, monto, precio_emision


def propuesta_final(item: dict, terminos: dict, request: dict, av: list[str]) -> dict:
    liq = datos_licitacion(item)[0]
    return {
        "a3Id": int(item["id"]),
        "titulo": a3.normalizar_texto(item.get("titulo")),
        "emisor": a3.normalizar_texto(item.get("emisor")),
        "fechaLiquidacion": liq.isoformat() if liq else None,
        "avisoUrl": None,
        "avisoNombre": None,
        "esReapertura": bool(terminos["reapertura"]),
        "advertencias": av,
        "request": request,
    }


# Pago de interés y amortización con los códigos de los campos TAMAR de Estación de carga.
PAGO_TAMAR = {1: "MENSUAL", 3: "TRIMESTRAL", 6: "SEMESTRAL"}


def margen_a3(item: dict) -> float | None:
    """'MARGEN DE CORTE: -1.5%' -> -1.5 (sólo si se licitó margen)."""
    if "MARGEN" not in a3.normalizar_texto(item.get("variableLicitar")).upper():
        return None
    return margen_desde(plano(a3.normalizar_texto(item.get("valor_Corte"))))


def armar_propuesta_pesos(item: dict, terminos: dict, tasa_resultado: float | None) -> dict:
    """
    ON en pesos. Casi todas son TAMAR + margen: se proponen como "ON corporativa TAMAR" (Estación de carga guarda
    fechas, VR y capital; los intereses los proyecta el monitor con la TAMAR y el margen). Las de tasa fija, BADLAR
    o caución no tienen familia en el monitor: se avisan igual para que un admin las cargue o las descarte.
    """
    av = list(terminos["advertencias"])
    titulo = a3.normalizar_texto(item.get("titulo"))
    emisor = a3.normalizar_texto(item.get("emisor"))
    liq, monto, precio_emision = datos_licitacion(item)
    vencimiento = terminos["vencimiento"]
    inicio = terminos["inicioDevengamiento"]
    licitada = a3.normalizar_texto(item.get("variableLicitar")).upper()

    # El margen licitado: el del resultado (separado por clase), si no el corte de A3, si no el de la suscripción
    # (cuando venía fijado de antemano).
    m_res, m_a3, m_sus = terminos.get("margenResultado"), margen_a3(item), terminos.get("margenSuscripcion")
    margen = next((m for m in (m_res, m_a3, m_sus) if m is not None), None)
    if m_res is not None and m_a3 is not None and abs(m_res - m_a3) > 0.005:
        av.append(f"El resultado dice margen {m_res}% y A3 {m_a3}%: se usó el del resultado.")

    referencia = terminos.get("referencia")
    fija = None
    if referencia is None and margen is None:
        # Sin referencia ni margen: tasa fija si se licitó tasa o el aviso la trae.
        if tasa_resultado is not None and 0 < tasa_resultado <= TASA_MAX_ARS:
            fija = tasa_resultado
        elif "TASA" in licitada:
            m_corte = re.search(r"(\d{1,3}(?:[.,]\d{1,4})?)\s*%", a3.normalizar_texto(item.get("valor_Corte")))
            if m_corte and 0 < numero(m_corte.group(1).replace(".", ",")) <= TASA_MAX_ARS:
                fija = numero(m_corte.group(1).replace(".", ","))
        elif terminos["tipoTasa"] == "FIJA" and terminos["tasa"] is not None:
            fija = terminos["tasa"]

    flujos = cronograma(terminos, fija, av)
    familia = "ON_TAMAR"
    if fija is not None:
        familia = "ON_ARS_TASA_FIJA"
        av.insert(0, f"ON en pesos a tasa fija ({fija}%): el monitor todavía no tiene una familia para cargarla. "
                     "Revisala con el aviso y cargala a mano o rechazala.")
    elif referencia in {"BADLAR", "CAUCION"}:
        familia = "ON_ARS_" + referencia
        av.insert(0, f"ON en pesos a tasa {referencia.lower()} + margen: el monitor sólo tiene la familia TAMAR. "
                     "Revisala con el aviso y cargala a mano o rechazala.")
    elif referencia is None:
        av.append("El aviso no nombra la tasa de referencia (suele decir sólo \"Tasa de Referencia\"): se propone "
                  "como TAMAR, confirmalo con el prospecto.")
    if familia == "ON_TAMAR" and margen is None:
        av.append("No encontré el margen (ni en el resultado ni en A3): completalo al aprobar.")

    pago = ("AL_VENCIMIENTO" if vencimiento and terminos["fechasInteres"] == [vencimiento]
            else PAGO_TAMAR.get(terminos["frecuenciaMeses"]))
    if pago is None:
        av.append(f"La periodicidad de los intereses no es mensual, trimestral ni semestral (las fechas del aviso "
                  f"van cada {terminos['frecuenciaMeses']} meses en promedio): elegí la de la ficha a mano; el "
                  "cronograma ya tiene las fechas del aviso.")
        pago = "TRIMESTRAL"
    nombre = f"{emisor} {vencimiento.year if vencimiento else ''} Tamar " + (f"{margen:+.2f}%" if margen is not None else "")
    request = {
        "tipoInstrumento": familia,
        "maestro": {
            "ticker": terminos.get("ticker"),
            "instrumento": re.sub(r"\s+", " ", nombre).strip(),
            "vnoActual": None if pd.isna(monto) else float(monto),
            "fechaVencimiento": vencimiento.isoformat() if vencimiento else None,
            "precioEmision": round(precio_emision, 6),
            "fechaLiquidacionEmision": liq.isoformat() if liq else None,
        },
        "tyc": {
            "isin": terminos.get("isin"),
            "emisor": emisor,
            "fechaEmision": (inicio or liq).isoformat() if (inicio or liq) else None,
            "monedaEmision": "ARS",
            "baseCalculo": terminos["base"],
            "amortizacion": "BULLET" if terminos["amortizacion"] == "Bullet" else "AMORTIZABLE",
            "pagoInteres": pago,
            "ley": "Argentina",
            "spreadTamar": round(margen / 100, 8) if margen is not None else None,
            "fechaInicioTamar": None,
            "cuponFijoPct": round(fija / 100, 8) if fija is not None else None,
        },
        "flujos": flujos,
    }
    if terminos.get("ticker"):
        av.append(f"Ticker {terminos['ticker']} tomado del Aviso de Resultado: confirmalo.")
    else:
        av.append("Falta el ticker (A3 no lo informa): completalo al aprobar.")
    return propuesta_final(item, terminos, request, av)


# ============================================================
# A3 / MAE
# ============================================================

def elegir_aviso_suscripcion(archivos: list[dict]) -> dict | None:
    for a in archivos or []:
        nombre = plano(a3.normalizar_texto(a.get("nombre")))
        if re.search(r"suscripcion|suscripc", nombre):
            return a
    return None


# ON PyME (regímenes CNV de bajo y mediano impacto): se cargan en A3 para los totales emitidos, pero no se les
# proponen flujos ni ticker/ISIN, porque casi no tienen mercado y no se usan en la calculadora (pedido del 11/12/2026).
PYME_MARCAS = ("PYME", "BAJO IMPACTO", "MEDIANO IMPACTO")


def es_pyme(item: dict) -> bool:
    texto = plano(f"{a3.normalizar_texto(item.get('tipo'))} {a3.normalizar_texto(item.get('titulo'))}").upper()
    return any(m in texto for m in PYME_MARCAS)


def candidatas(df: pd.DataFrame, hoy: date | None = None) -> list[dict]:
    hoy = hoy or date.today()
    desde = hoy - timedelta(days=DIAS)
    out = []
    for item in df.to_dict("records"):
        if pd.isna(item.get("id")):
            continue
        if es_pyme(item):
            continue
        if "DESIERTA" in a3.normalizar_texto(item.get("valor_Corte")).upper():
            continue
        monto = pd.to_numeric(item.get("monto_Adjudicado"), errors="coerce")
        if pd.isna(monto) or monto <= 0:
            continue
        liq = a3.parse_fecha_utc_a_fecha(item.get("fechaLiquidacion"))
        if pd.isna(liq) or liq.date() < desde:
            continue
        # A3 informa "ARS PESOS", "USD", "USD LINK" o "UVA". Las UVA no tienen familia en el monitor, pero igual se
        # proponen (las resuelve el agente) para que un admin las vea.
        out.append(item)
    return out


def proponer(item: dict, session: requests.Session) -> dict | None:
    """La propuesta del lector (None si no pudo armarla)."""
    return leer(item, session)["propuesta"]


def leer(item: dict, session: requests.Session) -> dict:
    """Baja los avisos de la licitación y arma la propuesta del lector: {aviso, resultado, pdfs, propuesta}."""
    titulo = a3.normalizar_texto(item.get("titulo"))
    # MAE a veces contesta 500 o se cuelga: se reintenta antes de dejarla para la próxima corrida.
    for intento in range(3):
        try:
            det = session.get(a3.DETALLE_URL.format(id=int(item["id"])), headers=a3.HEADERS, timeout=a3.TIMEOUT_SECONDS)
            det.raise_for_status()
            break
        except requests.RequestException:
            if intento == 2:
                raise
            time.sleep(3 * (intento + 1))
    det = det.json()
    det = det[0] if isinstance(det, list) and det else det
    archivos = det.get("archivos") if isinstance(det, dict) else []
    aviso = elegir_aviso_suscripcion(archivos)
    resultado = a3.elegir_aviso_resultado(archivos)
    if not aviso and not resultado:
        log(f"  [salteo] sin aviso de suscripción ni de resultado | {titulo}")
        return {"aviso": None, "resultado": None, "pdfs": [], "propuesta": None}
    # Sin suscripción publicada (Colgas, Sola y Brusa) se trata como una escaneada: todo sale del resultado.
    pdf_suscripcion = a3.descargar_pdf_sharepoint(session, aviso["url"]) if aviso else None
    texto = a3.texto_pdf(pdf_suscripcion) if pdf_suscripcion else ""
    suscripcion_escaneada = len(texto.strip()) < 50

    # El Aviso de Resultado trae lo que en una emisión nueva se define en la licitación (tasa, vencimiento, fechas).
    texto_resultado, tasa_resultado, pdf_resultado = "", None, None
    if resultado:
        try:
            pdf_resultado = a3.descargar_pdf_sharepoint(session, resultado["url"])
            texto_resultado = a3.texto_pdf(pdf_resultado)
            tasa_resultado = a3.tasa_desde_aviso(texto_resultado, titulo)
        except Exception as e:
            log(f"  Aviso de resultado: no se pudo leer ({e}) | {titulo}")
    liq = a3.parse_fecha_utc_a_fecha(item.get("fechaLiquidacion"))
    # Si la suscripción es una imagen (Demagro, Rafaela), los términos salen del resultado.
    try:
        terminos = interpretar_aviso(texto_resultado if suscripcion_escaneada else texto, titulo,
                                     texto_resultado, None if pd.isna(liq) else liq.date())
        propuesta = armar_propuesta(item, terminos, tasa_resultado)
    except Exception as e:  # el lector se confundió: lo resuelve el agente
        log(f"  [lector] error ({e}) | {titulo}")
        propuesta = None
    if propuesta:
        if suscripcion_escaneada and (not resultado or len(texto_resultado.strip()) < 50):
            # Sin texto en ninguno de los dos: sólo se avisa que existe (moneda y monto de A3) para cargarla a mano.
            propuesta["request"]["flujos"] = []
            propuesta["advertencias"] = [
                "Los dos avisos (suscripción y resultado) son imágenes escaneadas: no se pudo leer nada. "
                "La moneda y el monto vienen de A3; cargá TyC y flujos a mano desde los PDFs."]
        elif not aviso:
            propuesta["advertencias"].append("MAE no tiene el Aviso de Suscripción: los términos salen del Aviso de "
                                             "Resultado; revisá todo contra el PDF.")
        elif suscripcion_escaneada:
            propuesta["advertencias"].append("El Aviso de Suscripción es una imagen escaneada (sin texto): los términos "
                                             "salen del Aviso de Resultado; revisá todo contra el PDF.")
        elif resultado and len(texto_resultado.strip()) < 50:
            propuesta["advertencias"].append("El Aviso de Resultado es una imagen escaneada (sin texto): "
                                             "la tasa, el vencimiento y las fechas hay que confirmarlos a mano.")
    if propuesta:
        propuesta["avisoUrl"] = (aviso or resultado)["url"]
        propuesta["avisoNombre"] = (aviso or resultado).get("nombre")
    pdfs = [(n, b) for n, b in (("aviso_de_suscripcion.pdf", pdf_suscripcion), ("aviso_de_resultado.pdf", pdf_resultado)) if b]
    return {"aviso": aviso, "resultado": resultado, "pdfs": pdfs, "propuesta": propuesta}


def datos_a3(item: dict) -> dict:
    """Lo que informa A3 de la licitación, para los controles y el agente."""
    liq, monto, _ = datos_licitacion(item)
    vto = a3.parse_fecha_utc_a_fecha(item.get("fechaVencimiento"))
    return {
        "titulo": a3.normalizar_texto(item.get("titulo")), "emisor": a3.normalizar_texto(item.get("emisor")),
        "moneda": a3.normalizar_texto(item.get("moneda")).upper(),
        "fechaLiquidacion": liq.isoformat() if liq else None,
        "fechaVencimiento": None if pd.isna(vto) else vto.date().isoformat(),
        "variableLicitar": a3.normalizar_texto(item.get("variableLicitar")),
        "valor_Corte": a3.normalizar_texto(item.get("valor_Corte")),
        "monto_Adjudicado": None if pd.isna(monto) else float(monto),
    }


def armar_con_terminos(item: dict, terminos: dict) -> dict | None:
    """La ON con los términos que leyó el agente, con el mismo código que el lector. Las UVA se marcan aparte."""
    if a3.normalizar_texto(item.get("moneda")).upper() == "UVA":
        p = armar_propuesta_pesos(item, {**terminos, "referencia": None, "margenResultado": None}, None)
        p["request"]["tipoInstrumento"] = "ON_ARS_UVA"
        p["advertencias"] = [a for a in p["advertencias"] if "tasa fija" not in a and "TAMAR" not in a]
        p["advertencias"].insert(0, "ON en UVA: el monitor todavía no tiene una familia para cargarla. "
                                    "Los términos y el cronograma (en UVA, VN 100) están listos para cuando la tenga.")
        return p
    # La tasa que leyó el agente en los avisos es la definitiva: no la pisa el corte de A3 (si difieren, lo marca
    # el control de corte y el agente lo explica con la cita).
    return armar_propuesta(item, terminos, terminos.get("tasa"))


def enviar(propuesta: dict, token: str) -> dict:
    resp = requests.post(f"{BASE_URL}/api/admin/sync/on-flow-proposals", json=propuesta,
                         headers={"X-Agent-Token": token}, timeout=60)
    if resp.status_code >= 400:
        raise RuntimeError(f"HTTP {resp.status_code}: {resp.text[:300]}")
    return resp.json()


def ya_propuestas(token: str) -> set[int]:
    """Las licitaciones de A3 que ya tienen propuesta en el monitor (vacío si el monitor no responde)."""
    try:
        resp = requests.get(f"{BASE_URL}/api/admin/sync/on-flow-proposals/ids",
                            headers={"X-Agent-Token": token}, timeout=30)
        resp.raise_for_status()
        return {int(x) for x in resp.json()}
    except Exception as e:
        log(f"No pude pedir al monitor las ya propuestas ({e}): se leen todas.")
        return set()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--apply", action="store_true", help="manda las propuestas al monitor")
    parser.add_argument("--id", type=int, action="append", help="sólo estas licitaciones (id de A3, ej. -1086)")
    args = parser.parse_args(argv)
    aplicar = args.apply
    if os.getenv("PROPUESTAS_APPLY", "").strip().lower() in {"1", "true", "yes", "si", "sí"}:
        log("PROPUESTAS_APPLY ya no manda nada: las propuestas las revisa y manda Claude (GetData/RevisionClaude.py).")

    try:
        if not A3_FILE.exists():
            raise FileNotFoundError(f"No encontré {A3_FILE}: corré antes GetDataFromA3.py")
        df = pd.read_excel(A3_FILE)
        if "id" not in df.columns:
            raise ValueError("El archivo A3 no tiene la columna id: actualizá GetDataFromA3.py")
        items = candidatas(df)
        if args.id:
            items = [i for i in df.to_dict("records") if pd.notna(i.get("id")) and int(i["id"]) in set(args.id)]
        log(f"Licitaciones candidatas: {len(items)}")

        token = os.getenv("AGENT_INGEST_TOKEN", "").strip()
        if aplicar and not token:
            raise RuntimeError("Falta AGENT_INGEST_TOKEN para mandar las propuestas.")
        # Las que ya tienen propuesta en el monitor no se vuelven a leer: el agente cuesta y el monitor no las pisa.
        if token and not args.id:
            ya = ya_propuestas(token)
            if ya:
                items = [i for i in items if int(i["id"]) not in ya]
                log(f"Ya propuestas en el monitor: {len(ya)}. Quedan para leer: {len(items)}")

        # Cada licitación baja dos PDFs de SharePoint: se procesan en paralelo, una sesión por hilo.
        locales = threading.local()

        def procesar(item):
            if not hasattr(locales, "session"):
                locales.session = requests.Session()
            try:
                return proponer(item, locales.session), None
            except Exception as e:
                return None, e

        with ThreadPoolExecutor(max_workers=HILOS) as pool:
            resultados = list(pool.map(procesar, items))

        propuestas = []
        for item, (p, error) in zip(items, resultados):
            titulo = a3.normalizar_texto(item.get("titulo"))
            if error is not None:
                log(f"  [error] {error} | {titulo}")
                continue
            if not p:
                continue
            propuestas.append(p)
            flujos, tyc = p["request"]["flujos"], p["request"]["tyc"]
            tasa = (f"spread {tyc.get('spreadTamar')}" if p["request"]["tipoInstrumento"] != "ON"
                    else f"cupón {tyc.get('cuponFijoPct')} | {tyc.get('tipoAjuste')}")
            log(f"  Propuesta: {titulo} | {p['request']['tipoInstrumento']} | {len(flujos)} flujos | {tasa} | "
                f"{len(p['advertencias'])} advertencias")
            if aplicar:
                r = enviar(p, token)
                log(f"    monitor: {r}")

        SALIDA_FILE.parent.mkdir(parents=True, exist_ok=True)
        SALIDA_FILE.write_text(json.dumps(propuestas, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
        log(f"Propuestas: {len(propuestas)} ({'enviadas' if aplicar else 'en seco'}). Detalle en {SALIDA_FILE}")
        return 0
    except Exception as e:
        log(f"ERROR: {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
