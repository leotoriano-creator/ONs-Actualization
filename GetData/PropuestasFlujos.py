# -*- coding: utf-8 -*-
"""
Propuestas de flujos de ON desde el Aviso de Suscripción de A3.

Para cada ON corporativa en dólares (hard dollar o dólar linked) liquidada hace poco:
  1) pide el detalle de la licitación a MAE y baja el "Aviso de Suscripción";
  2) lee de ahí fecha de emisión, vencimiento, amortización, tasa, fechas de pago de intereses,
     base de cálculo, moneda y ley (si la tasa se licitó, la toma del Aviso de Resultado);
  3) arma TyC + cronograma por VN 100, como los carga Estación de carga;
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
    PROPUESTAS_APPLY    (true = como --apply, para RunAll en Railway)
"""

from __future__ import annotations

import argparse
import threading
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


def fechas_en(texto: str) -> list[date]:
    out = []
    for d, m, y in FECHA.findall(texto):
        mes = MESES.get(re.sub(r"\s", "", m))
        try:
            out.append(date(int(re.sub(r"\s", "", y)), mes, int(re.sub(r"\s", "", d))))
        except (TypeError, ValueError):
            continue
    return out


def numero(token: str) -> float:
    return float(token.replace(".", "").replace(",", ".")) if "," in token else float(token)


def etiqueta(texto: str, nombre: str) -> re.Match | None:
    """Busca un rótulo de los términos ("Fecha de Vencimiento:") tolerando espacios rotos."""
    # Admite "Fecha de Vencimiento de las Obligaciones Negociables Clase 10:" (avisos de resultado).
    # ... o "Fecha de Vencimiento de la Clase I:" (Gastaldi, un bloque por clase).
    clase = r"(?:" + _flex("clase") + r"|serie)\s?[a-z0-9]+"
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
                           ("semestral", 6), ("anual", 12)):
        if re.search(_flex(palabra), texto):
            return meses
    return None


def sumar_meses(d: date, meses: int, dia: int | None = None) -> date:
    total = d.month - 1 + meses
    anio, mes = d.year + total // 12, total % 12 + 1
    return date(anio, mes, min(dia or d.day, calendar.monthrange(anio, mes)[1]))


# Los rótulos largos primero: en las PyME "Amortización:" a secas suele ser la mecánica de pago (Endanik, DQD).
NOMBRES_AMORTIZACION = ("Amortización y Fechas de Pago de Capital", "Amortización y Fecha de Pago de Capital",
                        "Amortización del Capital", "Amortización")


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
    return (hasta - desde).days / 365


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


_MESES_DESDE = re.compile(r"a\s?los\s?(\d{1,3})\s?(?:\([^)]{0,40}\)\s?)?meses")
TASA_MAX_USD = 30.0   # una ON en dólares no paga más que esto: arriba es un precio o un error de lectura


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
    res = bloque_clase(plano(texto_resultado), titulo)
    avisos: list[str] = []

    fecha_emision = (_fecha_seccion(texto, "Fecha de Emisión y Liquidación", "Fecha de Emisión")
                     or _fecha_seccion(res, "Fecha de Emisión y Liquidación", "Fecha de Emisión")
                     # Muchos avisos la dan relativa ("a los 3 días hábiles"): la de MAE es la real.
                     or liquidacion)
    cuerpo_vto = seccion(texto, "Fecha de Vencimiento", largo=400)
    # El resultado trae la fecha definitiva; la suscripción a veces sólo "a los 36 meses".
    vencimiento = _fecha_seccion(res, "Fecha de Vencimiento") or (fechas_en(cuerpo_vto) or [None])[0]
    if vencimiento is None:
        m = re.search(r"con\s?vencimiento\s?(?:el|en)\s?" + FECHA.pattern, texto)
        vencimiento = fechas_en(m.group(0))[0] if m else None
    if vencimiento is None and fecha_emision:
        # "será a los 48 meses contados desde la Fecha de Emisión y Liquidación"
        m = _MESES_DESDE.search(cuerpo_vto) or _MESES_DESDE.search(re.sub(r"\s+", " ", texto[:3000]))
        if m:
            vencimiento = sumar_meses(fecha_emision, int(m.group(1)))
            avisos.append(f"El vencimiento se calculó como {m.group(1)} meses desde la emisión: confirmalo con el aviso de resultado.")
    if fecha_emision is None:
        avisos.append("No encontré la fecha de emisión y liquidación.")
    if vencimiento is None:
        avisos.append("No encontré la fecha de vencimiento.")

    cuerpo_tasa = seccion(texto, "Tasa de Interés", "Tasa de Interés Fija", "Tasa Aplicable", "Intereses", largo=700)
    tasa, tipo_tasa = tasa_fija(cuerpo_tasa)
    if tipo_tasa == "DESCONOCIDA":
        m = re.search(r"tasa\s?de\s?interes\s?fija\s?nominal\s?anual\s?(?:de|del)\s*" + PCT.pattern, texto)
        if m:
            tasa, tipo_tasa = numero(m.group(1)), "FIJA"
    if tasa is not None and tasa > TASA_MAX_USD:
        tasa, tipo_tasa = None, "DESCONOCIDA"

    nombres_pagos = ("Fechas de Pago de Intereses", "Fecha de Pago de Intereses", "Fechas de Pago de Interés",
                     "Pago de Intereses")
    cuerpo_pagos = seccion(texto, *nombres_pagos, largo=2000)
    fechas_interes = sorted(set(fechas_en(cuerpo_pagos)))
    if res:
        del_resultado = sorted(set(fechas_en(seccion(res, *nombres_pagos, largo=2000))))
        if len(del_resultado) > max(1, len(fechas_interes)) or (len(del_resultado) >= 2 and len(fechas_interes) <= 1):
            fechas_interes = del_resultado
            cuerpo_pagos = cuerpo_pagos or seccion(res, *nombres_pagos, largo=2000)
    # La periodicidad puede estar en la sección de pagos, en la de tasa ("en forma semestral") o en el encabezado.
    frec_texto = (frecuencia_meses(cuerpo_pagos) or frecuencia_meses(cuerpo_tasa)
                  or frecuencia_meses(re.sub(r"\s+", " ", texto[:3000])))
    frec = frec_texto or 0
    if len(fechas_interes) >= 2 and not frecuencia_meses(cuerpo_pagos):
        gaps = [(b.year - a.year) * 12 + b.month - a.month for a, b in zip(fechas_interes, fechas_interes[1:])]
        frec = sorted(gaps)[len(gaps) // 2] or 6
    frec = frec or 6

    # Sólo por el título: un aviso de varias clases puede hablar de las adicionales de otra (BST XXX / XXXI).
    reapertura = "ADICIONAL" in (titulo or "").upper()
    originales = emision_originales(texto) if reapertura else None
    inicio = originales or fecha_emision

    # Si no vienen listadas, se generan hacia atrás desde el vencimiento con la periodicidad del aviso.
    if len(fechas_interes) <= 1 and vencimiento and inicio and frec_texto:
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
                      r"360\s?dias\s?con\s?(?:12|doce)\s?(?:\(\w+\)\s?)?meses\s?de\s?30", texto)
        if m:
            g = re.sub(r"\s", "", m.group(0))
            base = "30/360" if ("30/360" in g or "mesesde30" in g) else f"ACT/{m.group(1)}"
    if base is None:
        base = "ACT/365"
        avisos.append("No encontré la base de cálculo: se usó Actual/365.")

    # El resultado lista las fechas reales de amortización; si no se puede leer, la suscripción.
    capital, tipo_amort, av_amort = {}, "Amortizable", ["No pude interpretar la amortización: cargá el capital a mano."]
    for fuente in (res, texto):
        cuerpo = seccion(fuente, *NOMBRES_AMORTIZACION, largo=3000) if fuente else ""
        if not cuerpo.strip():
            continue
        cap, tipo, av = amortizacion(cuerpo, vencimiento, fecha_emision)
        if cap and abs(sum(cap.values()) - VN) < 0.02:
            capital, tipo_amort, av_amort = cap, tipo, av
            break
    else:
        if not seccion(res, *NOMBRES_AMORTIZACION) and not seccion(texto, *NOMBRES_AMORTIZACION):
            capital, tipo_amort, av_amort = amortizacion("", vencimiento, fecha_emision)
    avisos += av_amort

    # Los avisos de resultado de algunos colocadores informan ticker e ISIN.
    # Sólo como punto numerado ("15. Ticker: AFCRO"): en el texto corrido aparecen los de las ON que se
    # entregan en canje (Muñoz V, "Código de Especie BYMA-A3 Mercados: MU32O").
    m_ticker = re.search(r"(?:^|\s)\d{1,2}\s?[.)]\s*(?:ticker|c\s?odigo\s?(?:de\s?)?(?:especie)?[^:\n]{0,25}|especie)"
                         r"\s?:\s?([a-z][a-z0-9]{3,5})\b", res)  # empieza con letra: no el código CVSA
    m_isin = re.search(r"(?:^|\s)\d{1,2}\s?[.)]\s*(?:codigo\s?)?isin\s?:\s?(ar[0-9a-z]{10})\b", res)

    moneda, ajuste, moneda_pago = moneda_y_ajuste(texto, titulo)

    return {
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

    inicio = terminos["inicioDevengamiento"]
    flujos = []
    if inicio and (terminos["fechasInteres"] or terminos["capital"]):
        flujos = armar_flujos(inicio, terminos["fechasInteres"], terminos["capital"], tasa,
                              terminos["base"], terminos["frecuenciaMeses"])
    if flujos and inicio:
        primer = (date.fromisoformat(flujos[0]["fecha"]) - inicio).days
        if primer > terminos["frecuenciaMeses"] * 30.5 * 1.5:
            av.append(f"El primer cupón es largo ({primer} días desde {inicio:%d/%m/%Y}): revisalo contra el aviso.")
    if flujos and abs(sum(f["capital"] for f in flujos) - VN) > 0.02:
        av.append("El capital del cronograma no suma 100: revisá la amortización.")

    if terminos["reapertura"]:
        if terminos["emisionOriginales"]:
            av.append(f"Reapertura: los intereses corren desde la emisión de las originales "
                      f"({terminos['emisionOriginales']:%d/%m/%Y}). Si la ON original ya está cargada, "
                      "alcanza con actualizar su VNO en vez de dar un alta nueva.")
        else:
            av.append("Reapertura sin fecha de emisión de las originales: el primer cupón se calculó desde "
                      "la liquidación de las adicionales. Si la ON original ya está cargada, actualizá su VNO.")
    if terminos["tipoAjuste"] == "DLK":
        av.append("El aviso dice que se paga en pesos al tipo de cambio aplicable: se propone como Dólar Linked.")

    precio = pd.to_numeric(item.get("valor_corte_num"), errors="coerce")
    es_precio = "PRECIO" in a3.normalizar_texto(item.get("variableLicitar")).upper()
    precio_emision = (float(precio) * 100 if float(precio) <= 2 else float(precio)) if es_precio and pd.notna(precio) else 100.0
    liq = a3.parse_fecha_utc_a_fecha(item.get("fechaLiquidacion"))
    liq = None if pd.isna(liq) else liq.date()
    monto = pd.to_numeric(item.get("monto_Adjudicado"), errors="coerce")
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
    if vencimiento and flujos and flujos[-1]["fecha"] != vencimiento.isoformat():
        av.append("El último flujo no coincide con la fecha de vencimiento.")
    if terminos.get("ticker"):
        av.append(f"Ticker {terminos['ticker']} tomado del Aviso de Resultado: confirmalo. Completá el sector y la calificación.")
    else:
        av.append("Falta el ticker (A3 no lo informa): completalo al aprobar. El sector y la calificación también.")

    return {
        "a3Id": int(item["id"]),
        "titulo": titulo,
        "emisor": a3.normalizar_texto(item.get("emisor")),
        "fechaLiquidacion": liq.isoformat() if liq else None,
        "avisoUrl": None,
        "avisoNombre": None,
        "esReapertura": bool(terminos["reapertura"]),
        "advertencias": av,
        "request": request,
    }


# ============================================================
# A3 / MAE
# ============================================================

def elegir_aviso_suscripcion(archivos: list[dict]) -> dict | None:
    for a in archivos or []:
        nombre = plano(a3.normalizar_texto(a.get("nombre")))
        if re.search(r"suscripcion|suscripc", nombre):
            return a
    return None


def candidatas(df: pd.DataFrame, hoy: date | None = None) -> list[dict]:
    hoy = hoy or date.today()
    desde = hoy - timedelta(days=DIAS)
    out = []
    for item in df.to_dict("records"):
        if pd.isna(item.get("id")):
            continue
        if "DESIERTA" in a3.normalizar_texto(item.get("valor_Corte")).upper():
            continue
        monto = pd.to_numeric(item.get("monto_Adjudicado"), errors="coerce")
        if pd.isna(monto) or monto <= 0:
            continue
        liq = a3.parse_fecha_utc_a_fecha(item.get("fechaLiquidacion"))
        if pd.isna(liq) or liq.date() < desde:
            continue
        moneda = a3.normalizar_texto(item.get("moneda")).upper()
        # A3 informa "ARS PESOS", "USD", "USD LINK" o "UVA": sólo interesan las de dólar.
        if moneda in {"$", "ARS", "PESOS"} or "PESO" in moneda or moneda.startswith("ARS") or moneda == "UVA":
            continue
        out.append(item)
    return out


def proponer(item: dict, session: requests.Session) -> dict | None:
    titulo = a3.normalizar_texto(item.get("titulo"))
    det = session.get(a3.DETALLE_URL.format(id=int(item["id"])), headers=a3.HEADERS, timeout=a3.TIMEOUT_SECONDS)
    det.raise_for_status()
    det = det.json()
    det = det[0] if isinstance(det, list) and det else det
    archivos = det.get("archivos") if isinstance(det, dict) else []
    aviso = elegir_aviso_suscripcion(archivos)
    if not aviso:
        log(f"  [salteo] sin aviso de suscripción | {titulo}")
        return None
    texto = a3.texto_pdf(a3.descargar_pdf_sharepoint(session, aviso["url"]))
    suscripcion_escaneada = len(texto.strip()) < 50

    # El Aviso de Resultado trae lo que en una emisión nueva se define en la licitación (tasa, vencimiento, fechas).
    texto_resultado, tasa_resultado = "", None
    resultado = a3.elegir_aviso_resultado(archivos)
    if resultado:
        try:
            texto_resultado = a3.texto_pdf(a3.descargar_pdf_sharepoint(session, resultado["url"]))
            tasa_resultado = a3.tasa_desde_aviso(texto_resultado, titulo)
        except Exception as e:
            log(f"  Aviso de resultado: no se pudo leer ({e}) | {titulo}")
    if tasa_resultado is not None and tasa_resultado > TASA_MAX_USD:
        tasa_resultado = None

    liq = a3.parse_fecha_utc_a_fecha(item.get("fechaLiquidacion"))
    # Si la suscripción es una imagen (Demagro, Rafaela), los términos salen del resultado.
    terminos = interpretar_aviso(texto_resultado if suscripcion_escaneada else texto, titulo,
                                 texto_resultado, None if pd.isna(liq) else liq.date())
    propuesta = armar_propuesta(item, terminos, tasa_resultado)
    if propuesta:
        if suscripcion_escaneada and (not resultado or len(texto_resultado.strip()) < 50):
            # Sin texto en ninguno de los dos: sólo se avisa que existe (moneda y monto de A3) para cargarla a mano.
            propuesta["request"]["flujos"] = []
            propuesta["advertencias"] = [
                "Los dos avisos (suscripción y resultado) son imágenes escaneadas: no se pudo leer nada. "
                "La moneda y el monto vienen de A3; cargá TyC y flujos a mano desde los PDFs."]
        elif suscripcion_escaneada:
            propuesta["advertencias"].append("El Aviso de Suscripción es una imagen escaneada (sin texto): los términos "
                                             "salen del Aviso de Resultado; revisá todo contra el PDF.")
        elif resultado and len(texto_resultado.strip()) < 50:
            propuesta["advertencias"].append("El Aviso de Resultado es una imagen escaneada (sin texto): "
                                             "la tasa, el vencimiento y las fechas hay que confirmarlos a mano.")
        propuesta["avisoUrl"] = aviso["url"]
        propuesta["avisoNombre"] = aviso.get("nombre")
    return propuesta


def enviar(propuesta: dict, token: str) -> dict:
    resp = requests.post(f"{BASE_URL}/api/admin/sync/on-flow-proposals", json=propuesta,
                         headers={"X-Agent-Token": token}, timeout=60)
    if resp.status_code >= 400:
        raise RuntimeError(f"HTTP {resp.status_code}: {resp.text[:300]}")
    return resp.json()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--apply", action="store_true", help="manda las propuestas al monitor")
    parser.add_argument("--id", type=int, action="append", help="sólo estas licitaciones (id de A3, ej. -1086)")
    args = parser.parse_args(argv)
    aplicar = args.apply or os.getenv("PROPUESTAS_APPLY", "false").strip().lower() in {"1", "true", "yes", "si", "sí"}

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
            flujos = p["request"]["flujos"]
            log(f"  Propuesta: {titulo} | {len(flujos)} flujos | cupón {p['request']['tyc']['cuponFijoPct']} | "
                f"{p['request']['tyc']['tipoAjuste']} | {len(p['advertencias'])} advertencias")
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
