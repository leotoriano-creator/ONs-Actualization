# -*- coding: utf-8 -*-
"""
Herramientas de la revisión diaria de ON que hace Claude (instrucciones en REVISION_ON.md).

    python GetData/RevisionClaude.py preparar [--dias 20] [--id -1086]
        Licitaciones de A3 liquidadas hace poco que todavía no tienen propuesta en el monitor. Para cada una deja en
        revision/<a3Id>/: los PDFs (aviso_de_suscripcion.pdf, aviso_de_resultado.pdf) y su texto, a3.json (lo que
        informa A3), mae_emision.json (la emisión en MAE: ticker, ISIN, calificación; null si no está), lector.json (lo que armó el lector, o null) y controles.txt (lo que falla en el lector).
        Resumen en revision/indice.json.

    python GetData/RevisionClaude.py armar <a3Id>
        Lee revision/<a3Id>/terminos.json (lo escribe Claude), arma la ON con el mismo código del lector, corre los
        controles y deja revision/<a3Id>/propuesta.json. Imprime los controles que fallan y lo que cambió.

    python GetData/RevisionClaude.py enviar <a3Id> [--con-dudas]
        Manda revision/<a3Id>/propuesta.json al monitor (queda para que un admin la apruebe). Si todo cierra, se manda
        sin más. Si queda algo que la revisión no pudo resolver, sólo con --con-dudas y con las dudas explicadas en
        terminos.json: el monitor se las muestra a los admins como pop-up. Lo que puede aparecer más adelante (ticker,
        ISIN, calificación que MAE todavía no publicó) no se manda con dudas antes de PLAZO_DIAS hábiles desde la
        liquidación: se sigue buscando en las corridas siguientes.

Variables: AGENT_INGEST_TOKEN (para saber cuáles ya están y para enviar), MONITOR_BASE_URL.
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import re
import sys
from pathlib import Path

import pandas as pd
import requests

SCRIPT_DIR = Path(__file__).resolve().parent
RAIZ = SCRIPT_DIR.parent
CARPETA = Path(os.getenv("REVISION_DIR", RAIZ / "revision"))


def _cargar_pf():
    spec = importlib.util.spec_from_file_location("propuestas_flujos", SCRIPT_DIR / "PropuestasFlujos.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


pf = _cargar_pf()
ag = pf.agente


MAE_EMISIONES = "https://api.marketdata.mae.com.ar/api/emisiones/on"


def _plano(texto) -> str:
    return " ".join(pf.plano(pf.a3.normalizar_texto(texto)).upper().split())


def emisiones_mae(session: requests.Session) -> list[dict]:
    """Las emisiones de ON del último año en MAE: traen especie (ticker), ISIN, calificación y ley."""
    try:
        resp = session.get(MAE_EMISIONES, headers=pf.a3.HEADERS, timeout=60)
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        print(f"AVISO: no pude bajar las emisiones de MAE ({e}).")
        return []


_ROMANOS = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100}


def _numero_clase(token: str) -> str:
    """'LXVIII' -> '68', '10' -> '10'; las letras sueltas que no son romanos (Clase W, Clase L) quedan igual."""
    if token.isdigit():
        return str(int(token))
    if token and all(c in _ROMANOS for c in token) and len(token) > 1 or token in ("I", "V", "X"):
        total = 0
        for a, b in zip(token, token[1:] + " "):
            v = _ROMANOS[a]
            total += -v if b in _ROMANOS and _ROMANOS[b] > v else v
        return str(total)
    return token


def _clases(texto: str) -> set[tuple[str, str]]:
    """{('CLASE', '68'), ('SERIE', '1')}: clase y serie con el número normalizado (romano o arábigo)."""
    return {(m.group(1), _numero_clase(m.group(2)))
            for m in re.finditer(r"\b(CLASE|SERIE)\s+([A-Z0-9]+)\b", texto)}


def emision_de(datos: dict, emisiones: list[dict]) -> dict | None:
    """
    La emisión de MAE de esta licitación: misma clase/serie (en romanos o arábigos), mismo emisor y mismo
    vencimiento (±5 días). Una reapertura (ADICIONALES) comparte el ticker y el ISIN de la original.
    """
    titulo = _plano(datos.get("titulo"))
    vto = pf.agente._fecha(datos.get("fechaVencimiento"))
    emisor = _plano(datos.get("emisor")).split()
    propias = _clases(titulo)
    candidatas = []
    for e in emisiones:
        suyas = _clases(_plano(e.get("serieClase")) or _plano(e.get("titulo")))
        if not suyas or suyas != propias:
            continue
        if emisor and emisor[0] not in _plano(e.get("titulo")) + " " + _plano(e.get("emisores")):
            continue
        evto = pf.agente._fecha(e.get("fechaVencimiento"))
        if not vto or not evto or abs((evto - vto).days) > 5:
            continue
        candidatas.append(e)
    especies = {(c.get("especies") or "").strip() for c in candidatas}
    return candidatas[0] if candidatas and len(especies) == 1 else None


_LEGALES = {"S", "A", "SA", "SAU", "U", "SRL", "R", "L", "SAS", "SOCIEDAD", "ANONIMA", "UNIPERSONAL", "SAIC",
            "SAICF", "SACIF", "SACI", "SAICA", "SAIC", "SCA", "Y", "CIA", "COMPANIA"}


def _nombre(emisor) -> str:
    """'GENNEIA S.A.' -> 'GENNEIA': sin tildes, puntos ni tipo societario."""
    palabras = re.sub(r"[^A-Z0-9 ]", " ", _plano(emisor)).split()
    while palabras and palabras[-1] in _LEGALES:
        palabras.pop()
    return " ".join(palabras)


def sector_del_emisor(emisor, sectores: list[dict]) -> dict | None:
    """
    Cómo muestra el monitor a este emisor si ya tiene ON cargadas: {"sector": ..., "sectores": [...], "emisores": [...],
    "tickers": ...}. "sectores" trae más de uno si ya está cargado con dos distintos. None si es un emisor nuevo.
    """
    propio = _nombre(emisor)
    if not propio:
        return None
    iguales = [x for x in sectores
               if (n := _nombre(x.get("emisor"))) and (n == propio or n.startswith(propio + " ")
                                                       or propio.startswith(n + " "))]
    distintos = sorted({x["sector"] for x in iguales if x.get("sector")})
    if not distintos:
        return None
    return {"sector": distintos[0] if len(distintos) == 1 else None, "sectores": distintos,
            "emisores": sorted({x["emisor"] for x in iguales}),
            "tickers": " ".join(x.get("tickers") or "" for x in iguales).split()}


def sectores_monitor(token: str) -> list[dict]:
    """El sector con el que el monitor ya muestra a cada emisor de ON (vacío si no responde)."""
    try:
        resp = requests.get(f"{pf.BASE_URL}/api/admin/sync/on-sectores", headers={"X-Agent-Token": token}, timeout=30)
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        print(f"AVISO: no pude leer los sectores del monitor ({e}).")
        return []


def on_cargadas(token: str) -> list[dict]:
    """Las ON corporativas que ya están cargadas en el monitor (ticker, ISIN, emisor)."""
    try:
        resp = requests.get(f"{pf.BASE_URL}/api/admin/sync/on-cargadas", headers={"X-Agent-Token": token}, timeout=30)
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        print(f"AVISO: no pude leer las ON cargadas del monitor ({e}).")
        return []


def _cargadas() -> list[dict]:
    archivo = CARPETA / "on_cargadas.json"
    return json.loads(archivo.read_text(encoding="utf-8")) if archivo.exists() else []


def _datos(a3id: int, item: dict) -> dict:
    """Lo de A3 más la emisión de MAE y el sector del monitor guardados al preparar (para los controles)."""
    datos = pf.datos_a3(item)
    archivo = CARPETA / str(a3id) / "mae_emision.json"
    if archivo.exists():
        datos["mae"] = json.loads(archivo.read_text(encoding="utf-8"))
    archivo = CARPETA / str(a3id) / "sector_monitor.json"
    if archivo.exists():
        datos["sectorMonitor"] = json.loads(archivo.read_text(encoding="utf-8"))
    datos["cargadas"] = _cargadas()
    return datos


def _json(ruta: Path, dato) -> None:
    ruta.write_text(json.dumps(dato, ensure_ascii=False, indent=1, default=str), encoding="utf-8")


def _items() -> dict[int, dict]:
    df = pd.read_excel(pf.A3_FILE)
    return {int(i["id"]): i for i in df.to_dict("records") if pd.notna(i.get("id"))}


def preparar(dias: int, ids: list[int] | None) -> int:
    if not pf.A3_FILE.exists():
        print("Falta DataStorage/a3_on_corporativas.xlsx: corré antes python GetData/GetDataFromA3.py")
        return 1
    pf.DIAS = dias
    todos = _items()
    items = [todos[i] for i in ids if i in todos] if ids else pf.candidatas(pd.DataFrame(list(todos.values())))
    items = [i for i in items if not pf.es_pyme(i)]  # ni pedidas a mano: las PyME no llevan flujos
    token = os.getenv("AGENT_INGEST_TOKEN", "").strip()
    if token and not ids:
        ya = pf.ya_propuestas(token)
        items = [i for i in items if int(i["id"]) not in ya]
    elif not token:
        print("AVISO: sin AGENT_INGEST_TOKEN no sé cuáles ya están en el monitor (y no se puede enviar).")
    CARPETA.mkdir(exist_ok=True)
    indice, session = [], requests.Session()
    emisiones = emisiones_mae(session)
    sectores = sectores_monitor(token) if token else []
    _json(CARPETA / "sectores_monitor.json", sectores)
    cargadas = on_cargadas(token) if token else []
    _json(CARPETA / "on_cargadas.json", cargadas)
    ya_cargadas = []
    for item in items:
        a3id = int(item["id"])
        d = CARPETA / str(a3id)
        d.mkdir(exist_ok=True)
        datos = pf.datos_a3(item)
        mae = emision_de(datos, emisiones)
        # Si la emisión de MAE ya está cargada (y no es una reapertura), no hay nada que proponer.
        previa = ag.ya_cargada((mae or {}).get("especies"), (mae or {}).get("codigoISIN"), cargadas)
        if previa and "ADICIONAL" not in (datos.get("titulo") or "").upper():
            ya_cargadas.append({"a3Id": a3id, "titulo": datos["titulo"], "cargadaComo": previa})
            print(f"  {a3id} | {datos['titulo']} | ya está cargada como {previa['ticker']}: no se revisa")
            if not any(d.iterdir()):
                d.rmdir()
            continue
        _json(d / "mae_emision.json", mae)
        datos["mae"] = mae
        datos["sectorMonitor"] = sector_del_emisor(datos.get("emisor"), sectores)
        _json(d / "sector_monitor.json", datos["sectorMonitor"])
        _json(d / "a3.json", {**datos, "id": a3id})
        try:
            leido = pf.leer(item, session)
        except Exception as e:
            leido = {"aviso": None, "resultado": None, "pdfs": [], "propuesta": None}
            print(f"  {a3id}: no pude bajar los avisos ({e})")
        for nombre, contenido in leido["pdfs"]:
            (d / nombre).write_bytes(contenido)
            try:
                texto = pf.a3.texto_pdf(contenido)
            except Exception:
                texto = ""
            (d / nombre.replace(".pdf", ".txt")).write_text(texto, encoding="utf-8")
        lector = leido["propuesta"]
        _json(d / "lector.json", lector)
        fallas = ag.controles(lector, datos) if lector else ["El lector no pudo armar esta ON."]
        (d / "controles.txt").write_text("\n".join(fallas), encoding="utf-8")
        _json(d / "avisos.json", {"suscripcion": leido["aviso"], "resultado": leido["resultado"]})
        indice.append({"a3Id": a3id, "titulo": datos["titulo"], "moneda": datos["moneda"],
                       "pdfs": [n for n, _ in leido["pdfs"]], "lector": lector is not None, "controles": fallas})
        print(f"  {a3id} | {datos['titulo']} | {datos['moneda']} | PDFs: {len(leido['pdfs'])} | "
              f"lector: {'sí' if lector else 'no'} | {len(fallas)} controles fallan")
    _json(CARPETA / "indice.json", indice)
    _json(CARPETA / "ya_cargadas.json", ya_cargadas)
    print(f"ON para revisar: {len(indice)}. Detalle en {CARPETA / 'indice.json'}")
    return 0


def armar(a3id: int) -> int:
    d = CARPETA / str(a3id)
    terminos = json.loads((d / "terminos.json").read_text(encoding="utf-8"))
    item = _items()[a3id]
    datos = _datos(a3id, item)
    lector = json.loads((d / "lector.json").read_text(encoding="utf-8")) if (d / "lector.json").exists() else None
    t = ag.terminos_desde_ia(terminos)
    nueva = pf.armar_con_terminos(item, t)
    if nueva is None:
        print("No se pudo armar: revisá moneda, tipo de ajuste y tipo de tasa en terminos.json.")
        return 1
    if t["tipoTasa"] == "ESCALONADA" and t["tramos"] and t["inicioDevengamiento"]:
        nueva["request"]["flujos"] = ag.flujos_escalonados(t["inicioDevengamiento"], t, t["tramos"])
        tramos = ", ".join(f"{x}% desde {f:%d/%m/%Y}" for f, x in sorted(t["tramos"]))
        nueva["request"]["tyc"]["cuponFijoPct"] = None
        nueva["request"]["tyc"]["cuponDescripcion"] = f"Escalonada: {tramos}"
        nueva["advertencias"] = [a for a in nueva["advertencias"] if "escalonada" not in a.lower()]
    ag.completar(nueva, terminos)
    avisos = json.loads((d / "avisos.json").read_text(encoding="utf-8")) if (d / "avisos.json").exists() else {}
    aviso = avisos.get("suscripcion") or avisos.get("resultado") or {}
    nueva["avisoUrl"], nueva["avisoNombre"] = aviso.get("url"), aviso.get("nombre")
    fallas = ag.controles(nueva, datos)
    nueva["advertencias"] = ag.cabecera(lector, nueva, fallas, terminos) + ag._sin_relleno(nueva["advertencias"])
    _json(d / "propuesta.json", nueva)
    print("CONTROLES QUE FALLAN:" if fallas else "Todos los controles pasan.")
    for f in fallas:
        print("  - " + f)
    cambios = ag.diferencias(lector, nueva)
    if cambios:
        print("Cambios contra el lector:")
        for c in cambios:
            print("  - " + c)
    r = nueva["request"]
    print(f"{r['tipoInstrumento']} | ticker {r['maestro'].get('ticker')} | ISIN {r['tyc'].get('isin')} | "
          f"vto {r['maestro'].get('fechaVencimiento')} | {len(r['flujos'])} flujos")
    for f in r["flujos"]:
        print(f"    {f['fecha']}  VR {f['vr']:.4f}  capital {f['capital']:.4f}  interés {f['interes']:.6f}")
    return 0 if not fallas else 2


PLAZO_DIAS = 3
# Datos que MAE o el emisor publican días después de la liquidación: antes del plazo, se espera.
_PUEDE_APARECER = ("Falta el ticker.", "Falta el ISIN.", "Falta la calificación de riesgo.")


def dias_habiles_desde(fecha: str | None, hoy: pd.Timestamp | None = None) -> int | None:
    if not fecha:
        return None
    hoy = (hoy or pd.Timestamp.now(tz="America/Argentina/Buenos_Aires")).tz_localize(None).normalize()
    return max(len(pd.bdate_range(pd.Timestamp(fecha), hoy)) - 1, 0)


def puede_mandar(fallas: list[str], dudas: list[str], con_dudas: bool, habiles: int | None) -> str | None:
    """None si se puede mandar; si no, por qué no."""
    if any(f.startswith("Esta ON ya está cargada") for f in fallas):
        return "ya está cargada en el monitor"
    if not fallas and not dudas:
        return None
    if not con_dudas:
        return "quedan cosas sin resolver: releé los avisos; si de verdad no se resuelven, usá --con-dudas"
    if not dudas:
        return "con --con-dudas, cada duda tiene que estar explicada (con la cita) en dudas de terminos.json"
    if fallas and all(f in _PUEDE_APARECER for f in fallas) and (habiles is None or habiles < PLAZO_DIAS):
        return (f"lo que falta puede aparecer en MAE en los próximos días (liquidó hace {habiles} días hábiles, "
                f"se espera {PLAZO_DIAS}): queda para la próxima corrida")
    return None


def enviar(a3id: int, con_dudas: bool) -> int:
    d = CARPETA / str(a3id)
    propuesta = json.loads((d / "propuesta.json").read_text(encoding="utf-8"))
    terminos = json.loads((d / "terminos.json").read_text(encoding="utf-8")) if (d / "terminos.json").exists() else {}
    item = _items()[a3id]
    if pf.es_pyme(item):
        print("No se manda: es una ON PyME (bajo o mediano impacto); a esas no se les cargan flujos.")
        return 1
    datos = _datos(a3id, item)
    fallas = ag.controles(propuesta, datos)
    dudas = [str(x).strip() for x in terminos.get("dudas") or [] if str(x).strip()]
    motivo = puede_mandar(fallas, dudas, con_dudas, dias_habiles_desde(datos.get("fechaLiquidacion")))
    if motivo:
        print(f"No se manda: {motivo}.")
        for f in fallas:
            print("  - " + f)
        return 1
    token = os.getenv("AGENT_INGEST_TOKEN", "").strip()
    if not token:
        print("Falta AGENT_INGEST_TOKEN.")
        return 1
    # Los admins ven las dudas como pop-up: primero lo que marcan los controles, después lo que explicó la revisión.
    propuesta["dudas"] = fallas + [x for x in dudas if x not in fallas]
    print(f"Monitor: {pf.enviar(propuesta, token)}")
    return 0


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser()
    sub = p.add_subparsers(dest="accion", required=True)
    a = sub.add_parser("preparar")
    a.add_argument("--dias", type=int, default=pf.DIAS)
    a.add_argument("--id", type=int, action="append")
    b = sub.add_parser("armar")
    b.add_argument("a3id", type=int)
    c = sub.add_parser("enviar")
    c.add_argument("a3id", type=int)
    c.add_argument("--con-dudas", "--con-pendientes", dest="con_dudas", action="store_true")
    args = p.parse_args(argv)
    if args.accion == "preparar":
        return preparar(args.dias, args.id)
    if args.accion == "armar":
        return armar(args.a3id)
    return enviar(args.a3id, args.con_dudas)


if __name__ == "__main__":
    sys.exit(main())
