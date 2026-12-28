# -*- coding: utf-8 -*-
"""
Actualiza Base ONs - Nueva.xlsx directamente como archivo Excel en Google Drive.

Flujo:
    1) Descarga el .xlsx desde Drive usando service account.
    2) Lee DataStorage/a3_on_corporativas.xlsx.
    3) Inserta en hoja BASE solamente filas con fechaLiquidacion estrictamente mayor
       a la última Fecha de Emisión y Liquidación existente en BASE.
    4) Copia formato y fórmulas O:P desde la última fila real.
    5) Para tasa variable:
        - H = Variable
        - L = fórmula de Tasa Base según M: TAMAR/BADLAR
        - M = TAMAR/BADLAR
        - N = Margen
        - J = L + N
    6) Sube el .xlsx actualizado al mismo archivo de Drive.

Requisitos:
    pip install pandas openpyxl google-api-python-client google-auth psycopg2-binary
"""

from __future__ import annotations

import io
import os
import re
import sys
import json
import base64
import math
import hashlib
import shutil
import unicodedata
from copy import copy
from pathlib import Path
from datetime import datetime, date
from decimal import Decimal, InvalidOperation

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment

from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaFileUpload


# ============================================================
# CONFIG
# ============================================================

DRIVE_FILE_ID = os.getenv("DRIVE_FILE_ID", "19Hr6IBST72-D9j2mNTgcBH_-XmI2F9Py")
WORKSHEET_NAME = "BASE"

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent if SCRIPT_DIR.name.lower() == "getdata" else Path.cwd()

SERVICE_ACCOUNT_FILE = PROJECT_ROOT / "ServiceAccount" / "service_account.json"
A3_FILE = PROJECT_ROOT / "DataStorage" / "a3_on_corporativas.xlsx"

LOCAL_DOWNLOAD_FILE = PROJECT_ROOT / "DataStorage" / "Base ONs - Nueva_DESCARGADA.xlsx"
LOCAL_BACKUP_FILE = PROJECT_ROOT / "DataStorage" / f"backup_Base_ONs_Nueva_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
LOCAL_UPDATED_FILE = PROJECT_ROOT / "DataStorage" / "Base ONs - Nueva_ACTUALIZADA.xlsx"
PREVIEW_FILE = PROJECT_ROOT / "DataStorage" / "preview_base_ons_a_insertar.xlsx"


def _manual_load_env_file(path: Path) -> None:
    """Carga .env/.ENV local sin pisar variables ya existentes. Sirve para correr desde VS Code."""
    if not path.exists():
        return

    for raw_line in path.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue

        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip()

        if not key:
            continue

        if (value.startswith('"') and value.endswith('"')) or (value.startswith("'") and value.endswith("'")):
            value = value[1:-1]

        os.environ.setdefault(key, value)


def load_local_env_files() -> None:
    seen = set()
    for p in [PROJECT_ROOT / ".env", PROJECT_ROOT / ".ENV", Path.cwd() / ".env", Path.cwd() / ".ENV"]:
        rp = str(p.resolve())
        if rp in seen:
            continue
        seen.add(rp)
        _manual_load_env_file(p)

    try:
        from dotenv import load_dotenv
        for p in [PROJECT_ROOT / ".env", PROJECT_ROOT / ".ENV", Path.cwd() / ".env", Path.cwd() / ".ENV"]:
            if p.exists():
                load_dotenv(p, override=False)
    except Exception:
        pass


load_local_env_files()

DRY_RUN = os.getenv("DRY_RUN", "false").strip().lower() in {"1", "true", "yes", "y", "si", "sí"}
SQL_UPDATE_ENABLED = os.getenv("SQL_UPDATE_ENABLED", "true").strip().lower() not in {"0", "false", "no", "n"}
# El Excel de Drive dejó de abrir con openpyxl (Nested.from_tree). Por defecto sólo se actualiza SQL.
EXCEL_UPDATE_ENABLED = os.getenv("EXCEL_UPDATE_ENABLED", "false").strip().lower() in {"1", "true", "yes", "y", "si", "sí"}
# Modo sólo-SQL: se reprocesan las liquidaciones desde (última fecha en SQL - días de margen),
# salteando las emisiones que ya existen. ON_SQL_DESDE=YYYY-MM-DD fuerza la fecha de corte.
ON_SQL_DESDE = os.getenv("ON_SQL_DESDE", "").strip()
ON_SQL_DIAS_MARGEN = int(os.getenv("ON_SQL_DIAS_MARGEN", "15"))
# A3 puede corregir el nombre del emisor semanas después de la carga: ventana en la que se concilian los nombres.
ON_SQL_DIAS_CONCILIACION = int(os.getenv("ON_SQL_DIAS_CONCILIACION", "60"))
# Una ON con el monto en duda (repetido en otra clase) espera al aviso hasta estos días después de la liquidación.
ON_SQL_DIAS_ESPERA_MONTO = int(os.getenv("ON_SQL_DIAS_ESPERA_MONTO", "5"))


# ============================================================
# LOG
# ============================================================

def log(msg: str) -> None:
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"{ahora} | {msg}")



# ============================================================
# CREDENCIALES GOOGLE
# ============================================================

def cargar_credenciales_google(scopes):
    """
    Railway:
        Lee GOOGLE_SERVICE_ACCOUNT_JSON desde variables de entorno.

    Local:
        Si no existe la variable, usa ServiceAccount/service_account.json.
    """
    raw_json = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()

    if raw_json:
        try:
            info = json.loads(raw_json)
        except json.JSONDecodeError:
            try:
                decoded = base64.b64decode(raw_json).decode("utf-8")
                info = json.loads(decoded)
            except Exception as e:
                raise ValueError(
                    "GOOGLE_SERVICE_ACCOUNT_JSON existe, pero no pude parsearla "
                    "como JSON directo ni como base64(JSON). Revisá cómo la pegaste en Railway."
                ) from e

        if "private_key" in info and isinstance(info["private_key"], str):
            info["private_key"] = info["private_key"].replace("\\n", "\n")

        return Credentials.from_service_account_info(info, scopes=scopes)

    if SERVICE_ACCOUNT_FILE.exists():
        return Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=scopes)

    raise FileNotFoundError(
        "No encontré credenciales de Google. En Railway definí GOOGLE_SERVICE_ACCOUNT_JSON "
        "con el JSON completo de la service account."
    )


# ============================================================
# DRIVE API
# ============================================================

def conectar_drive():
    scopes = ["https://www.googleapis.com/auth/drive"]

    creds = cargar_credenciales_google(scopes)

    try:
        log(f"Service account usada: {creds.service_account_email}")
    except Exception:
        log("Service account usada: desconocida")

    service = build("drive", "v3", credentials=creds)
    return service


def descargar_xlsx_drive(service, file_id: str, destino: Path) -> None:
    destino.parent.mkdir(parents=True, exist_ok=True)

    meta = service.files().get(
        fileId=file_id,
        fields="id,name,mimeType",
        supportsAllDrives=True,
    ).execute()

    log(f"Archivo Drive encontrado: {meta.get('name')}")
    log(f"MIME type: {meta.get('mimeType')}")

    mime_type = meta.get("mimeType", "")

    if mime_type == "application/vnd.google-apps.spreadsheet":
        raise RuntimeError(
            "El archivo es Google Sheet nativo. Este script está pensado para editar un .xlsx puro."
        )

    request = service.files().get_media(
        fileId=file_id,
        supportsAllDrives=True,
    )

    fh = io.FileIO(destino, "wb")
    downloader = MediaIoBaseDownload(fh, request)

    done = False
    while not done:
        status, done = downloader.next_chunk()
        if status:
            log(f"Descarga: {int(status.progress() * 100)}%")

    fh.close()

    log(f"Archivo descargado en: {destino}")


def subir_xlsx_drive(service, file_id: str, archivo: Path) -> None:
    media = MediaFileUpload(
        str(archivo),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        resumable=True,
    )

    updated = service.files().update(
        fileId=file_id,
        media_body=media,
        supportsAllDrives=True,
    ).execute()

    log(f"Archivo actualizado en Drive OK. ID: {updated.get('id')}")



# ============================================================
# POSTGRESQL - on_primaria
# ============================================================

def connect_db_sql():
    try:
        import psycopg2
    except ImportError as e:
        raise RuntimeError("Falta instalar psycopg2-binary. Ejecutá: pip install psycopg2-binary") from e

    # Local: podés guardar el contenido de DATABASE_PUBLIC_URL como DATABASE_URL.
    # También acepto DATABASE_PUBLIC_URL directo para evitar errores de nombre.
    database_url = (os.getenv("DATABASE_URL", "").strip()
                    or os.getenv("DATABASE_PUBLIC_URL", "").strip())
    if database_url:
        return psycopg2.connect(database_url)

    required = ["PGHOST", "PGDATABASE", "PGUSER", "PGPASSWORD"]
    missing = [k for k in required if not os.getenv(k)]
    if missing:
        raise RuntimeError(
            "Faltan credenciales DB. Definí DATABASE_URL en .ENV o estas variables: " + ", ".join(missing)
        )

    return psycopg2.connect(
        host=os.getenv("PGHOST"),
        port=int(os.getenv("PGPORT", "5432")),
        dbname=os.getenv("PGDATABASE"),
        user=os.getenv("PGUSER"),
        password=os.getenv("PGPASSWORD"),
        sslmode=os.getenv("PGSSLMODE", "require"),
    )


def ensure_on_primaria_schema(conn) -> None:
    with conn.cursor() as cur:
        cur.execute("""
            SELECT column_name
            FROM information_schema.columns
            WHERE table_schema = 'public'
              AND table_name = 'on_primaria'
        """)
        cols = {r[0] for r in cur.fetchall()}

    required = {
        "fecha_colocacion", "fecha_emision_liquidacion", "sociedad", "serie_clase",
        "moneda", "monto_nominal", "regimen_emision", "tasa", "tipo_tasa",
        "tasa_base", "precio_corte", "tna_inicial", "plazo_meses", "margen",
        "com3500", "mm_usd", "source_hash", "source_file", "source_row",
    }
    missing = required - cols
    if missing:
        raise RuntimeError(
            "La tabla on_primaria no tiene el esquema esperado. Faltan columnas: " + ", ".join(sorted(missing))
        )


def normalizar_fecha_liquidacion_historica_sql() -> int:
    """Hace de la liquidación la fecha operativa también para el histórico ya cargado."""
    conn = connect_db_sql()
    try:
        ensure_on_primaria_schema(conn)
        with conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    UPDATE on_primaria
                    SET fecha_colocacion = fecha_emision_liquidacion
                    WHERE fecha_emision_liquidacion IS NOT NULL
                      AND fecha_colocacion IS DISTINCT FROM fecha_emision_liquidacion
                    """
                )
                actualizadas = cur.rowcount
        log(f"SQL on_primaria: fechas históricas normalizadas a liquidación: {actualizadas:,}")
        return actualizadas
    finally:
        conn.close()


def _to_db_date(x):
    if x is None:
        return None
    if isinstance(x, datetime):
        return x.date()
    if isinstance(x, date):
        return x
    try:
        if pd.isna(x):
            return None
    except Exception:
        pass
    dt = pd.to_datetime(x, errors="coerce")
    if pd.isna(dt):
        return None
    return dt.date()


def _to_db_decimal(x):
    if x is None:
        return None
    try:
        if pd.isna(x):
            return None
    except Exception:
        pass
    if isinstance(x, Decimal):
        return x
    if isinstance(x, bool):
        return None
    if isinstance(x, (int, float)):
        if isinstance(x, float) and (math.isnan(x) or math.isinf(x)):
            return None
        return Decimal(str(x))
    s = str(x).replace("\u00A0", " ").strip()
    if not s or s.upper() in {"#N/A", "#VALUE!", "#REF!", "#DIV/0!", "N/A", "NA", "NULL", "NONE", "NAN"}:
        return None
    if s in {"-", "–", "—"}:
        return None
    had_percent = "%" in s
    s = s.replace("%", "").replace("$", "").replace("USD", "").replace("US$", "").replace("U$S", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s and "." not in s:
        s = s.replace(",", ".")
    s = "".join(ch for ch in s if ch in "0123456789.-+")
    if not s or s in {".", "-", "+"}:
        return None
    try:
        num = Decimal(s)
    except InvalidOperation:
        return None
    if had_percent and abs(num) > 1:
        num = num / Decimal("100")
    return num


def _db_text(x):
    if x is None:
        return None
    try:
        if pd.isna(x):
            return None
    except Exception:
        pass
    s = str(x).replace("\u00A0", " ").strip()
    if not s or s.upper() in {"NAN", "NONE", "NULL", "#N/A", "#VALUE!"}:
        return None
    return " ".join(s.split())


def _as_hash_value(x) -> str:
    if x is None:
        return ""
    if isinstance(x, (datetime, date)):
        return x.isoformat()
    if isinstance(x, Decimal):
        return format(x.normalize(), "f")
    return str(x).strip().upper()


def _make_source_hash(values: dict) -> str:
    # Misma lógica conceptual que el backfill: clave natural de la emisión.
    parts = [
        values.get("fecha_colocacion"),
        values.get("fecha_emision_liquidacion"),
        values.get("sociedad"),
        values.get("serie_clase"),
        values.get("moneda"),
        values.get("monto_nominal"),
        values.get("regimen_emision"),
        values.get("tasa"),
        values.get("tipo_tasa"),
        values.get("precio_corte"),
        values.get("tna_inicial"),
        values.get("plazo_meses"),
        values.get("margen"),
    ]
    raw = "|".join(_as_hash_value(x) for x in parts)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _clave_natural(fecha_liq, sociedad, serie_clase, moneda) -> tuple:
    return (
        _to_db_date(fecha_liq),
        (_db_text(sociedad) or "").upper(),
        (_db_text(serie_clase) or "").upper(),
        (_db_text(moneda) or "").upper(),
    )


# Formas societarias, ya sin puntos: no distinguen a un emisor de otro.
_FORMA_SOCIETARIA = re.compile(
    r"\bSOCIEDAD ANONIMA(?: UNIPERSONAL)?\b"
    r"|\bSOCIEDAD DE RESPONSABILIDAD LIMITADA\b"
    r"|\bSOCIEDAD POR ACCIONES SIMPLIFICADA\b"
    r"|\bS ?R ?L\b|\bS ?A(?: ?U| ?S)?\b"
    r"|\bSA(?:CI|IC|CIF|ICF|CIFI|CIFIA|ICFIA|CIFYA|ICFYA|ICYF|CEI|CIA|ICA)\b"
)


def _emisor_en_palabras(sociedad) -> str:
    s = unicodedata.normalize("NFKD", (_db_text(sociedad) or "").upper())
    s = "".join(c for c in s if not unicodedata.combining(c)).replace(".", "").replace("\u00b4", "").replace("'", "")
    return " ".join(re.sub(r"[^A-Z0-9]+", " ", s).split())


def tiene_forma_societaria(sociedad) -> bool:
    return bool(_FORMA_SOCIETARIA.search(_emisor_en_palabras(sociedad)))


def emisor_base(sociedad) -> str:
    """BETANIA CONSTRUCCIONES, Betania Construcciones S.R.L. y Betania Construcciones SRL son el mismo emisor."""
    s = _emisor_en_palabras(sociedad)
    return " ".join(_FORMA_SOCIETARIA.sub(" ", s).split()) or s


def _clave_emision(fecha_liq, sociedad, serie_clase, moneda) -> tuple:
    """Identidad de una emisión: liquidación, emisor sin forma societaria, clase y moneda."""
    fecha, _, serie, mon = _clave_natural(fecha_liq, sociedad, serie_clase, moneda)
    return fecha, emisor_base(sociedad), serie, mon


def _condiciones(monto, tna, plazo, precio, margen) -> tuple:
    return tuple(_as_hash_value(_to_db_decimal(x)) for x in (monto, tna, plazo, precio, margen))


def _clave_fila(r) -> tuple:
    return _clave_emision(r["Fecha de Emisión y Liquidación"], r["Sociedad"], r["Serie/Clase"], r["Moneda"])


def mismo_emisor_con_otro_nombre(a, b) -> bool:
    """'Transener S.A.' y 'Compañía de Transporte de Energía Eléctrica en Alta Tensión Transener S.A.'."""
    a, b = set(emisor_base(a).split()), set(emisor_base(b).split())
    return bool(a and b) and (a <= b or b <= a) and any(len(p) >= 4 for p in a & b)


def quitar_repetidas_a3(df_base: pd.DataFrame) -> pd.DataFrame:
    """Si A3 publica dos veces la misma emisión con el emisor escrito distinto, deja la que trae la forma societaria."""
    elegidas = {}
    for i, r in df_base.iterrows():
        clave = _clave_fila(r) + _condiciones(
            r["Monto nominal (moneda emisión)"], r["TNA inicial"], r["Plazo (meses)"], r["Precio de corte"], r["Margen"]
        )
        previa = elegidas.get(clave)
        if previa is None:
            elegidas[clave] = i
            continue
        if tiene_forma_societaria(r["Sociedad"]) and not tiene_forma_societaria(df_base.at[previa, "Sociedad"]):
            elegidas[clave] = i
        log(f"  = Repetida en A3, se carga una sola vez: {df_base.at[elegidas[clave], 'Sociedad']} | {r['Serie/Clase']}")
    return df_base.loc[sorted(elegidas.values())].reset_index(drop=True)


def archivar_duplicados_sql() -> int:
    """
    Una emisión, una fila, en toda la historia. Son duplicadas las filas con igual liquidación, emisor (sin forma
    societaria), clase, moneda, monto, tasa, plazo, precio y margen. Queda la que tiene la forma societaria y las otras
    pasan a on_primaria_duplicados, de donde se pueden restaurar.
    """
    escribir = SQL_UPDATE_ENABLED and not DRY_RUN
    archivadas = 0
    conn = connect_db_sql()
    try:
        with conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    SELECT ctid::text, fecha_emision_liquidacion, sociedad, serie_clase, moneda,
                           monto_nominal, tna_inicial, plazo_meses, precio_corte, margen
                    FROM on_primaria
                    WHERE fecha_emision_liquidacion IS NOT NULL AND monto_nominal IS NOT NULL
                      AND NULLIF(BTRIM(serie_clase), '') IS NOT NULL
                    """ + (" FOR UPDATE" if escribir else "")
                )
                grupos = {}
                for f in cur.fetchall():
                    grupos.setdefault(_clave_emision(*f[1:5]) + _condiciones(*f[5:]), []).append(f)

                for filas in grupos.values():
                    if len(filas) == 1:
                        continue
                    queda, *sobran = sorted(filas, key=lambda f: not tiene_forma_societaria(f[2]))
                    for f in sobran:
                        archivadas += 1
                        log(f"  - {'' if escribir else '[sin escribir] '}Duplicada, pasa a on_primaria_duplicados: "
                            f"{f[2]} | {f[3]} | {f[1]} (queda {queda[2]})")
                        if not escribir:
                            continue
                        cur.execute(
                            """
                            CREATE TABLE IF NOT EXISTS on_primaria_duplicados (
                                archivado_en timestamptz NOT NULL DEFAULT NOW(),
                                queda text NOT NULL,
                                fila jsonb NOT NULL
                            )
                            """
                        )
                        cur.execute(
                            """
                            INSERT INTO on_primaria_duplicados (queda, fila)
                            SELECT %s, to_jsonb(o) FROM on_primaria o WHERE o.ctid = %s::tid
                            """,
                            (queda[2], f[0]),
                        )
                        if cur.rowcount != 1:
                            raise RuntimeError(f"No se pudo archivar la fila duplicada de {f[2]}.")
                        cur.execute("DELETE FROM on_primaria WHERE ctid = %s::tid", (f[0],))
        return archivadas
    finally:
        conn.close()


_CORREGIBLES = (
    ("monto_nominal", "Monto nominal (moneda emisión)"),
    ("tna_inicial", "TNA inicial"),
    ("precio_corte", "Precio de corte"),
    ("plazo_meses", "Plazo (meses)"),
    ("margen", "Margen"),
)


def conciliar_con_a3_sql(df_base: pd.DataFrame) -> None:
    """
    Lleva a SQL lo que A3 corrigió después de la carga: monto, tasa, plazo, precio, margen y la forma societaria del
    emisor (S.A., S.R.L.). Un dato que A3 no informa nunca borra el que está cargado, y
    el monto sólo se cambia si lo confirma el Aviso de Resultado. Si para una emisión
    que A3 publica una sola vez hay varias filas con condiciones distintas, no toca nada y lo avisa en el log.
    """
    if df_base is None or df_base.empty:
        return
    en_a3 = {}
    for _, r in df_base.iterrows():
        en_a3.setdefault(_clave_fila(r), []).append(r)
    escribir = SQL_UPDATE_ENABLED and not DRY_RUN

    conn = connect_db_sql()
    try:
        with conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    SELECT ctid::text, fecha_emision_liquidacion, sociedad, serie_clase, moneda,
                           monto_nominal, tna_inicial, precio_corte, plazo_meses, margen
                    FROM on_primaria
                    WHERE fecha_emision_liquidacion >= %s
                    """ + (" FOR UPDATE" if escribir else ""),
                    (min(k[0] for k in en_a3 if k[0] is not None),),
                )
                en_sql = {}
                for f in cur.fetchall():
                    en_sql.setdefault(_clave_emision(*f[1:5]), []).append(f)

                for clave, de_a3 in en_a3.items():
                    filas = en_sql.get(clave, [])
                    if len(de_a3) != 1 or not filas:
                        continue
                    nombre_a3 = _db_text(de_a3[0]["Sociedad"])
                    if len(filas) > 1:
                        log(f"  ! Revisar: {nombre_a3} | {clave[2]} | {clave[0]} tiene {len(filas)} filas con condiciones distintas.")
                        continue
                    ctid, fecha, nombre_sql, serie = filas[0][:4]
                    cambios = {}
                    for (columna, campo), actual in zip(_CORREGIBLES, filas[0][5:]):
                        nuevo, viejo = _to_db_decimal(de_a3[0][campo]), _to_db_decimal(actual)
                        if nuevo is None or (campo == "TNA inicial" and de_a3[0]["Tasa"] == "Variable"):
                            continue
                        tolerancia = Decimal(1) if columna == "plazo_meses" else abs(nuevo) * Decimal("0.0001")
                        if viejo is None or abs(nuevo - viejo) > tolerancia:
                            if columna == "monto_nominal" and not de_a3[0].get("Monto confirmado"):
                                log(f"  ! Revisar monto: cargado {viejo}, A3 {nuevo}, sin aviso que lo confirme | {nombre_sql} | {serie} | {fecha}")
                                continue
                            cambios[columna] = nuevo
                            log(f"  ~ {'' if escribir else '[sin escribir] '}{campo} corregido: {viejo} -> {nuevo} | "
                                f"{nombre_sql} | {serie} | {fecha}")
                    if tiene_forma_societaria(nombre_a3) and not tiene_forma_societaria(nombre_sql):
                        log(f"  ~ {'' if escribir else '[sin escribir] '}Emisor actualizado: {nombre_sql} -> {nombre_a3} | {serie} | {fecha}")
                        cambios["sociedad"] = nombre_a3
                    if cambios and escribir:
                        if "monto_nominal" in cambios:
                            cambios["mm_usd"] = None  # lo recalcula on_primaria_view
                        cur.execute(
                            f"UPDATE on_primaria SET {', '.join(f'{c} = %s' for c in cambios)}, updated_at = NOW() "
                            "WHERE ctid = %s::tid",
                            (*cambios.values(), ctid),
                        )
    finally:
        conn.close()


def completar_tna_sql(df_base: pd.DataFrame) -> int:
    """
    Completa tna_inicial en filas que ya estaban en on_primaria sin TNA (licitaciones por precio
    cargadas antes de leer el Aviso de Resultado). Nunca pisa una TNA existente.
    """
    if df_base is None or df_base.empty:
        return 0
    pendientes = []
    for _, r in df_base.iterrows():
        tna = _to_db_decimal(r.get("TNA inicial"))
        if tna is None:
            continue
        fecha, sociedad, serie, moneda = _clave_natural(
            r["Fecha de Emisión y Liquidación"], r["Sociedad"], r["Serie/Clase"], r["Moneda"]
        )
        pendientes.append((tna, fecha, sociedad, serie, moneda))
    if not pendientes:
        return 0
    if DRY_RUN or not SQL_UPDATE_ENABLED:
        log(f"SQL on_primaria: {len(pendientes)} filas existentes podrían completar TNA (sin escribir: DRY_RUN/SQL_UPDATE_ENABLED).")
        return 0

    conn = connect_db_sql()
    actualizadas = 0
    try:
        with conn:
            with conn.cursor() as cur:
                for tna, fecha, sociedad, serie, moneda in pendientes:
                    cur.execute(
                        """
                        UPDATE on_primaria
                        SET tna_inicial = %s, updated_at = NOW()
                        WHERE fecha_emision_liquidacion = %s
                          AND UPPER(BTRIM(sociedad)) = %s
                          AND UPPER(BTRIM(COALESCE(serie_clase, ''))) = %s
                          AND UPPER(BTRIM(moneda)) = %s
                          AND tna_inicial IS NULL
                        """,
                        (tna, fecha, sociedad, serie, moneda),
                    )
                    if cur.rowcount:
                        actualizadas += cur.rowcount
                        log(f"  ~ TNA completada desde aviso de resultado: {fecha} | {sociedad} | {serie} | {tna}")
        log(f"SQL on_primaria: TNA completada en filas existentes: {actualizadas}")
        return actualizadas
    finally:
        conn.close()


def ultima_liquidacion_sql():
    conn = connect_db_sql()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT MAX(fecha_emision_liquidacion) FROM on_primaria")
            return cur.fetchone()[0]
    finally:
        conn.close()


def claves_existentes_sql(desde: date) -> dict:
    """Emisiones ya cargadas: clave -> (nombre del emisor tal como está en SQL, monto)."""
    conn = connect_db_sql()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT fecha_emision_liquidacion, sociedad, serie_clase, moneda, monto_nominal
                FROM on_primaria
                WHERE fecha_emision_liquidacion >= %s
                """,
                (desde,),
            )
            return {_clave_emision(*r[:4]): (r[1], _to_db_decimal(r[4])) for r in cur.fetchall()}
    finally:
        conn.close()


def upsert_on_primaria_sql(df_base: pd.DataFrame, source_file: str = "a3_on_corporativas.xlsx") -> int:
    """
    Inserta en SQL las mismas filas nuevas que se insertan en el Excel.

    COM3500, tasa_base y MM USD pueden ir NULL: on_primaria_view los completa desde
    on_primaria_variables_mercado, que actualiza el otro modifier.
    """
    if df_base is None or df_base.empty:
        log("SQL on_primaria: df_base vacío. No hay nada para upsert.")
        return 0

    rows = []
    for idx, r in df_base.reset_index(drop=True).iterrows():
        values = {
            "fecha_colocacion": _to_db_date(r.get("Fecha Colocación")),
            "fecha_emision_liquidacion": _to_db_date(r.get("Fecha de Emisión y Liquidación")),
            "sociedad": _db_text(r.get("Sociedad")),
            "serie_clase": _db_text(r.get("Serie/Clase")),
            "moneda": _db_text(r.get("Moneda")),
            "monto_nominal": _to_db_decimal(r.get("Monto nominal (moneda emisión)")),
            "regimen_emision": _db_text(r.get("Régimen de emisión")),
            "tasa": _db_text(r.get("Tasa")),
            "tipo_tasa": _db_text(r.get("Tipo de Tasa")),
            "tasa_base": _to_db_decimal(r.get("Tasa Base")),
            "precio_corte": _to_db_decimal(r.get("Precio de corte")),
            "tna_inicial": _to_db_decimal(r.get("TNA inicial")),
            "plazo_meses": _to_db_decimal(r.get("Plazo (meses)")),
            "margen": _to_db_decimal(r.get("Margen")),
            "com3500": None,
            "mm_usd": None,
            "source_file": source_file,
            "source_row": None,
        }

        if values["fecha_colocacion"] is None or not values["sociedad"] or not values["moneda"]:
            log(f"SQL on_primaria: omito fila transformada {idx + 1} por faltar fecha/sociedad/moneda.")
            continue

        values["source_hash"] = _make_source_hash(values)
        rows.append(values)

    if not rows:
        log("SQL on_primaria: no quedaron filas válidas para upsert.")
        return 0

    cols = [
        "fecha_colocacion", "fecha_emision_liquidacion", "sociedad", "serie_clase", "moneda",
        "monto_nominal", "regimen_emision", "tasa", "tipo_tasa", "tasa_base", "precio_corte",
        "tna_inicial", "plazo_meses", "margen", "com3500", "mm_usd", "source_hash",
        "source_file", "source_row",
    ]
    data = [tuple(row.get(c) for c in cols) for row in rows]
    update_cols = [c for c in cols if c != "source_hash"]
    set_clause = ",\n            ".join(f"{c} = EXCLUDED.{c}" for c in update_cols)

    sql = f"""
        INSERT INTO on_primaria ({", ".join(cols)})
        VALUES %s
        ON CONFLICT (source_hash) DO UPDATE SET
            {set_clause},
            updated_at = NOW()
    """

    conn = connect_db_sql()
    try:
        ensure_on_primaria_schema(conn)
        from psycopg2.extras import execute_values
        with conn:
            with conn.cursor() as cur:
                execute_values(cur, sql, data, page_size=1000)
        log(f"SQL on_primaria: UPSERT ejecutado OK. Filas: {len(rows):,}")
        return len(rows)
    finally:
        conn.close()

# ============================================================
# HELPERS
# ============================================================

def normalizar_texto(x) -> str:
    if x is None:
        return ""

    try:
        if pd.isna(x):
            return ""
    except Exception:
        pass

    s = str(x).strip()
    s = re.sub(r"\s+", " ", s)
    return s


def texto_upper(x) -> str:
    return normalizar_texto(x).upper()


def parse_fecha_a3(x):
    s = normalizar_texto(x)

    if not s or s.startswith("0001-01-01"):
        return pd.NaT

    dt = pd.to_datetime(s, errors="coerce")

    if pd.isna(dt):
        return pd.NaT

    return dt.normalize()


def parse_fecha_excel(x):
    if x is None:
        return pd.NaT

    if isinstance(x, datetime):
        return pd.Timestamp(x).normalize()

    s = str(x).strip()
    if not s:
        return pd.NaT

    dt = pd.to_datetime(s, errors="coerce", dayfirst=True)

    if pd.isna(dt):
        dt = pd.to_datetime(s, errors="coerce", dayfirst=False)

    if pd.isna(dt):
        return pd.NaT

    return dt.normalize()


def numero_para_excel(x):
    if x is None:
        return None

    try:
        if pd.isna(x):
            return None
    except Exception:
        pass

    try:
        return float(x)
    except Exception:
        return None


def pct_a_decimal(pct):
    """
    Excel guarda porcentajes como decimal:
        100%  -> 1
        5.25% -> 0.0525
    """
    if pct is None or pct == "":
        return None

    try:
        if pd.isna(pct):
            return None
    except Exception:
        pass

    try:
        val = float(pct)
    except Exception:
        return None

    if not math.isfinite(val):
        return None

    return val / 100.0


def parse_numero_es_ar(token: str, contexto: str = ""):
    """
    Parser robusto para valores A3.

    Casos:
        5.25       -> 5.25
        2,99       -> 2.99
        981.50     -> 981.50
        1.016.66   -> 1016.66
        1.071      -> 1071 si es precio por VN 1.000
        0.977275   -> 0.977275
    """
    s = normalizar_texto(token)
    if not s:
        return None

    s = re.sub(r"[^\d,.\-+]", "", s)

    if not s or s in {".", ",", "-", "+"}:
        return None

    contexto = contexto.lower()

    if "." in s and "," in s:
        last_dot = s.rfind(".")
        last_comma = s.rfind(",")

        if last_comma > last_dot:
            s2 = s.replace(".", "").replace(",", ".")
        else:
            s2 = s.replace(",", "")

        try:
            return float(s2)
        except Exception:
            return None

    if "," in s and "." not in s:
        parts = s.split(",")

        if len(parts) == 2 and len(parts[1]) == 3 and contexto == "precio_por_1000":
            s2 = "".join(parts)
        else:
            s2 = s.replace(",", ".")

        try:
            return float(s2)
        except Exception:
            return None

    if "." in s and "," not in s:
        parts = s.split(".")

        if len(parts) > 2:
            s2 = "".join(parts[:-1]) + "." + parts[-1]
            try:
                return float(s2)
            except Exception:
                return None

        entero, dec = parts[0], parts[1]

        if entero in {"0", "-0", "+0"}:
            try:
                return float(s)
            except Exception:
                return None

        if contexto == "precio_por_1000" and len(dec) == 3 and abs(float(entero)) < 10:
            try:
                return float(entero + dec)
            except Exception:
                return None

        try:
            return float(s)
        except Exception:
            return None

    try:
        return float(s)
    except Exception:
        return None


def extraer_numeros(texto: str, contexto: str = "") -> list[float]:
    s = normalizar_texto(texto)

    if not s:
        return []

    tokens = re.findall(r"[-+]?\d[\d.,]*", s)
    nums = []

    for tok in tokens:
        n = parse_numero_es_ar(tok, contexto=contexto)
        if n is not None:
            nums.append(n)

    return nums


# ============================================================
# PARSERS FINANCIEROS
# ============================================================

def valor_corte_contiene_precio(valor_corte: str, variable_licitar: str) -> bool:
    vc = texto_upper(valor_corte)
    vl = texto_upper(variable_licitar)
    return "PRECIO" in vc or "PRECIO" in vl


def valor_corte_contiene_tasa(valor_corte: str, variable_licitar: str) -> bool:
    vc = texto_upper(valor_corte)
    vl = texto_upper(variable_licitar)
    return "TASA" in vc or vl in {"TASA", "TEM"}


def valor_corte_contiene_margen(valor_corte: str, variable_licitar: str) -> bool:
    vc = texto_upper(valor_corte)
    vl = texto_upper(variable_licitar)
    return "MARGEN" in vc or "MARGEN" in vl


def calcular_precio_corte_pct(valor_corte: str, variable_licitar: str):
    """
    Devuelve precio de corte en puntos porcentuales:
        Licita por tasa/margen sin precio explícito -> 100
        USD 981.50 por cada VN 1000 -> 98.15
        USD 1016.66 por cada VN 1000 -> 101.666
        $ 1.071 por cada VN 1000 -> 107.1
        0.977275 -> 97.7275
    """
    vc = texto_upper(valor_corte)
    vl = texto_upper(variable_licitar)

    if "DESIERTA" in vc:
        return ""

    if not valor_corte_contiene_precio(vc, vl):
        return 100.0

    contexto = "precio_por_1000" if "CADA VNO" in vc or "VN 1.000" in vc or "VNO" in vc else "precio"
    nums = extraer_numeros(valor_corte, contexto=contexto)

    if not nums:
        return ""

    n = nums[-1]

    if contexto == "precio_por_1000":
        return n / 10.0

    if 0 < n <= 2:
        return n * 100.0

    if 2 < n <= 300:
        return n

    return n


def calcular_tna_inicial_pct(valor_corte: str, variable_licitar: str):
    """
    Para tasa fija, devuelve TNA inicial en puntos porcentuales.
    Para margen, devuelve vacío porque se calcula después como Tasa Base + Margen.
    """
    vc = texto_upper(valor_corte)
    vl = texto_upper(variable_licitar)

    if "DESIERTA" in vc:
        return ""

    if valor_corte_contiene_margen(vc, vl):
        return ""

    if not valor_corte_contiene_tasa(vc, vl):
        return ""

    nums = extraer_numeros(valor_corte, contexto="tasa")

    if not nums:
        return ""

    return nums[-1]


def calcular_margen_pct(valor_corte: str, variable_licitar: str):
    vc = texto_upper(valor_corte)
    vl = texto_upper(variable_licitar)

    if "DESIERTA" in vc:
        return ""

    if not valor_corte_contiene_margen(vc, vl):
        return ""

    nums = extraer_numeros(valor_corte, contexto="tasa")

    if not nums:
        return ""

    return nums[-1]


def moneda_base(moneda: str) -> str:
    m = texto_upper(moneda)

    if "UVA" in m:
        return "UVA"

    if "USD LINK" in m or "DOLAR LINK" in m or "DÓLAR LINK" in m:
        return "Dólar Linked"

    if m == "USD" or "DOLAR" in m or "DÓLAR" in m:
        return "USD"

    if "ARS" in m or "PESO" in m or m == "$":
        return "$"

    return normalizar_texto(moneda)


def regimen_emision_base(tipo: str) -> str:
    t = normalizar_texto(tipo)
    t = re.sub(r"^\s*Privada\s*-\s*", "", t, flags=re.IGNORECASE)
    t = re.sub(r"^\s*Pública\s*-\s*", "", t, flags=re.IGNORECASE)
    return t.strip()


# ============================================================
# FORMATO DE TEXTO
# ============================================================

def formatear_serie_clase(texto: str) -> str:
    """
    Convierte:
        CLASE 32 SERIE I -> Clase 32 Serie I
        SERIE I -> Serie I
        CLASE XXIV -> Clase XXIV
        Clase 5 -> Clase 5
    """
    s = normalizar_texto(texto)

    if not s:
        return ""

    partes = s.split()
    salida = []

    for p in partes:
        up = p.upper()

        if up == "CLASE":
            salida.append("Clase")
        elif up == "SERIE":
            salida.append("Serie")
        else:
            salida.append(up)

    return " ".join(salida)


def extraer_serie_clase(titulo: str) -> str:
    """
    Toma todo lo que viene desde la primera aparición de CLASE o SERIE hasta la derecha.
    """
    t_original = normalizar_texto(titulo)
    t_upper = t_original.upper()

    posiciones = []
    for palabra in ["CLASE", "SERIE"]:
        m = re.search(rf"\b{palabra}\b", t_upper)
        if m:
            posiciones.append(m.start())

    if not posiciones:
        return t_original

    pos = min(posiciones)
    serie = t_original[pos:].strip()

    return formatear_serie_clase(serie)


def formatear_token_sociedad(token: str, idx: int) -> str:
    """
    Formatea una palabra del nombre de la sociedad.
    Conserva siglas y formas societarias.
    """
    if not token:
        return ""

    token = token.strip()
    up = token.upper()

    conectores_minuscula = {
        "DE", "DEL", "LA", "LAS", "LOS", "Y", "E", "EN", "EL", "DA", "DO", "DOS", "DAS"
    }

    siglas_mantener = {
        "S.A.", "S.A", "SA",
        "S.A.U.", "S.A.U", "SAU",
        "S.R.L.", "S.R.L", "SRL",
        "S.G.R.", "S.G.R", "SGR",
        "S.C.A.", "S.C.A", "SCA",
        "S.A.I.C.", "S.A.I.C", "SAIC",
        "S.A.I.C.F.I.A.", "S.A.I.C.F.I.A", "SAICFIA",
        "B.V.", "B.V", "BV",
        "LLC", "INC", "PLC",
        "ON", "VCP", "PYME", "CNV",
        "YPF", "PAMPA", "ICBC", "BBVA", "HSBC", "CMA", "CGC",
        "YPF.", "ICBC.", "BBVA.",
    }

    equivalencias = {
        "SA": "S.A.",
        "S.A": "S.A.",
        "S.A.": "S.A.",
        "SAU": "S.A.U.",
        "S.A.U": "S.A.U.",
        "S.A.U.": "S.A.U.",
        "SRL": "S.R.L.",
        "S.R.L": "S.R.L.",
        "S.R.L.": "S.R.L.",
        "SGR": "S.G.R.",
        "S.G.R": "S.G.R.",
        "S.G.R.": "S.G.R.",
        "SCA": "S.C.A.",
        "S.C.A": "S.C.A.",
        "S.C.A.": "S.C.A.",
        "SAIC": "S.A.I.C.",
        "S.A.I.C": "S.A.I.C.",
        "S.A.I.C.": "S.A.I.C.",
        "SAICFIA": "S.A.I.C.F.I.A.",
        "S.A.I.C.F.I.A": "S.A.I.C.F.I.A.",
        "S.A.I.C.F.I.A.": "S.A.I.C.F.I.A.",
        "BV": "B.V.",
        "B.V": "B.V.",
        "B.V.": "B.V.",
    }

    # Si viene con puntuación final tipo coma, separamos y reponemos.
    sufijo = ""
    while up and up[-1] in [",", ";", ":"]:
        sufijo = up[-1] + sufijo
        token = token[:-1]
        up = token.upper()

    if up in equivalencias:
        return equivalencias[up] + sufijo

    if up in siglas_mantener:
        return up + sufijo

    if idx > 0 and up in conectores_minuscula:
        return up.lower() + sufijo

    # Respeta palabras con guión.
    if "-" in token:
        partes = token.split("-")
        return "-".join(
            p[:1].upper() + p[1:].lower() if p else p
            for p in partes
        ) + sufijo

    return token[:1].upper() + token[1:].lower() + sufijo


def formatear_sociedad(nombre: str) -> str:
    """
    Convierte nombres tipo:
        BANCO DE GALICIA Y BUENOS AIRES S.A.U.
    a:
        Banco de Galicia y Buenos Aires S.A.U.

    Es deliberadamente conservador: mantiene siglas, formas societarias y conectores.
    """
    s = normalizar_texto(nombre)

    if not s:
        return ""

    # Limpieza de espacios raros.
    s = re.sub(r"\s+", " ", s).strip()

    palabras = s.split()
    salida = [formatear_token_sociedad(p, i) for i, p in enumerate(palabras)]

    resultado = " ".join(salida)

    # Correcciones puntuales usuales.
    reemplazos = {
        "Icbc": "ICBC",
        "Bbva": "BBVA",
        "Hsbc": "HSBC",
        "Ypf": "YPF",
        "Pampa": "Pampa",
        "Cgc": "CGC",
        "Sacifia": "S.A.C.I.F.I.A.",
        "Saicfia": "S.A.I.C.F.I.A.",
        "Saic": "S.A.I.C.",
        "S.a.": "S.A.",
        "S.a.u.": "S.A.U.",
        "S.r.l.": "S.R.L.",
        "S.g.r.": "S.G.R.",
        "S.c.a.": "S.C.A.",
    }

    for viejo, nuevo in reemplazos.items():
        resultado = resultado.replace(viejo, nuevo)

    return resultado


# ============================================================
# TASA / PLAZO
# ============================================================

def tasa_base_desde_texto(titulo: str, observaciones: str, variable_licitar: str, valor_corte: str = "") -> str:
    t = (
        f"{normalizar_texto(titulo)} "
        f"{normalizar_texto(observaciones)} "
        f"{normalizar_texto(variable_licitar)} "
        f"{normalizar_texto(valor_corte)}"
    ).upper()

    if "BADLAR" in t:
        return "BADLAR"

    if "TAMAR" in t:
        return "TAMAR"

    if "MARGEN" in t:
        return "TAMAR"

    if "CER" in t:
        return "CER"

    if "UVA" in t:
        return "UVA"

    if "DOLAR LINK" in t or "DÓLAR LINK" in t or "USD LINK" in t:
        return "DLK"

    return ""


def tipo_tasa_fija_variable(variable_licitar: str, valor_corte: str, tasa_base: str) -> str:
    """
    Columna H - Tasa: Fija / Variable.
    """
    vl = texto_upper(variable_licitar)
    vc = texto_upper(valor_corte)

    if "MARGEN" in vl or "MARGEN" in vc:
        return "Variable"

    if tasa_base in {"TAMAR", "BADLAR"}:
        return "Variable"

    if "TASA" in vl or "TASA" in vc or vl == "TEM":
        return "Fija"

    return ""


def tipo_tasa_base_variable(titulo: str, observaciones: str, variable_licitar: str, valor_corte: str) -> str:
    """
    Columna M - Tipo de Tasa.
    Para variables, usamos TAMAR por default salvo que diga BADLAR.
    Para fijas, usamos Fija.
    """
    texto = (
        f"{normalizar_texto(titulo)} "
        f"{normalizar_texto(observaciones)} "
        f"{normalizar_texto(variable_licitar)} "
        f"{normalizar_texto(valor_corte)}"
    ).upper()

    if "MARGEN" in texto:
        if "BADLAR" in texto:
            return "BADLAR"
        return "TAMAR"

    if "BADLAR" in texto:
        return "BADLAR"

    if "TAMAR" in texto:
        return "TAMAR"

    if "TASA" in texto:
        return "Fija"

    return ""


def plazo_meses_desde_fechas(fecha_liq, fecha_vto):
    liq = pd.to_datetime(fecha_liq, errors="coerce")
    vto = pd.to_datetime(fecha_vto, errors="coerce")

    if pd.isna(liq) or pd.isna(vto):
        return None

    if vto <= liq:
        return None

    meses_enteros = (vto.year - liq.year) * 12 + (vto.month - liq.month)
    dias_extra = vto.day - liq.day
    meses = meses_enteros + dias_extra / 30.4375

    if meses <= 0:
        return None

    return int(round(meses, 0))


# ============================================================
# TRANSFORMACIÓN
# ============================================================

def transformar_a_base(df: pd.DataFrame) -> pd.DataFrame:
    needed = [
        "fechaInicio",
        "fechaLiquidacion",
        "fechaVencimiento",
        "titulo",
        "emisor",
        "tipo",
        "moneda",
        "monto_Adjudicado",
        "variableLicitar",
        "valor_Corte",
        "observaciones",
        "tasa_aviso_resultado",
    ]

    for col in needed:
        if col not in df.columns:
            df[col] = pd.NA

    rows = []

    for _, r in df.iterrows():
        fecha_liq = parse_fecha_a3(r["fechaLiquidacion"])
        fecha_vto = parse_fecha_a3(r["fechaVencimiento"])

        # Regla de negocio: la fecha principal de las emisiones es siempre la
        # fecha de emisión y liquidación. fechaInicio queda disponible en el
        # archivo A3 crudo como fecha de la rueda/subasta.
        fecha_colocacion = fecha_liq

        titulo = normalizar_texto(r["titulo"])
        emisor = normalizar_texto(r["emisor"])
        variable = normalizar_texto(r["variableLicitar"])
        valor_corte = normalizar_texto(r["valor_Corte"])
        observaciones = normalizar_texto(r["observaciones"])

        tasa_base_detectada = tasa_base_desde_texto(
            titulo=titulo,
            observaciones=observaciones,
            variable_licitar=variable,
            valor_corte=valor_corte,
        )

        tasa_fija_variable = tipo_tasa_fija_variable(
            variable_licitar=variable,
            valor_corte=valor_corte,
            tasa_base=tasa_base_detectada,
        )

        tipo_tasa_base = tipo_tasa_base_variable(
            titulo=titulo,
            observaciones=observaciones,
            variable_licitar=variable,
            valor_corte=valor_corte,
        )

        precio_corte_pct = calcular_precio_corte_pct(valor_corte, variable)
        tna_inicial_pct = calcular_tna_inicial_pct(valor_corte, variable)
        margen_pct = calcular_margen_pct(valor_corte, variable)

        # Licitación por precio: valor_Corte no trae la tasa; se usa la del Aviso de Resultado.
        if tna_inicial_pct in ("", None) and tasa_fija_variable != "Variable":
            tasa_aviso = pd.to_numeric(r.get("tasa_aviso_resultado"), errors="coerce")
            if pd.notna(tasa_aviso):
                tna_inicial_pct = float(tasa_aviso)
        plazo_meses = plazo_meses_desde_fechas(fecha_liq, fecha_vto)

        if tasa_fija_variable == "Variable":
            tna_inicial_valor = None
            tasa_base_valor = None
            if not tipo_tasa_base:
                tipo_tasa_base = "TAMAR"
        else:
            tna_inicial_valor = pct_a_decimal(tna_inicial_pct)
            tasa_base_valor = None

        rows.append({
            "Fecha Colocación": fecha_colocacion,
            "Fecha de Emisión y Liquidación": fecha_liq,
            "Sociedad": formatear_sociedad(emisor),
            "Serie/Clase": extraer_serie_clase(titulo),
            "Moneda": moneda_base(r["moneda"]),
            "Monto nominal (moneda emisión)": numero_para_excel(r["monto_Adjudicado"]),
            "Régimen de emisión": regimen_emision_base(r["tipo"]),
            "Tasa": tasa_fija_variable,
            "Precio de corte": pct_a_decimal(precio_corte_pct),
            "TNA inicial": tna_inicial_valor,
            "Plazo (meses)": plazo_meses,
            "Tasa Base": tasa_base_valor,
            "Tipo de Tasa": tipo_tasa_base,
            "Margen": pct_a_decimal(margen_pct),
        })

    columnas = [
        "Fecha Colocación",
        "Fecha de Emisión y Liquidación",
        "Sociedad",
        "Serie/Clase",
        "Moneda",
        "Monto nominal (moneda emisión)",
        "Régimen de emisión",
        "Tasa",
        "Precio de corte",
        "TNA inicial",
        "Plazo (meses)",
        "Tasa Base",
        "Tipo de Tasa",
        "Margen",
    ]

    return pd.DataFrame(rows)[columnas]


# ============================================================
# EXCEL WRITE
# ============================================================

def ultima_fila_real_ws(ws) -> int:
    ultima = 1

    for row in range(2, ws.max_row + 1):
        a = ws.cell(row=row, column=1).value
        b = ws.cell(row=row, column=2).value
        c = ws.cell(row=row, column=3).value

        if a not in [None, ""] or b not in [None, ""] or c not in [None, ""]:
            ultima = row

    return ultima


def ultima_fecha_liquidacion_ws(ws, ultima_fila: int):
    fechas = []

    for row in range(2, ultima_fila + 1):
        val = ws.cell(row=row, column=2).value
        dt = parse_fecha_excel(val)

        if not pd.isna(dt):
            fechas.append(dt)

    if not fechas:
        return pd.NaT

    return max(fechas)


def copiar_estilo_celda(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)


def traducir_formula(formula: str, origen: str, destino: str):
    try:
        return Translator(formula, origin=origen).translate_formula(destino)
    except Exception:
        return formula


def aplicar_alineacion_nuevas_filas(ws, fila_inicio: int, fila_fin: int) -> None:
    """
    Ajusta estética de filas nuevas.
    """
    for row in range(fila_inicio, fila_fin + 1):
        # Fechas centradas.
        for col in [1, 2]:
            ws.cell(row=row, column=col).alignment = Alignment(horizontal="center", vertical="center")

        # Sociedad alineada a izquierda, como la base vieja.
        ws.cell(row=row, column=3).alignment = Alignment(horizontal="left", vertical="center")

        # Serie/Clase centrada.
        ws.cell(row=row, column=4).alignment = Alignment(horizontal="center", vertical="center")

        # Moneda / Monto / Régimen.
        for col in [5, 6, 7]:
            ws.cell(row=row, column=col).alignment = Alignment(horizontal="center", vertical="center")

        # Tasa, precio, TNA, plazo, tasa base, tipo tasa, margen.
        for col in [8, 9, 10, 11, 12, 13, 14]:
            ws.cell(row=row, column=col).alignment = Alignment(horizontal="center", vertical="center")

        # COM3500 y MM USD.
        for col in [15, 16]:
            ws.cell(row=row, column=col).alignment = Alignment(horizontal="center", vertical="center")


def insertar_en_workbook(xlsx_path: Path, df_base: pd.DataFrame) -> None:
    wb = load_workbook(xlsx_path)

    if WORKSHEET_NAME not in wb.sheetnames:
        raise ValueError(f"No existe la hoja {WORKSHEET_NAME} en el archivo.")

    ws = wb[WORKSHEET_NAME]

    ultima_fila = ultima_fila_real_ws(ws)
    log(f"Última fila real en BASE: {ultima_fila}")

    fila_inicio = ultima_fila + 1
    fila_fin = fila_inicio + len(df_base) - 1

    log(f"Insertando filas: {len(df_base)}")
    log(f"Rango destino: A{fila_inicio}:N{fila_fin}")

    for i, row_data in enumerate(df_base.itertuples(index=False), start=fila_inicio):
        # Copia formato A:P desde última fila real.
        for col in range(1, 17):
            src = ws.cell(row=ultima_fila, column=col)
            dst = ws.cell(row=i, column=col)
            copiar_estilo_celda(src, dst)

        # Valores A:N.
        values = list(row_data)
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=i, column=col_idx)
            cell.value = value

        # Si la tasa es variable:
        # L = fórmula de tasa base.
        # M = TAMAR/BADLAR.
        # J = L + N.
        tasa_col_h = ws.cell(row=i, column=8).value
        tipo_tasa_col_m = ws.cell(row=i, column=13).value

        if str(tasa_col_h).strip().upper() == "VARIABLE":
            if not tipo_tasa_col_m:
                ws.cell(row=i, column=13).value = "TAMAR"

            ws.cell(row=i, column=12).value = (
                f'=+SI(M{i}="BADLAR",'
                f'BUSCARV(BASE!B{i},VARIABLES!$A:$B,2,FALSO)/100,'
                f'BUSCARV(BASE!B{i},VARIABLES!$D:$E,2,FALSO)/100)'
            )

            ws.cell(row=i, column=10).value = f"=L{i}+N{i}"

        else:
            ws.cell(row=i, column=12).value = ""

        # Fórmulas O:P desde última fila real, traducidas a la nueva fila.
        for col in range(15, 17):
            src = ws.cell(row=ultima_fila, column=col)
            dst = ws.cell(row=i, column=col)

            if isinstance(src.value, str) and src.value.startswith("="):
                dst.value = traducir_formula(src.value, src.coordinate, dst.coordinate)
            else:
                dst.value = src.value

    # Formatos explícitos.
    for row in range(fila_inicio, fila_fin + 1):
        ws.cell(row=row, column=1).number_format = "dd/mm/yyyy"
        ws.cell(row=row, column=2).number_format = "dd/mm/yyyy"
        ws.cell(row=row, column=6).number_format = '#,##0'
        ws.cell(row=row, column=9).number_format = "0.00%"
        ws.cell(row=row, column=10).number_format = "0.00%"
        ws.cell(row=row, column=12).number_format = "0.00%"
        ws.cell(row=row, column=14).number_format = "0.00%"

    aplicar_alineacion_nuevas_filas(ws, fila_inicio, fila_fin)

    wb.save(LOCAL_UPDATED_FILE)
    log(f"Workbook actualizado guardado en: {LOCAL_UPDATED_FILE}")


# ============================================================
# MODO SÓLO SQL
# ============================================================

def actualizar_solo_sql(df_a3: pd.DataFrame) -> int:
    if ON_SQL_DESDE:
        desde = pd.Timestamp(ON_SQL_DESDE).normalize()
        log(f"ON_SQL_DESDE forzado: {desde.strftime('%Y-%m-%d')}")
    else:
        ultima = ultima_liquidacion_sql()
        if ultima is None:
            raise RuntimeError("on_primaria está vacía. Definí ON_SQL_DESDE para la carga inicial.")
        desde = pd.Timestamp(ultima).normalize() - pd.Timedelta(days=ON_SQL_DIAS_MARGEN)
        log(f"Última Fecha de Emisión y Liquidación en SQL: {pd.Timestamp(ultima).strftime('%Y-%m-%d')}")
        log(f"Reproceso desde: {desde.strftime('%Y-%m-%d')} ({ON_SQL_DIAS_MARGEN} días de margen)")

    recientes = df_a3[
        df_a3["fechaLiquidacion_dt"] >= pd.Timestamp.now().normalize() - pd.Timedelta(days=ON_SQL_DIAS_CONCILIACION)
    ].copy()
    marca = lambda df, col: df.get(col, pd.Series(False, index=df.index)).map(lambda x: str(x).lower() in {"true", "1", "1.0"}).astype(bool)
    recientes = recientes[~marca(recientes, "monto_dudoso")].copy()
    try:
        log(f"SQL on_primaria: filas duplicadas archivadas: {archivar_duplicados_sql()}")
        if not recientes.empty:
            base = transformar_a_base(recientes)
            base["Monto confirmado"] = list(marca(recientes, "monto_confirmado"))
            conciliar_con_a3_sql(quitar_repetidas_a3(base))
    except Exception as e:  # la limpieza no frena la carga de emisiones nuevas
        log(f"No se pudieron limpiar duplicados o conciliar con A3: {e!r}")

    df_nuevo = df_a3[df_a3["fechaLiquidacion_dt"] >= desde].copy()
    espera = marca(df_nuevo, "monto_dudoso") & (
        df_nuevo["fechaLiquidacion_dt"] >= pd.Timestamp.now().normalize() - pd.Timedelta(days=ON_SQL_DIAS_ESPERA_MONTO)
    )
    for titulo in df_nuevo.loc[espera, "titulo"]:
        log(f"  ! En espera del Aviso de Resultado por monto en duda: {titulo}")
    df_nuevo = df_nuevo[~espera].sort_values(
        by=["fechaLiquidacion_dt", "fechaInicio_dt", "emisor", "titulo"],
        ascending=[True, True, True, True],
        na_position="last",
    ).reset_index(drop=True)

    if df_nuevo.empty:
        log("No hay filas de A3 en la ventana. Proceso finalizado OK.")
        return 0

    df_base = quitar_repetidas_a3(transformar_a_base(df_nuevo))

    existentes = claves_existentes_sql(desde.date())
    claves = [_clave_fila(r) for _, r in df_base.iterrows()]
    # Mismo título con el emisor escrito de otra forma: misma fecha, clase, moneda y monto, y un nombre contenido en el otro.
    for i, (clave, (_, r)) in enumerate(zip(claves, df_base.iterrows())):
        if clave in existentes:
            continue
        monto = _to_db_decimal(r["Monto nominal (moneda emisión)"])
        for otra, (nombre, monto_sql) in existentes.items():
            if (otra[0], *otra[2:]) == (clave[0], *clave[2:]) and monto_sql == monto and mismo_emisor_con_otro_nombre(nombre, r["Sociedad"]):
                log(f"  = Ya cargada con otro nombre: {r['Sociedad']} es {nombre} | {clave[2]} | {clave[0]}")
                claves[i] = otra
                break
    ya_cargadas = pd.Series([k in existentes for k in claves], index=df_base.index)
    # completar_tna_sql busca por nombre: se usa el que está en SQL, que puede diferir en la forma societaria.
    df_base["Sociedad"] = [existentes.get(k, (n,))[0] for k, n in zip(claves, df_base["Sociedad"])]
    log(f"Filas A3 en ventana: {len(df_base)} | ya en SQL: {int(ya_cargadas.sum())} | nuevas: {int((~ya_cargadas).sum())}")
    completar_tna_sql(df_base[ya_cargadas])
    df_base = df_base[~ya_cargadas].reset_index(drop=True)

    for _, r in df_base.iterrows():
        log(
            f"  + {r['Fecha de Emisión y Liquidación']:%Y-%m-%d} | {r['Sociedad']} | {r['Serie/Clase']} | "
            f"{r['Moneda']} | {r['Monto nominal (moneda emisión)']}"
        )

    if df_base.empty:
        log("No hay emisiones nuevas para SQL. Proceso finalizado OK.")
        return 0

    PREVIEW_FILE.parent.mkdir(parents=True, exist_ok=True)
    df_base.to_excel(PREVIEW_FILE, index=False)
    log(f"Preview generado: {PREVIEW_FILE}")

    if DRY_RUN:
        log("DRY_RUN=True. No se escribió nada en SQL.")
        return 0

    if not SQL_UPDATE_ENABLED:
        log("SQL_UPDATE_ENABLED=False. Se saltea upsert en on_primaria.")
        return 0

    upsert_on_primaria_sql(df_base, source_file=A3_FILE.name)
    log("Proceso finalizado OK.")
    return 0


# ============================================================
# MAIN
# ============================================================

def main() -> int:
    try:
        if not A3_FILE.exists():
            raise FileNotFoundError(f"No encontré el archivo scrapeado: {A3_FILE}")

        log(f"Leyendo archivo A3: {A3_FILE}")
        df_a3 = pd.read_excel(A3_FILE)

        if SQL_UPDATE_ENABLED and not DRY_RUN:
            normalizar_fecha_liquidacion_historica_sql()

        if df_a3.empty:
            log("El archivo A3 está vacío. No hay nada para insertar.")
            return 0

        if "fechaLiquidacion" not in df_a3.columns:
            raise ValueError("El archivo A3 no tiene columna fechaLiquidacion.")

        if "valor_Corte" in df_a3.columns:
            antes = len(df_a3)
            df_a3 = df_a3[
                ~df_a3["valor_Corte"].astype(str).str.upper().str.contains("DESIERTA", na=False)
            ].copy()
            log(f"Filas descartadas por DESIERTA: {antes - len(df_a3)}")

        if "monto_Adjudicado" in df_a3.columns:
            antes = len(df_a3)
            df_a3["monto_Adjudicado_num"] = pd.to_numeric(df_a3["monto_Adjudicado"], errors="coerce")
            df_a3 = df_a3[df_a3["monto_Adjudicado_num"].fillna(0) > 0].copy()
            log(f"Filas descartadas por monto_Adjudicado <= 0: {antes - len(df_a3)}")

        df_a3["fechaLiquidacion_dt"] = df_a3["fechaLiquidacion"].apply(parse_fecha_a3)

        if "fechaInicio" in df_a3.columns:
            df_a3["fechaInicio_dt"] = df_a3["fechaInicio"].apply(parse_fecha_a3)
        else:
            df_a3["fechaInicio_dt"] = pd.NaT

        if not EXCEL_UPDATE_ENABLED:
            log("EXCEL_UPDATE_ENABLED=False. Sólo se actualiza SQL on_primaria (no se toca Drive).")
            return actualizar_solo_sql(df_a3)

        service = conectar_drive()

        descargar_xlsx_drive(service, DRIVE_FILE_ID, LOCAL_DOWNLOAD_FILE)
        shutil.copy2(LOCAL_DOWNLOAD_FILE, LOCAL_BACKUP_FILE)
        log(f"Backup local creado: {LOCAL_BACKUP_FILE}")

        wb_check = load_workbook(LOCAL_DOWNLOAD_FILE, data_only=False)
        ws_check = wb_check[WORKSHEET_NAME]

        ultima_fila = ultima_fila_real_ws(ws_check)
        ultima_fecha = ultima_fecha_liquidacion_ws(ws_check, ultima_fila)

        if pd.isna(ultima_fecha):
            log("No encontré última fecha válida en BASE. Se insertará todo.")
            df_nuevo = df_a3.copy()
        else:
            log(f"Última Fecha de Emisión y Liquidación en BASE: {ultima_fecha.strftime('%Y-%m-%d')}")
            df_nuevo = df_a3[df_a3["fechaLiquidacion_dt"] > ultima_fecha].copy()

        df_nuevo = df_nuevo.sort_values(
            by=["fechaLiquidacion_dt", "fechaInicio_dt", "emisor", "titulo"],
            ascending=[True, True, True, True],
            na_position="last",
        ).reset_index(drop=True)

        if df_nuevo.empty:
            log("No hay filas nuevas para insertar. Proceso finalizado OK.")
            return 0

        df_base = transformar_a_base(df_nuevo)

        PREVIEW_FILE.parent.mkdir(parents=True, exist_ok=True)
        df_base.to_excel(PREVIEW_FILE, index=False)
        log(f"Preview generado: {PREVIEW_FILE}")

        if DRY_RUN:
            log("DRY_RUN=True. No se escribió nada en Drive ni en SQL.")
            return 0

        # 1) Primero genero el Excel actualizado localmente.
        insertar_en_workbook(LOCAL_DOWNLOAD_FILE, df_base)

        # 2) Después actualizo SQL ANTES de subir a Drive.
        #    Si SQL falla, no subimos el Excel: así el próximo run puede reintentar todo sin perder filas.
        if SQL_UPDATE_ENABLED:
            upsert_on_primaria_sql(df_base, source_file=A3_FILE.name)
        else:
            log("SQL_UPDATE_ENABLED=False. Se saltea upsert en on_primaria.")

        # 3) Último paso: subir Excel a Drive.
        subir_xlsx_drive(service, DRIVE_FILE_ID, LOCAL_UPDATED_FILE)

        log("Proceso finalizado OK.")
        return 0

    except Exception as e:
        log(f"ERROR: {repr(e)}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
