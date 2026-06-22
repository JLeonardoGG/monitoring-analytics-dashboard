from __future__ import annotations

import warnings

warnings.filterwarnings("ignore", category=DeprecationWarning)
warnings.filterwarnings("ignore", message=".*extension is not supported.*")
warnings.filterwarnings("ignore", message=".*Conditional Formatting extension is not supported.*")

import cgi
import hashlib
import json
import math
import os
import re
import shutil
import sqlite3
import sys
import time
import uuid
from collections import defaultdict
from datetime import datetime
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo


ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
UPLOAD_DIR = DATA_DIR / "uploads"
OUTPUT_DIR = ROOT / "outputs" / "app_exports"
STATIC_DIR = ROOT / "static"
DB_PATH = DATA_DIR / "monitoring.sqlite"
PREVIEW_CACHE: dict[str, dict] = {}


ORIGINAL_HEADERS = [
    "NOMBRE MONITORISTA",
    "CARGO",
    "TURNO",
    "ESTATUS",
    "SEGUIMIENTOS TOTALES POR TRIMESTRE",
    "INCIDENCIAS TOTALES POR TRIMESTRE",
]

BD_ALIASES = {
    "periodo": ["PERIODO", "PERIOD"],
    "trimestre": ["TRIMESTRE", "PERIODOKEY", "PERIODOCLAVE"],
    "analista": ["ANALISTA", "NOMBREMONITORISTA", "MONITORISTA", "NOMBRE"],
    "cargo": ["CARGO", "PUESTO"],
    "turno": ["TURNO"],
    "estado": ["ESTADO", "ESTATUS", "ESTATUSORIGINAL"],
    "total_seguimientos": ["TOTALSEGUIMIENTOS", "SEGUIMIENTOS", "SEGUIMIENTOSTOTALESPORTRIMESTRE"],
    "total_incidencias": ["TOTALINCIDENCIAS", "INCIDENCIAS", "INCIDENCIASTOTALESPORTRIMESTRE"],
    "calls": ["CALLS", "LLAMADAS"],
    "leads": ["LEADS"],
    "horas_conectado": ["HORASCONECTADO", "LOGINHORAS", "HORASCONECTADAS"],
    "login_segundos": ["LOGINSEGUNDOS", "LOGINTIMESEGUNDOS"],
    "talk_horas": ["TALKHORAS"],
    "talk_segundos": ["TALKSEGUNDOS"],
    "wait_horas": ["WAITHORAS"],
    "wait_segundos": ["WAITSEGUNDOS"],
    "pause_horas": ["PAUSEHORAS"],
    "pause_segundos": ["PAUSESEGUNDOS"],
    "tmo_segundos": ["TMOSEGUNDOS", "TIEMPOPROMEDIODELLAMADA"],
    "llamadas_por_hora": ["LLAMADASPORHORA"],
    "estatus_original": ["ESTATUSORIGINAL", "ESTATUS"],
}


def ensure_dirs() -> None:
    DATA_DIR.mkdir(exist_ok=True)
    UPLOAD_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    STATIC_DIR.mkdir(exist_ok=True)


def normalize_header(value) -> str:
    text = str(value or "").strip().upper()
    replacements = str.maketrans("ÁÉÍÓÚÜÑ", "AEIOUUN")
    text = text.translate(replacements)
    return re.sub(r"[^A-Z0-9]", "", text)


def clean_text(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip())


def to_number(value) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(float(value)) else 0.0
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return 0.0


def normalize_estado(value) -> str:
    raw = clean_text(value)
    upper = normalize_header(raw)
    if "BAJA" in upper or "RETIR" in upper:
        return "Retirado"
    return "Activo"


def build_period(year: int, quarter: int) -> dict:
    labels = {1: "1er Trimestre", 2: "2do Trimestre", 3: "3er Trimestre", 4: "4to Trimestre"}
    return {
        "year": int(year),
        "quarter": int(quarter),
        "period_key": f"{int(year)}-T{int(quarter)}",
        "period_label": labels.get(int(quarter), f"T{int(quarter)}"),
    }


def period_from_sheet_name(sheet_name: str) -> dict | None:
    match = re.match(r"^(\d{4})[-_\s]?([1-4])$", sheet_name.strip(), re.I)
    if not match:
        return None
    return build_period(int(match.group(1)), int(match.group(2)))


def infer_period(raw: dict, fallback: dict | None) -> dict | None:
    text = f"{raw.get('trimestre') or ''} {raw.get('periodo') or ''}"
    match = re.search(r"(20\d{2})[-_\s]?T?([1-4])", text, re.I)
    if match:
        return build_period(int(match.group(1)), int(match.group(2)))
    norm = normalize_header(text)
    q = None
    if "1" in norm or "PRIMER" in norm:
        q = 1
    elif "2" in norm or "SEGUNDO" in norm:
        q = 2
    elif "3" in norm or "TERCER" in norm:
        q = 3
    elif "4" in norm or "CUARTO" in norm:
        q = 4
    year_match = re.search(r"20\d{2}", norm)
    if q and year_match:
        return build_period(int(year_match.group(0)), q)
    if q and fallback:
        return build_period(fallback["year"], q)
    return fallback


def record_hash(record: dict) -> str:
    text = "|".join([record["period_key"], record["analista"], record["cargo"], record["turno"]])
    return hashlib.sha1(text.encode("utf-8")).hexdigest()


def normalize_record(raw: dict, source_name: str, source_row: int) -> dict:
    period = raw["period"]
    total_seguimientos = to_number(raw.get("total_seguimientos"))
    total_incidencias = to_number(raw.get("total_incidencias"))
    horas = to_number(raw.get("horas_conectado"))
    record = {
        "source_name": source_name,
        "source_row": source_row,
        "period_key": period["period_key"],
        "period_label": period["period_label"],
        "year": period["year"],
        "quarter": period["quarter"],
        "analista": clean_text(raw.get("analista")),
        "cargo": clean_text(raw.get("cargo") or "ANALISTA").upper(),
        "turno": clean_text(raw.get("turno") or "SIN TURNO").upper(),
        "estado": normalize_estado(raw.get("estado")),
        "estatus_original": clean_text(raw.get("estatus_original") or raw.get("estado")),
        "total_seguimientos": total_seguimientos,
        "total_incidencias": total_incidencias,
        "calls": to_number(raw.get("calls")),
        "leads": to_number(raw.get("leads")),
        "horas_conectado": horas,
        "login_segundos": to_number(raw.get("login_segundos")),
        "talk_horas": to_number(raw.get("talk_horas")),
        "talk_segundos": to_number(raw.get("talk_segundos")),
        "wait_horas": to_number(raw.get("wait_horas")),
        "wait_segundos": to_number(raw.get("wait_segundos")),
        "pause_horas": to_number(raw.get("pause_horas")),
        "pause_segundos": to_number(raw.get("pause_segundos")),
        "tmo_segundos": to_number(raw.get("tmo_segundos")),
        "llamadas_por_hora": to_number(raw.get("llamadas_por_hora")),
    }
    record["efectividad"] = total_incidencias / total_seguimientos if total_seguimientos else 0
    record["productividad_hora"] = total_seguimientos / horas if horas else 0
    record["record_hash"] = record_hash(record)
    return record


def is_original_format(row: list) -> bool:
    headers = {normalize_header(value) for value in row}
    return all(normalize_header(header) in headers for header in ORIGINAL_HEADERS)


def is_bd_format(row: list) -> bool:
    headers = {normalize_header(value) for value in row}
    return "ANALISTA" in headers and any("SEGUIMIENTOS" in header for header in headers)


def find_header_row(rows: list[list]) -> int:
    for index, row in enumerate(rows[:12]):
        if is_original_format(row) or is_bd_format(row):
            return index
    return -1


def header_indexes(header_row: list) -> dict:
    normalized = [normalize_header(value) for value in header_row]
    indexes = {}
    for field, aliases in BD_ALIASES.items():
        indexes[field] = next((i for i, header in enumerate(normalized) if header in aliases), -1)
    return indexes


def get_index(row: list, index: int):
    if index < 0 or index >= len(row):
        return None
    return row[index]


def parse_workbook(file_path: Path, mappings: dict | None = None) -> dict:
    mappings = mappings or {}
    workbook = load_workbook(file_path, read_only=True, data_only=True)
    records: list[dict] = []
    errors: list[dict] = []
    for sheet_name in workbook.sheetnames:
        ws = workbook[sheet_name]
        rows = [list(row) for row in ws.iter_rows(values_only=True)]
        header_index = find_header_row(rows)
        if header_index < 0:
            continue
        header = rows[header_index]
        fallback_period = period_from_sheet_name(sheet_name)
        if is_original_format(header):
            if not fallback_period:
                errors.append({"sheetName": sheet_name, "message": "La hoja parece trimestral, pero su nombre no indica año/trimestre."})
                continue
            mapping = mappings.get(sheet_name)
            period = build_period(int(mapping["year"]), int(mapping["quarter"])) if mapping else fallback_period
            for excel_row, row in enumerate(rows[header_index + 1 :], start=header_index + 2):
                if not clean_text(row[0] if len(row) else ""):
                    break
                records.append(normalize_record(
                    {
                        "period": period,
                        "analista": get_index(row, 0),
                        "cargo": get_index(row, 1),
                        "turno": get_index(row, 2),
                        "estado": get_index(row, 3),
                        "estatus_original": get_index(row, 3),
                        "total_seguimientos": get_index(row, 4),
                        "total_incidencias": get_index(row, 5),
                        "leads": get_index(row, 6),
                        "calls": get_index(row, 7),
                        "login_segundos": get_index(row, 8),
                        "horas_conectado": get_index(row, 9),
                        "talk_segundos": get_index(row, 10),
                        "talk_horas": get_index(row, 11),
                        "wait_segundos": get_index(row, 12),
                        "wait_horas": get_index(row, 13),
                        "pause_segundos": get_index(row, 14),
                        "pause_horas": get_index(row, 15),
                        "tmo_segundos": get_index(row, 16),
                        "llamadas_por_hora": get_index(row, 17),
                    },
                    sheet_name,
                    excel_row,
                ))
            continue

        if is_bd_format(header):
            indexes = header_indexes(header)
            for excel_row, row in enumerate(rows[header_index + 1 :], start=header_index + 2):
                analista = get_index(row, indexes.get("analista", -1))
                if not clean_text(analista):
                    continue
                raw = {field: get_index(row, index) for field, index in indexes.items()}
                period = infer_period(raw, fallback_period)
                if not period:
                    errors.append({"sheetName": sheet_name, "row": excel_row, "message": "No se pudo inferir periodo."})
                    continue
                records.append(normalize_record({**raw, "analista": analista, "period": period}, sheet_name, excel_row))

    period_sources: dict[str, dict] = {}
    for record in records:
        key = f"{record['source_name']}|{record['period_key']}"
        item = period_sources.setdefault(
            key,
            {
                "sourceName": record["source_name"],
                "year": record["year"],
                "quarter": record["quarter"],
                "periodKey": record["period_key"],
                "label": record["period_label"],
                "rowCount": 0,
            },
        )
        item["rowCount"] += 1

    return {
        "records": records,
        "periodSources": sorted(period_sources.values(), key=lambda item: (item["year"], item["quarter"], item["sourceName"])),
        "errors": errors,
        "sampleRows": records[:12],
    }


def connect() -> sqlite3.Connection:
    ensure_dirs()
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    with connect() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS loads (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              filename TEXT NOT NULL,
              imported_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
              row_count INTEGER NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS periods (
              period_key TEXT PRIMARY KEY,
              label TEXT NOT NULL,
              year INTEGER NOT NULL,
              quarter INTEGER NOT NULL,
              source_name TEXT
            );
            CREATE TABLE IF NOT EXISTS records (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              load_id INTEGER NOT NULL,
              source_name TEXT,
              source_row INTEGER,
              period_key TEXT NOT NULL,
              period_label TEXT NOT NULL,
              year INTEGER NOT NULL,
              quarter INTEGER NOT NULL,
              analista TEXT NOT NULL,
              cargo TEXT NOT NULL,
              turno TEXT NOT NULL,
              estado TEXT NOT NULL,
              estatus_original TEXT,
              total_seguimientos REAL NOT NULL DEFAULT 0,
              total_incidencias REAL NOT NULL DEFAULT 0,
              calls REAL NOT NULL DEFAULT 0,
              leads REAL NOT NULL DEFAULT 0,
              horas_conectado REAL NOT NULL DEFAULT 0,
              login_segundos REAL NOT NULL DEFAULT 0,
              talk_horas REAL NOT NULL DEFAULT 0,
              talk_segundos REAL NOT NULL DEFAULT 0,
              wait_horas REAL NOT NULL DEFAULT 0,
              wait_segundos REAL NOT NULL DEFAULT 0,
              pause_horas REAL NOT NULL DEFAULT 0,
              pause_segundos REAL NOT NULL DEFAULT 0,
              tmo_segundos REAL NOT NULL DEFAULT 0,
              llamadas_por_hora REAL NOT NULL DEFAULT 0,
              efectividad REAL NOT NULL DEFAULT 0,
              productividad_hora REAL NOT NULL DEFAULT 0,
              record_hash TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_records_period ON records(period_key);
            CREATE INDEX IF NOT EXISTS idx_records_filters ON records(cargo, turno, estado);
            CREATE UNIQUE INDEX IF NOT EXISTS idx_records_unique ON records(period_key, analista, cargo, turno);
            CREATE TABLE IF NOT EXISTS settings (
              key TEXT PRIMARY KEY,
              value REAL NOT NULL
            );
            """
        )
        defaults = {
            "min_productividad": 24.0,
            "min_efectividad": 0.10,
            "max_desercion": 0.12,
            "max_pause_share": 0.55,
            "min_calls_hora": 8.0,
        }
        for key, value in defaults.items():
            conn.execute("INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)", (key, value))


def row_count() -> int:
    with connect() as conn:
        return conn.execute("SELECT COUNT(*) FROM records").fetchone()[0]


def existing_count_for_period(period_key: str) -> int:
    with connect() as conn:
        return conn.execute("SELECT COUNT(*) FROM records WHERE period_key = ?", (period_key,)).fetchone()[0]


def commit_import(filename: str, records: list[dict], replace_existing: bool = False) -> dict:
    if not records:
        return {"inserted": 0, "loadId": None, "replacedPeriods": []}
    period_keys = sorted({record["period_key"] for record in records})
    replaced = []
    with connect() as conn:
        conflicts = [
            period_key
            for period_key in period_keys
            if conn.execute("SELECT COUNT(*) FROM records WHERE period_key = ?", (period_key,)).fetchone()[0] > 0
        ]
        if conflicts and not replace_existing:
            joined = ", ".join(conflicts)
            raise ValueError(f"Estos trimestres ya existen en la base: {joined}. Elimina primero esos trimestres para poder cargarlos de nuevo.")
        if replace_existing:
            for period_key in period_keys:
                count = conn.execute("SELECT COUNT(*) FROM records WHERE period_key = ?", (period_key,)).fetchone()[0]
                if count:
                    replaced.append(period_key)
                conn.execute("DELETE FROM records WHERE period_key = ?", (period_key,))
        cursor = conn.execute("INSERT INTO loads (filename, row_count) VALUES (?, ?)", (filename, len(records)))
        load_id = cursor.lastrowid
        for record in records:
            conn.execute(
                """
                INSERT INTO periods (period_key, label, year, quarter, source_name)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(period_key) DO UPDATE SET
                  label=excluded.label,
                  year=excluded.year,
                  quarter=excluded.quarter,
                  source_name=excluded.source_name
                """,
                (record["period_key"], record["period_label"], record["year"], record["quarter"], record["source_name"]),
            )
            conn.execute(
                """
                INSERT OR REPLACE INTO records (
                  load_id, source_name, source_row, period_key, period_label, year, quarter,
                  analista, cargo, turno, estado, estatus_original,
                  total_seguimientos, total_incidencias, calls, leads, horas_conectado,
                  login_segundos, talk_horas, talk_segundos, wait_horas, wait_segundos,
                  pause_horas, pause_segundos, tmo_segundos, llamadas_por_hora,
                  efectividad, productividad_hora, record_hash
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    load_id,
                    record["source_name"],
                    record["source_row"],
                    record["period_key"],
                    record["period_label"],
                    record["year"],
                    record["quarter"],
                    record["analista"],
                    record["cargo"],
                    record["turno"],
                    record["estado"],
                    record["estatus_original"],
                    record["total_seguimientos"],
                    record["total_incidencias"],
                    record["calls"],
                    record["leads"],
                    record["horas_conectado"],
                    record["login_segundos"],
                    record["talk_horas"],
                    record["talk_segundos"],
                    record["wait_horas"],
                    record["wait_segundos"],
                    record["pause_horas"],
                    record["pause_segundos"],
                    record["tmo_segundos"],
                    record["llamadas_por_hora"],
                    record["efectividad"],
                    record["productividad_hora"],
                    record["record_hash"],
                ),
            )
    return {"inserted": len(records), "loadId": load_id, "replacedPeriods": replaced}


def get_periods() -> list[dict]:
    with connect() as conn:
        rows = conn.execute("SELECT period_key, label, year, quarter FROM periods ORDER BY year, quarter").fetchall()
    return [{"periodKey": r["period_key"], "label": r["label"], "year": r["year"], "quarter": r["quarter"]} for r in rows]


def get_period_inventory() -> list[dict]:
    with connect() as conn:
        rows = conn.execute(
            """
            SELECT
              p.period_key AS periodKey,
              p.label,
              p.year,
              p.quarter,
              COUNT(r.id) AS rowCount,
              COUNT(DISTINCT CASE WHEN r.cargo = 'ANALISTA' THEN r.analista END) AS analystCount,
              COALESCE(SUM(CASE WHEN r.cargo = 'ANALISTA' THEN r.total_seguimientos ELSE 0 END), 0) AS seguimientos
            FROM periods p
            LEFT JOIN records r ON r.period_key = p.period_key
            GROUP BY p.period_key, p.label, p.year, p.quarter
            ORDER BY p.year, p.quarter
            """
        ).fetchall()
    return [dict(row) for row in rows]


def delete_period(period_key: str) -> dict:
    with connect() as conn:
        deleted_records = conn.execute("DELETE FROM records WHERE period_key = ?", (period_key,)).rowcount
        conn.execute("DELETE FROM periods WHERE period_key = ?", (period_key,))
    return {"periodKey": period_key, "deletedRecords": deleted_records}


def get_settings() -> dict:
    with connect() as conn:
        rows = conn.execute("SELECT key, value FROM settings ORDER BY key").fetchall()
    return {row["key"]: row["value"] for row in rows}


def update_settings(values: dict) -> dict:
    allowed = {"min_productividad", "min_efectividad", "max_desercion", "max_pause_share", "min_calls_hora"}
    with connect() as conn:
        for key, value in values.items():
            if key not in allowed:
                continue
            conn.execute(
                "INSERT INTO settings (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (key, float(value)),
            )
    return get_settings()


def get_all_records() -> list[dict]:
    with connect() as conn:
        rows = conn.execute("SELECT * FROM records ORDER BY year, quarter, cargo, analista").fetchall()
    output = []
    for row in rows:
        item = dict(row)
        camel = {
            "periodKey": item.pop("period_key"),
            "periodLabel": item.pop("period_label"),
            "estatusOriginal": item.pop("estatus_original"),
            "totalSeguimientos": item.pop("total_seguimientos"),
            "totalIncidencias": item.pop("total_incidencias"),
            "horasConectado": item.pop("horas_conectado"),
            "loginSegundos": item.pop("login_segundos"),
            "talkHoras": item.pop("talk_horas"),
            "talkSegundos": item.pop("talk_segundos"),
            "waitHoras": item.pop("wait_horas"),
            "waitSegundos": item.pop("wait_segundos"),
            "pauseHoras": item.pop("pause_horas"),
            "pauseSegundos": item.pop("pause_segundos"),
            "tmoSegundos": item.pop("tmo_segundos"),
            "llamadasPorHora": item.pop("llamadas_por_hora"),
            "productividadHora": item.pop("productividad_hora"),
            "recordHash": item.pop("record_hash"),
            "sourceName": item.pop("source_name"),
            "sourceRow": item.pop("source_row"),
            "loadId": item.pop("load_id"),
        }
        output.append({**item, **camel})
    return output


def get_filters() -> dict:
    with connect() as conn:
        turns = [r[0] for r in conn.execute("SELECT DISTINCT turno FROM records WHERE turno <> '' ORDER BY turno")]
        states = [r[0] for r in conn.execute("SELECT DISTINCT estado FROM records WHERE estado <> '' ORDER BY estado")]
        cargos = [r[0] for r in conn.execute("SELECT DISTINCT cargo FROM records WHERE cargo <> '' ORDER BY cargo")]
        loads = [dict(r) for r in conn.execute("SELECT id, filename, imported_at AS importedAt, row_count AS rowCount FROM loads ORDER BY id DESC LIMIT 10")]
    return {
        "periods": get_periods(),
        "periodInventory": get_period_inventory(),
        "turns": turns,
        "states": states,
        "cargos": cargos,
        "loads": loads,
        "rowCount": row_count(),
        "settings": get_settings(),
    }


def duplicate_groups() -> list[dict]:
    with connect() as conn:
        rows = conn.execute(
            """
            SELECT period_key AS periodKey, analista, cargo, turno, COUNT(*) AS count
            FROM records
            GROUP BY period_key, analista, cargo, turno
            HAVING COUNT(*) > 1
            ORDER BY count DESC, period_key, analista
            LIMIT 100
            """
        ).fetchall()
    return [dict(row) for row in rows]


def unique_count(rows: list[dict], field: str = "analista") -> int:
    return len({row.get(field) for row in rows if row.get(field)})


def metric_block(rows: list[dict]) -> dict:
    historicos = unique_count(rows)
    activos = unique_count([row for row in rows if row["estado"] == "Activo"])
    retirados = unique_count([row for row in rows if row["estado"] == "Retirado"])
    seguimientos = sum(row["totalSeguimientos"] for row in rows)
    incidencias = sum(row["totalIncidencias"] for row in rows)
    horas = sum(row["horasConectado"] for row in rows)
    calls = sum(row["calls"] for row in rows)
    pause = sum(row["pauseHoras"] for row in rows)
    return {
        "historicos": historicos,
        "activos": activos,
        "retirados": retirados,
        "desercion": retirados / historicos if historicos else 0,
        "seguimientos": seguimientos,
        "incidencias": incidencias,
        "efectividad": incidencias / seguimientos if seguimientos else 0,
        "horas": horas,
        "productividadHora": seguimientos / horas if horas else 0,
        "calls": calls,
        "callsHora": calls / horas if horas else 0,
        "pauseHoras": pause,
        "pauseShare": pause / horas if horas else 0,
    }


def analyst_summaries(grouped: dict[str, list[dict]]) -> list[dict]:
    output = []
    for analista, rows in grouped.items():
        block = metric_block(rows)
        output.append({
            "analista": analista,
            "seguimientos": block["seguimientos"],
            "incidencias": block["incidencias"],
            "efectividad": block["efectividad"],
            "productividadHora": block["productividadHora"],
            "horas": block["horas"],
            "pauseHoras": block["pauseHoras"],
            "pauseShare": block["pauseShare"],
            "callsHora": block["callsHora"],
            "estado": "Retirado" if any(row["estado"] == "Retirado" for row in rows) else "Activo",
        })
    output.sort(key=lambda item: item["seguimientos"], reverse=True)
    return output


def build_alerts(kpis: dict, analysts: list[dict], settings: dict) -> list[dict]:
    alerts = []
    if kpis["desercion"] > settings["max_desercion"]:
        alerts.append({
            "level": "critico",
            "title": "Deserción por encima de meta",
            "message": f"La tasa actual es {kpis['desercion']:.1%}; la meta máxima es {settings['max_desercion']:.1%}.",
        })
    if kpis["productividadHora"] < settings["min_productividad"] and kpis["horas"] > 0:
        alerts.append({
            "level": "riesgo",
            "title": "Productividad bajo objetivo",
            "message": f"Productividad actual {kpis['productividadHora']:.1f}; objetivo mínimo {settings['min_productividad']:.1f}.",
        })
    if kpis["callsHora"] < settings["min_calls_hora"] and kpis["horas"] > 0:
        alerts.append({
            "level": "riesgo",
            "title": "Calls por hora bajo objetivo",
            "message": f"Calls/hora actual {kpis['callsHora']:.1f}; objetivo mínimo {settings['min_calls_hora']:.1f}.",
        })
    weak_productivity = [item for item in analysts if item["seguimientos"] > 0 and item["productividadHora"] < settings["min_productividad"]]
    weak_effectiveness = [item for item in analysts if item["seguimientos"] > 0 and item["efectividad"] < settings["min_efectividad"]]
    high_pause = [item for item in analysts if item["horas"] > 0 and item["pauseShare"] > settings["max_pause_share"]]
    if weak_productivity:
        names = ", ".join(item["analista"] for item in sorted(weak_productivity, key=lambda x: x["productividadHora"])[:3])
        alerts.append({"level": "riesgo", "title": "Analistas con baja productividad", "message": names})
    if weak_effectiveness:
        names = ", ".join(item["analista"] for item in sorted(weak_effectiveness, key=lambda x: x["efectividad"])[:3])
        alerts.append({"level": "observacion", "title": "Analistas bajo efectividad mínima", "message": names})
    if high_pause:
        names = ", ".join(item["analista"] for item in sorted(high_pause, key=lambda x: x["pauseShare"], reverse=True)[:3])
        alerts.append({"level": "observacion", "title": "Pausas altas contra horas conectadas", "message": names})
    return alerts or [{"level": "ok", "title": "Sin alertas críticas", "message": "Los filtros actuales están dentro de las metas configuradas."}]


def build_analyst_details(grouped: dict[str, list[dict]], periods: list[dict]) -> list[dict]:
    details = []
    for analista, rows in grouped.items():
        total = metric_block(rows)
        detail = {
            "analista": analista,
            "estado": "Retirado" if any(row["estado"] == "Retirado" for row in rows) else "Activo",
            "total": total,
            "periods": [],
        }
        for period in periods:
            block = metric_block([row for row in rows if row["periodKey"] == period["periodKey"]])
            detail["periods"].append({
                "periodKey": period["periodKey"],
                "seguimientos": block["seguimientos"],
                "incidencias": block["incidencias"],
                "efectividad": block["efectividad"],
                "productividadHora": block["productividadHora"],
                "horas": block["horas"],
                "pauseHoras": block["pauseHoras"],
            })
        details.append(detail)
    details.sort(key=lambda item: item["total"]["seguimientos"], reverse=True)
    return details


def build_analyst_deltas(records: list[dict], filters: dict, period_a: str, period_b: str) -> dict:
    def rows_for(analista: str, period_key: str) -> list[dict]:
        return [
            row for row in records
            if row["analista"] == analista
            and row["periodKey"] == period_key
            and (filters["turno"] == "Todos" or row["turno"] == filters["turno"])
            and (filters["estado"] == "Todos" or row["estado"] == filters["estado"])
            and (filters["cargo"] == "Todos" or row["cargo"] == filters["cargo"])
        ]

    rows = []
    for analista in sorted({row["analista"] for row in records if row["analista"]}):
        a = metric_block(rows_for(analista, period_a))
        b = metric_block(rows_for(analista, period_b))
        if not a["seguimientos"] and not b["seguimientos"]:
            continue
        rows.append({
            "analista": analista,
            "seguimientosA": a["seguimientos"],
            "seguimientosB": b["seguimientos"],
            "deltaSeguimientos": b["seguimientos"] - a["seguimientos"],
            "productividadA": a["productividadHora"],
            "productividadB": b["productividadHora"],
            "deltaProductividad": b["productividadHora"] - a["productividadHora"],
            "efectividadA": a["efectividad"],
            "efectividadB": b["efectividad"],
            "deltaEfectividad": b["efectividad"] - a["efectividad"],
        })
    return {
        "all": rows,
        "improvers": sorted(rows, key=lambda item: item["deltaProductividad"], reverse=True)[:8],
        "decliners": sorted(rows, key=lambda item: item["deltaProductividad"])[:8],
    }


def parse_filters(query: dict) -> dict:
    def value(name: str, default: str = "Todos") -> str:
        raw = query.get(name, [default])
        return raw[0] if isinstance(raw, list) else raw

    return {
        "period": value("period"),
        "periodFrom": value("periodFrom"),
        "periodTo": value("periodTo"),
        "turno": value("turno"),
        "estado": value("estado"),
        "cargo": value("cargo", "ANALISTA"),
        "periodA": value("periodA"),
        "periodB": value("periodB"),
        "analyst": value("analyst"),
    }


def apply_filters(records: list[dict], periods: list[dict], filters: dict) -> list[dict]:
    order = {period["periodKey"]: index for index, period in enumerate(periods)}
    start = order.get(filters.get("periodFrom"), 0) if filters.get("periodFrom") != "Todos" else 0
    end = order.get(filters.get("periodTo"), len(periods) - 1) if filters.get("periodTo") != "Todos" else len(periods) - 1
    low, high = sorted((start, end))
    output = []
    for row in records:
        row_order = order.get(row["periodKey"], 9999)
        if row_order < low or row_order > high:
            continue
        if filters["period"] != "Todos" and row["periodKey"] != filters["period"]:
            continue
        if filters["turno"] != "Todos" and row["turno"] != filters["turno"]:
            continue
        if filters["estado"] != "Todos" and row["estado"] != filters["estado"]:
            continue
        if filters["cargo"] != "Todos" and row["cargo"] != filters["cargo"]:
            continue
        output.append(row)
    return output


def build_dashboard(filters: dict) -> dict:
    records = get_all_records()
    periods = get_periods()
    settings = get_settings()
    filtered = apply_filters(records, periods, filters)
    kpis = metric_block(filtered)
    grouped = defaultdict(list)
    for row in filtered:
        grouped[row["analista"]].append(row)
    analysts = analyst_summaries(grouped)

    trend = []
    for period in periods:
        rows = [row for row in filtered if row["periodKey"] == period["periodKey"]]
        block = metric_block(rows)
        trend.append({
            "periodKey": period["periodKey"],
            "label": period["label"],
            "seguimientos": block["seguimientos"],
            "incidencias": block["incidencias"],
            "desercion": block["desercion"],
            "efectividad": block["efectividad"],
            "productividadHora": block["productividadHora"],
            "activos": block["activos"],
            "retirados": block["retirados"],
        })

    period_a = filters["periodA"] if filters["periodA"] != "Todos" else (periods[0]["periodKey"] if periods else "Todos")
    period_b = filters["periodB"] if filters["periodB"] != "Todos" else (periods[1]["periodKey"] if len(periods) > 1 else period_a)

    def period_rows(period_key: str) -> list[dict]:
        return [
            row for row in records
            if row["periodKey"] == period_key
            and (filters["turno"] == "Todos" or row["turno"] == filters["turno"])
            and (filters["estado"] == "Todos" or row["estado"] == filters["estado"])
            and (filters["cargo"] == "Todos" or row["cargo"] == filters["cargo"])
        ]

    a = metric_block(period_rows(period_a))
    b = metric_block(period_rows(period_b))
    comparison = []
    for label, key, kind in [
        ("Empleados históricos", "historicos", "number"),
        ("Empleados activos", "activos", "number"),
        ("Empleados retirados", "retirados", "number"),
        ("Tasa de deserción", "desercion", "percent"),
        ("Seguimientos", "seguimientos", "number"),
        ("Incidencias", "incidencias", "number"),
        ("Efectividad", "efectividad", "percent"),
        ("Horas conectado", "horas", "number"),
        ("Productividad/Hora", "productividadHora", "number"),
        ("Calls/Hora", "callsHora", "number"),
    ]:
        delta = b[key] - a[key]
        comparison.append({"label": label, "a": a[key], "b": b[key], "delta": delta, "deltaPct": delta / a[key] if a[key] else 0, "kind": kind})

    analyst_details = build_analyst_details(grouped, periods)
    analyst_deltas = build_analyst_deltas(records, filters, period_a, period_b)

    heatmap = []
    for turno in sorted({row["turno"] for row in filtered}):
        values = []
        for period in periods:
            block = metric_block([row for row in filtered if row["turno"] == turno and row["periodKey"] == period["periodKey"]])
            values.append({"periodKey": period["periodKey"], "value": block["productividadHora"], "seguimientos": block["seguimientos"]})
        heatmap.append({"turno": turno, "values": values})

    scatter = []
    for analista, rows in grouped.items():
        block = metric_block(rows)
        if block["seguimientos"] > 0:
            scatter.append({
                "analista": analista,
                "efectividad": round(block["efectividad"] * 100, 2),
                "productividadHora": round(block["productividadHora"], 2),
                "seguimientos": block["seguimientos"],
            })

    retired_block = metric_block([row for row in filtered if row["estado"] == "Retirado"])
    dupes = duplicate_groups()
    return {
        "filters": filters,
        "kpis": kpis,
        "activeRetired": [{"name": "Activo", "value": kpis["activos"]}, {"name": "Retirado", "value": kpis["retirados"]}],
        "settings": settings,
        "alerts": build_alerts(kpis, analysts, settings),
        "topAnalysts": analysts[:12],
        "analysts": analysts,
        "analystDetails": analyst_details,
        "analystDeltas": analyst_deltas,
        "trend": trend,
        "comparison": comparison,
        "heatmap": heatmap,
        "scatter": scatter[:80],
        "quality": {
            "rows": len(records),
            "missingAnalyst": len([row for row in records if not row["analista"]]),
            "missingPeriod": len([row for row in records if not row["periodKey"]]),
            "zeroHours": len([row for row in records if row["horasConectado"] <= 0]),
            "zeroSeguimientos": len([row for row in records if row["totalSeguimientos"] <= 0]),
            "duplicates": len(dupes),
            "duplicateGroups": dupes,
        },
        "insight": {
            "retiredSeguimientosShare": retired_block["seguimientos"] / kpis["seguimientos"] if kpis["seguimientos"] else 0,
            "retiredIncidenciasShare": retired_block["incidencias"] / kpis["incidencias"] if kpis["incidencias"] else 0,
            "topAnalyst": analysts[0] if analysts else None,
        },
    }


def seed_if_empty() -> None:
    source = ROOT / "DASHBOARD_BASICO1.xlsx"
    if row_count():
        return
    if source.exists():
        parsed = parse_workbook(source)
        if parsed["records"]:
            result = commit_import(source.name, parsed["records"], True)
            print(f"Seeded {result['inserted']} rows from {source.name}")
            return

    records = build_demo_records()
    result = commit_import("demo_sintetica", records, True)
    print(f"Seeded {result['inserted']} synthetic demo rows")


def build_demo_records() -> list[dict]:
    analysts = [
        ("Ana Torres", "MATUTINO", "Activo"),
        ("Bruno Diaz", "MATUTINO", "Activo"),
        ("Carla Ruiz", "VESPERTINO", "Activo"),
        ("Diego Perez", "VESPERTINO", "Activo"),
        ("Elena Soto", "NOCTURNO", "Activo"),
        ("Fabian Cruz", "NOCTURNO", "Retirado"),
        ("Gabriela Leon", "MATUTINO", "Activo"),
        ("Hector Mora", "VESPERTINO", "Retirado"),
    ]
    records: list[dict] = []
    source_row = 2
    for quarter in range(1, 5):
        period = build_period(2026, quarter)
        for index, (analyst, shift, status) in enumerate(analysts):
            followups = 680 + quarter * 75 + index * 41
            hours = 28 + quarter * 3 + index * 1.5
            incidents = 58 + quarter * 9 + index * 3
            calls = 420 + quarter * 55 + index * 27
            records.append(
                normalize_record(
                    {
                        "period": period,
                        "analista": analyst,
                        "cargo": "ANALISTA",
                        "turno": shift,
                        "estado": status,
                        "estatus_original": status,
                        "total_seguimientos": followups,
                        "total_incidencias": incidents,
                        "calls": calls,
                        "leads": round(calls * 0.18),
                        "horas_conectado": hours,
                        "login_segundos": hours * 3600,
                        "talk_horas": hours * 0.31,
                        "talk_segundos": hours * 0.31 * 3600,
                        "wait_horas": hours * 0.14,
                        "wait_segundos": hours * 0.14 * 3600,
                        "pause_horas": hours * (0.18 + index * 0.01),
                        "pause_segundos": hours * (0.18 + index * 0.01) * 3600,
                        "tmo_segundos": 190 + index * 8,
                        "llamadas_por_hora": calls / hours,
                    },
                    "demo_sintetica",
                    source_row,
                )
            )
            source_row += 1
    return records


def style_header(ws, cells: str, fill: str = "111827") -> None:
    for row in ws[cells]:
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=fill)
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")


def thin_border(color: str = "E5E7EB") -> Border:
    side = Side(style="thin", color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def apply_range_border(ws, cell_range: str, color: str = "E5E7EB") -> None:
    border = thin_border(color)
    for row in ws[cell_range]:
        for cell in row:
            cell.border = border


def write_formula_table(ws, start_row: int, formulas: list[list]) -> None:
    for r, row in enumerate(formulas, start=start_row):
        for c, value in enumerate(row, start=1):
            ws.cell(r, c).value = value


def build_export(filters: dict) -> Path:
    records = get_all_records()
    periods = get_periods()
    if not records:
        raise ValueError("No hay datos para exportar.")
    dashboard_payload = build_dashboard(filters)
    settings = dashboard_payload["settings"]

    wb = Workbook()
    ws_data = wb.active
    ws_data.title = "Datos"
    ws_analysis = wb.create_sheet("Análisis")
    ws_dash = wb.create_sheet("Dashboard")
    for ws in [ws_data, ws_analysis, ws_dash]:
        ws.sheet_view.showGridLines = False

    headers = [
        "Periodo",
        "Trimestre",
        "Analista",
        "Cargo",
        "Turno",
        "Estado",
        "Total Seguimientos",
        "Total Incidencias",
        "Calls",
        "Leads",
        "Horas Conectado",
        "Login Segundos",
        "Talk Horas",
        "Talk Segundos",
        "Wait Horas",
        "Pause Horas",
        "TMO Segundos",
        "Llamadas por Hora",
        "Estatus Original",
        "Efectividad",
        "Productividad x Hora",
        "Desercion Flag",
        "Activo Flag",
    ]
    ws_data.append(headers)
    for row in records:
        next_row = ws_data.max_row + 1
        ws_data.append([
            row["periodLabel"],
            row["periodKey"],
            row["analista"],
            row["cargo"],
            row["turno"],
            row["estado"],
            row["totalSeguimientos"],
            row["totalIncidencias"],
            row["calls"],
            row["leads"],
            row["horasConectado"],
            row["loginSegundos"],
            row["talkHoras"],
            row["talkSegundos"],
            row["waitHoras"],
            row["pauseHoras"],
            row["tmoSegundos"],
            row["llamadasPorHora"],
            row["estatusOriginal"],
            f'=IFERROR(H{next_row}/G{next_row},0)',
            f'=IFERROR(G{next_row}/K{next_row},0)',
            f'=--(F{next_row}="Retirado")',
            f'=--(F{next_row}="Activo")',
        ])

    data_end = ws_data.max_row
    tab = Table(displayName="bd", ref=f"A1:W{data_end}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws_data.add_table(tab)
    ws_data.freeze_panes = "A2"
    style_header(ws_data, f"A1:W1")
    for col in range(1, 24):
        ws_data.column_dimensions[ws_data.cell(1, col).column_letter].width = 16
    ws_data.column_dimensions["C"].width = 32
    for row in ws_data.iter_rows(min_row=2, min_col=7, max_col=18, max_row=data_end):
        for cell in row:
            cell.number_format = "#,##0.00"
    for row in ws_data.iter_rows(min_row=2, min_col=20, max_col=20, max_row=data_end):
        for cell in row:
            cell.number_format = "0.0%"

    max_row = data_end
    R = {
        "period": f"Datos!$B$2:$B${max_row}",
        "analista": f"Datos!$C$2:$C${max_row}",
        "cargo": f"Datos!$D$2:$D${max_row}",
        "turno": f"Datos!$E$2:$E${max_row}",
        "estado": f"Datos!$F$2:$F${max_row}",
        "seg": f"Datos!$G$2:$G${max_row}",
        "inc": f"Datos!$H$2:$H${max_row}",
        "calls": f"Datos!$I$2:$I${max_row}",
        "horas": f"Datos!$K$2:$K${max_row}",
        "pause": f"Datos!$P$2:$P${max_row}",
    }

    def criteria(period="$B$3", turno="$B$4", estado="$B$5", cargo="$B$8", analyst_ref=None, state_value=None):
        parts = [
            f'--({R["analista"]}<>"")',
            f'--((({period}="Todos")+({R["period"]}={period}))>0)',
            f'--((({turno}="Todos")+({R["turno"]}={turno}))>0)',
            f'--((({estado}="Todos")+({R["estado"]}={estado}))>0)',
            f'--((({cargo}="Todos")+({R["cargo"]}={cargo}))>0)',
        ]
        if analyst_ref:
            parts.append(f'--({R["analista"]}={analyst_ref})')
        if state_value:
            parts.append(f'--({R["estado"]}="{state_value}")')
        return ",".join(parts)

    def count_expr(period="$B$3", turno="$B$4", estado="$B$5", cargo="$B$8", analyst_ref=None, state_value=None):
        return f"SUMPRODUCT({criteria(period, turno, estado, cargo, analyst_ref, state_value)})"

    def sum_expr(range_ref, period="$B$3", turno="$B$4", estado="$B$5", cargo="$B$8", analyst_ref=None, state_value=None):
        return f"SUMPRODUCT({range_ref},{criteria(period, turno, estado, cargo, analyst_ref, state_value)})"

    ws_analysis.merge_cells("A1:K1")
    ws_analysis["A1"] = "Análisis auditables - tablero generado"
    style_header(ws_analysis, "A1:K1")
    ws_analysis["A3"], ws_analysis["B3"] = "Periodo principal", "=Dashboard!$D$8"
    ws_analysis["A4"], ws_analysis["B4"] = "Turno", "=Dashboard!$D$10"
    ws_analysis["A5"], ws_analysis["B5"] = "Estado", "=Dashboard!$D$12"
    ws_analysis["A6"], ws_analysis["B6"] = "Periodo A", "=Dashboard!$D$14"
    ws_analysis["A7"], ws_analysis["B7"] = "Periodo B", "=Dashboard!$D$16"
    ws_analysis["A8"], ws_analysis["B8"] = "Cargo base", "=Dashboard!$D$18"

    analysts = sorted({row["analista"] for row in records if row["analista"]})
    a_end = max(26, 25 + len(analysts))
    helper_headers = [
        "Analista", "Filas", "Activo", "Retirado", "Seguimientos", "Incidencias", "Horas", "Calls", "Pause", "Orden",
        "Filas A", "Filas B", "Activo A", "Activo B", "Retirado A", "Retirado B", "Seg. A", "Seg. B",
        "Inc. A", "Inc. B", "Horas A", "Horas B", "Calls A", "Calls B",
    ]
    for col, header in enumerate(helper_headers, start=1):
        ws_analysis.cell(25, col).value = header
    for i, name in enumerate(analysts, start=26):
        analyst_ref = f"$A{i}"
        ws_analysis.cell(i, 1).value = name
        ws_analysis.cell(i, 2).value = f"={count_expr(analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 3).value = f'={count_expr(analyst_ref=analyst_ref, state_value="Activo")}'
        ws_analysis.cell(i, 4).value = f'={count_expr(analyst_ref=analyst_ref, state_value="Retirado")}'
        ws_analysis.cell(i, 5).value = f"={sum_expr(R['seg'], analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 6).value = f"={sum_expr(R['inc'], analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 7).value = f"={sum_expr(R['horas'], analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 8).value = f"={sum_expr(R['calls'], analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 9).value = f"={sum_expr(R['pause'], analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 10).value = f"=IF(E{i}>0,E{i}+ROW()/1000000000,0)"
        ws_analysis.cell(i, 11).value = f"={count_expr(period='$B$6', analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 12).value = f"={count_expr(period='$B$7', analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 13).value = f'={count_expr(period="$B$6", analyst_ref=analyst_ref, state_value="Activo")}'
        ws_analysis.cell(i, 14).value = f'={count_expr(period="$B$7", analyst_ref=analyst_ref, state_value="Activo")}'
        ws_analysis.cell(i, 15).value = f'={count_expr(period="$B$6", analyst_ref=analyst_ref, state_value="Retirado")}'
        ws_analysis.cell(i, 16).value = f'={count_expr(period="$B$7", analyst_ref=analyst_ref, state_value="Retirado")}'
        ws_analysis.cell(i, 17).value = f"={sum_expr(R['seg'], period='$B$6', analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 18).value = f"={sum_expr(R['seg'], period='$B$7', analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 19).value = f"={sum_expr(R['inc'], period='$B$6', analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 20).value = f"={sum_expr(R['inc'], period='$B$7', analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 21).value = f"={sum_expr(R['horas'], period='$B$6', analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 22).value = f"={sum_expr(R['horas'], period='$B$7', analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 23).value = f"={sum_expr(R['calls'], period='$B$6', analyst_ref=analyst_ref)}"
        ws_analysis.cell(i, 24).value = f"={sum_expr(R['calls'], period='$B$7', analyst_ref=analyst_ref)}"
    style_header(ws_analysis, "A25:X25")

    kpi_rows = [
        ("KPI", "Valor"),
        ("Empleados históricos", f'=COUNTIF($B$26:$B${a_end},">0")'),
        ("Empleados activos", f'=COUNTIF($C$26:$C${a_end},">0")'),
        ("Empleados retirados", f'=COUNTIF($D$26:$D${a_end},">0")'),
        ("Tasa de deserción", "=IFERROR(B13/B11,0)"),
        ("Seguimientos", f"=SUM($E$26:$E${a_end})"),
        ("Incidencias", f"=SUM($F$26:$F${a_end})"),
        ("Efectividad", "=IFERROR(B16/B15,0)"),
        ("Horas conectado", f"=SUM($G$26:$G${a_end})"),
        ("Productividad/Hora", "=IFERROR(B15/B18,0)"),
        ("Calls", f"=SUM($H$26:$H${a_end})"),
        ("Calls/Hora", "=IFERROR(B20/B18,0)"),
        ("Pause horas", f"=SUM($I$26:$I${a_end})"),
    ]
    for i, row in enumerate(kpi_rows, start=10):
        ws_analysis.cell(i, 1).value = row[0]
        ws_analysis.cell(i, 2).value = row[1]
    style_header(ws_analysis, "A10:B10")

    ws_analysis["D10"], ws_analysis["E10"], ws_analysis["F10"] = "Estado", "Empleados", "Participación"
    ws_analysis["D11"], ws_analysis["D12"] = "Activo", "Retirado"
    ws_analysis["E11"] = "=$B$12"
    ws_analysis["E12"] = "=$B$13"
    ws_analysis["F11"], ws_analysis["F12"] = "=IFERROR(E11/SUM($E$11:$E$12),0)", "=IFERROR(E12/SUM($E$11:$E$12),0)"
    style_header(ws_analysis, "D10:F10")

    ws_analysis["Z25"], ws_analysis["AA25"] = "Top analista", "Seguimientos"
    for i in range(10):
        row = 26 + i
        ws_analysis.cell(row, 26).value = f'=IFERROR(IF(LARGE($J$26:$J${a_end},ROW(A{i + 1}))=0,"",INDEX($A$26:$A${a_end},MATCH(LARGE($J$26:$J${a_end},ROW(A{i + 1})),$J$26:$J${a_end},0))),"")'
        ws_analysis.cell(row, 27).value = f'=IFERROR(IF($Z{row}="","",INDEX($E$26:$E${a_end},MATCH($Z{row},$A$26:$A${a_end},0))),"")'
    style_header(ws_analysis, "Z25:AA25")

    comp = [
        ("Empleados históricos", f'=COUNTIF($K$26:$K${a_end},">0")', f'=COUNTIF($L$26:$L${a_end},">0")'),
        ("Empleados activos", f'=COUNTIF($M$26:$M${a_end},">0")', f'=COUNTIF($N$26:$N${a_end},">0")'),
        ("Empleados retirados", f'=COUNTIF($O$26:$O${a_end},">0")', f'=COUNTIF($P$26:$P${a_end},">0")'),
        ("Tasa de deserción", "=IFERROR(B48/B46,0)", "=IFERROR(C48/C46,0)"),
        ("Seguimientos", f"=SUM($Q$26:$Q${a_end})", f"=SUM($R$26:$R${a_end})"),
        ("Incidencias", f"=SUM($S$26:$S${a_end})", f"=SUM($T$26:$T${a_end})"),
        ("Efectividad", "=IFERROR(B51/B50,0)", "=IFERROR(C51/C50,0)"),
        ("Horas conectado", f"=SUM($U$26:$U${a_end})", f"=SUM($V$26:$V${a_end})"),
        ("Productividad/Hora", "=IFERROR(B50/B53,0)", "=IFERROR(C50/C53,0)"),
        ("Calls/Hora", f'=IFERROR(SUM($W$26:$W${a_end})/B53,0)', f'=IFERROR(SUM($X$26:$X${a_end})/C53,0)'),
    ]
    ws_analysis.append([])
    ws_analysis["A45"], ws_analysis["B45"], ws_analysis["C45"], ws_analysis["D45"], ws_analysis["E45"] = "Métrica", "Periodo A", "Periodo B", "Delta", "Delta %"
    for i, row in enumerate(comp, start=46):
        ws_analysis.cell(i, 1).value = row[0]
        ws_analysis.cell(i, 2).value = row[1]
        ws_analysis.cell(i, 3).value = row[2]
        ws_analysis.cell(i, 4).value = f"=C{i}-B{i}"
        ws_analysis.cell(i, 5).value = f"=IFERROR(D{i}/B{i},0)"
    style_header(ws_analysis, "A45:E45")

    ws_analysis["H45"] = "Insight"
    style_header(ws_analysis, "H45:K45")
    insights = [
        '="Deserción: "&TEXT($B$14,"0.0%")&" ("&TEXT($B$13,"#,##0")&" de "&TEXT($B$11,"#,##0")&" analistas históricos)."',
        '="Productividad: "&TEXT($B$19,"#,##0.0")&" seguimientos por hora conectada, con efectividad de "&TEXT($B$17,"0.0%")&"."',
        '="Comparativo: "&$B$6&" vs "&$B$7&" cambia productividad "&TEXT($E$54,"+0.0%;-0.0%;0.0%")&" y deserción "&TEXT($D$49,"+0.0pp;-0.0pp;0.0pp")&"."',
        '="Top: "&Z26&" lidera con "&TEXT(AA26,"#,##0")&" seguimientos."',
    ]
    for i, formula in enumerate(insights, start=46):
        ws_analysis.cell(i, 8).value = formula
        ws_analysis.merge_cells(start_row=i, start_column=8, end_row=i, end_column=11)

    ws_analysis["A58"], ws_analysis["B58"], ws_analysis["C58"], ws_analysis["D58"], ws_analysis["E58"] = "Nivel", "Semáforo", "Lectura", "Actual", "Meta"
    alert_rows = [
        ("Deserción", '=IF($D60>$E60,"Crítico","OK")', '="Deserción actual "&TEXT($D60,"0.0%")&" contra meta "&TEXT($E60,"0.0%")', "=$B$14", "=$I$61", "0.0%"),
        ("Productividad/Hora", '=IF($D61<$E61,"Riesgo","OK")', '="Productividad "&TEXT($D61,"#,##0.0")&" contra mínimo "&TEXT($E61,"#,##0.0")', "=$B$19", "=$I$59", "#,##0.0"),
        ("Efectividad", '=IF($D62<$E62,"Observación","OK")', '="Efectividad "&TEXT($D62,"0.0%")&" contra mínimo "&TEXT($E62,"0.0%")', "=$B$17", "=$I$60", "0.0%"),
        ("Pausa/Horas", '=IF($D63>$E63,"Observación","OK")', '="Pausa "&TEXT($D63,"0.0%")&" contra máximo "&TEXT($E63,"0.0%")', "=IFERROR($B$22/$B$18,0)", "=$I$62", "0.0%"),
        ("Calls/Hora", '=IF($D64<$E64,"Riesgo","OK")', '="Calls/hora "&TEXT($D64,"#,##0.0")&" contra mínimo "&TEXT($E64,"#,##0.0")', "=$B$21", "=$I$63", "#,##0.0"),
    ]
    for row_index, (label, level_formula, text_formula, actual_formula, target_formula, number_format) in enumerate(alert_rows, start=60):
        ws_analysis.cell(row_index, 1).value = level_formula
        ws_analysis.cell(row_index, 2).value = label
        ws_analysis.cell(row_index, 3).value = text_formula
        ws_analysis.cell(row_index, 4).value = actual_formula
        ws_analysis.cell(row_index, 5).value = target_formula
        ws_analysis.cell(row_index, 4).number_format = number_format
        ws_analysis.cell(row_index, 5).number_format = number_format
    style_header(ws_analysis, "A58:E58")

    ws_analysis["H58"], ws_analysis["I58"], ws_analysis["J58"], ws_analysis["K58"] = "Meta operativa", "Valor", "Tipo", "Fuente"
    target_rows = [
        ("Productividad mínima", settings.get("min_productividad", 0), "#,##0.0"),
        ("Efectividad mínima", settings.get("min_efectividad", 0), "0.0%"),
        ("Deserción máxima", settings.get("max_desercion", 0), "0.0%"),
        ("Pausa máxima", settings.get("max_pause_share", 0), "0.0%"),
        ("Calls/hora mínimo", settings.get("min_calls_hora", 0), "#,##0.0"),
    ]
    for row_index, (label, value, number_format) in enumerate(target_rows, start=59):
        ws_analysis.cell(row_index, 8).value = label
        ws_analysis.cell(row_index, 9).value = value
        ws_analysis.cell(row_index, 9).number_format = number_format
        ws_analysis.cell(row_index, 10).value = "Umbral"
        ws_analysis.cell(row_index, 11).value = "App local"
    style_header(ws_analysis, "H58:K58")

    delta_start = 69
    delta_headers = ["Analista", "Seg. A", "Seg. B", "Delta seg.", "Prod. A", "Prod. B", "Delta prod.", "Efec. A", "Efec. B", "Delta efec."]
    for col, header in enumerate(delta_headers, start=1):
        ws_analysis.cell(delta_start, col).value = header
    for offset, name in enumerate(analysts):
        row_index = delta_start + 1 + offset
        helper_row = 26 + offset
        ws_analysis.cell(row_index, 1).value = name
        ws_analysis.cell(row_index, 2).value = f"=$Q{helper_row}"
        ws_analysis.cell(row_index, 3).value = f"=$R{helper_row}"
        ws_analysis.cell(row_index, 4).value = f"=C{row_index}-B{row_index}"
        ws_analysis.cell(row_index, 5).value = f"=IFERROR($Q{helper_row}/$U{helper_row},0)"
        ws_analysis.cell(row_index, 6).value = f"=IFERROR($R{helper_row}/$V{helper_row},0)"
        ws_analysis.cell(row_index, 7).value = f"=F{row_index}-E{row_index}"
        ws_analysis.cell(row_index, 8).value = f"=IFERROR($S{helper_row}/$Q{helper_row},0)"
        ws_analysis.cell(row_index, 9).value = f"=IFERROR($T{helper_row}/$R{helper_row},0)"
        ws_analysis.cell(row_index, 10).value = f"=I{row_index}-H{row_index}"
    style_header(ws_analysis, f"A{delta_start}:J{delta_start}")

    for ws in [ws_analysis]:
        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin_border()
                cell.alignment = Alignment(vertical="center")
        for col in range(1, 28):
            ws.column_dimensions[get_column_letter(col)].width = 16
        ws.column_dimensions["A"].width = 28
        ws.column_dimensions["C"].width = 48
        ws.column_dimensions["E"].width = 28
        ws.column_dimensions["H"].width = 28
        ws.column_dimensions["Z"].width = 28
        ws.column_dimensions["AA"].width = 16
        for row in range(11, 23):
            ws.cell(row, 2).number_format = "0.0%" if row in {14, 17} else "#,##0.00"
        for row in range(46, 56):
            for col in range(2, 6):
                ws.cell(row, col).number_format = "0.0%" if row in {49, 52} or col == 5 else "#,##0.00"
        for row in range(26, a_end + 1):
            for col in range(2, 25):
                ws.cell(row, col).number_format = "#,##0.00"
        for row in range(delta_start + 1, delta_start + 1 + len(analysts)):
            for col in [2, 3, 4, 5, 6, 7]:
                ws.cell(row, col).number_format = "#,##0.0"
            for col in [8, 9, 10]:
                ws.cell(row, col).number_format = "0.0%"

    period_keys = [p["periodKey"] for p in periods]
    turns = sorted({row["turno"] for row in records})
    states = sorted({row["estado"] for row in records})
    cargos = sorted({row["cargo"] for row in records})

    ws_dash.sheet_view.showGridLines = False
    for row in range(1, 59):
        ws_dash.row_dimensions[row].height = 22
    for col in range(1, 19):
        ws_dash.column_dimensions[get_column_letter(col)].width = 13
    for row in ws_dash["A1:R58"]:
        for cell in row:
            cell.fill = PatternFill("solid", fgColor="111827")

    ws_dash.merge_cells("B2:E5")
    ws_dash["B2"] = "MONITOREO"
    ws_dash["B2"].fill = PatternFill("solid", fgColor="31A7B8")
    ws_dash["B2"].font = Font(color="FFFFFF", bold=True, size=22)
    ws_dash["B2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.merge_cells("F2:R5")
    ws_dash["F2"] = "Productividad y deserción | Tablero operativo"
    ws_dash["F2"].fill = PatternFill("solid", fgColor="202638")
    ws_dash["F2"].font = Font(color="FFFFFF", bold=True, size=18)
    ws_dash["F2"].alignment = Alignment(horizontal="center", vertical="center")

    controls = [
        ("CONTROLES", ""),
        ("Periodo principal", filters.get("period") if filters.get("period") != "Todos" else "Todos"),
        ("Turno", filters.get("turno", "Todos")),
        ("Estado", filters.get("estado", "Todos")),
        ("Periodo A", filters.get("periodA") if filters.get("periodA") != "Todos" else (period_keys[0] if period_keys else "Todos")),
        ("Periodo B", filters.get("periodB") if filters.get("periodB") != "Todos" else (period_keys[1] if len(period_keys) > 1 else period_keys[0] if period_keys else "Todos")),
        ("Cargo", filters.get("cargo", "ANALISTA")),
        ("Fuente", "bd"),
        ("Grano", "Analista x trimestre"),
    ]
    row = 7
    for label, value in controls:
        ws_dash.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
        ws_dash.merge_cells(start_row=row, start_column=4, end_row=row, end_column=5)
        ws_dash.cell(row, 2).value = label
        ws_dash.cell(row, 4).value = value
        for col in range(2, 6):
            cell = ws_dash.cell(row, col)
            cell.fill = PatternFill("solid", fgColor="2B3042" if row == 7 else "202638")
            cell.font = Font(color="FFFFFF" if col >= 4 or row == 7 else "D6DCE8", bold=True)
            cell.alignment = Alignment(horizontal="center" if col >= 4 or row == 7 else "left", vertical="center")
            cell.border = thin_border("39445C")
        row += 2

    validations = {
        "D9": ["Todos"] + period_keys,
        "D11": ["Todos"] + turns,
        "D13": ["Todos"] + states,
        "D15": period_keys,
        "D17": period_keys,
        "D19": ["Todos"] + cargos,
    }
    for cell, values in validations.items():
        dv = DataValidation(type="list", formula1=f'"{",".join(values)}"', allow_blank=False)
        ws_dash.add_data_validation(dv)
        dv.add(ws_dash[cell])

    card_specs = [
        ("F7:H11", "Históricos", "='Análisis'!$B$11", "#,##0", "31A7B8"),
        ("I7:K11", "Activos", "='Análisis'!$B$12", "#,##0", "5AB66B"),
        ("L7:N11", "Deserción", "='Análisis'!$B$14", "0.0%", "E85072"),
        ("O7:R11", "Productividad/hora", "='Análisis'!$B$19", "#,##0.0", "F4A23A"),
        ("F13:H17", "Seguimientos", "='Análisis'!$B$15", "#,##0", "1C6E8C"),
        ("I13:K17", "Efectividad", "='Análisis'!$B$17", "0.0%", "31A7B8"),
        ("L13:N17", "Calls/hora", "='Análisis'!$B$21", "#,##0.0", "F4A23A"),
        ("O13:R17", "Pause horas", "='Análisis'!$B$22", "#,##0", "E85072"),
    ]
    for area, title, formula, fmt, accent in card_specs:
        start, end = area.split(":")
        sc = ws_dash[start].column
        sr = ws_dash[start].row
        ec = ws_dash[end].column
        er = ws_dash[end].row
        for rr in range(sr, er + 1):
            for cc in range(sc, ec + 1):
                cell = ws_dash.cell(rr, cc)
                cell.fill = PatternFill("solid", fgColor="FFFFFF")
                cell.border = thin_border("E5E7EB")
        for cc in range(sc, ec + 1):
            ws_dash.cell(sr, cc).fill = PatternFill("solid", fgColor=accent)
        ws_dash.merge_cells(start_row=sr + 1, start_column=sc, end_row=sr + 2, end_column=ec)
        ws_dash.cell(sr + 1, sc).value = title
        ws_dash.cell(sr + 1, sc).font = Font(color="667085", bold=True)
        ws_dash.cell(sr + 1, sc).alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.merge_cells(start_row=sr + 3, start_column=sc, end_row=er, end_column=ec)
        ws_dash.cell(sr + 3, sc).value = formula
        ws_dash.cell(sr + 3, sc).number_format = fmt
        ws_dash.cell(sr + 3, sc).font = Font(color="111827", bold=True, size=20)
        ws_dash.cell(sr + 3, sc).alignment = Alignment(horizontal="center", vertical="center")

    ws_dash.cell(1, 27).value = "Top analista"
    ws_dash.cell(1, 28).value = "Seguimientos"
    for i in range(10):
        source_row = 26 + i
        target_row = 2 + i
        ws_dash.cell(target_row, 27).value = f"='Análisis'!Z{source_row}"
        ws_dash.cell(target_row, 28).value = f"='Análisis'!AA{source_row}"
    ws_dash["AD1"], ws_dash["AE1"] = "Estado", "Empleados"
    ws_dash["AD2"], ws_dash["AE2"] = "Activo", "='Análisis'!E11"
    ws_dash["AD3"], ws_dash["AE3"] = "Retirado", "='Análisis'!E12"
    ws_dash["AG1"], ws_dash["AH1"], ws_dash["AI1"] = "Periodo", "Efectividad (pp)", "Productividad/Hora"
    ws_dash["AG2"], ws_dash["AH2"], ws_dash["AI2"] = "='Análisis'!$B$6", "='Análisis'!$B$52*100", "='Análisis'!$B$54"
    ws_dash["AG3"], ws_dash["AH3"], ws_dash["AI3"] = "='Análisis'!$B$7", "='Análisis'!$C$52*100", "='Análisis'!$C$54"

    chart = BarChart()
    chart.type = "bar"
    chart.title = "Top analistas por seguimientos"
    chart.add_data(Reference(ws_dash, min_col=28, min_row=1, max_row=11), titles_from_data=True)
    chart.set_categories(Reference(ws_dash, min_col=27, min_row=2, max_row=11))
    chart.height, chart.width = 8, 15
    ws_dash.add_chart(chart, "F20")

    donut = DoughnutChart()
    donut.title = "Dotación activa vs. retirada"
    donut.add_data(Reference(ws_dash, min_col=31, min_row=1, max_row=3), titles_from_data=True)
    donut.set_categories(Reference(ws_dash, min_col=30, min_row=2, max_row=3))
    donut.holeSize = 58
    donut.height, donut.width = 8, 11
    ws_dash.add_chart(donut, "M20")

    comp_chart = BarChart()
    comp_chart.type = "col"
    comp_chart.title = "Efectividad vs. productividad por periodo"
    comp_chart.add_data(Reference(ws_dash, min_col=34, min_row=1, max_col=35, max_row=3), titles_from_data=True)
    comp_chart.set_categories(Reference(ws_dash, min_col=33, min_row=2, max_row=3))
    comp_chart.height, comp_chart.width = 8, 15
    ws_dash.add_chart(comp_chart, "F36")

    ws_dash.merge_cells("M36:R36")
    ws_dash["M36"] = "Comparativo A/B"
    ws_dash["M36"].fill = PatternFill("solid", fgColor="111827")
    ws_dash["M36"].font = Font(color="FFFFFF", bold=True)
    ws_dash["M36"].alignment = Alignment(horizontal="center")
    for r in range(37, 47):
        source_row = 45 if r == 37 else r + 8
        for c in range(13, 18):
            ws_dash.cell(r, c).value = f"='Análisis'!{ws_analysis.cell(source_row, c - 12).coordinate}"
            ws_dash.cell(r, c).fill = PatternFill("solid", fgColor="2B3042" if r == 37 else "FFFFFF")
            ws_dash.cell(r, c).font = Font(color="FFFFFF" if r == 37 else "111827", bold=r == 37)
            ws_dash.cell(r, c).border = thin_border()

    ws_dash.merge_cells("M49:R49")
    ws_dash["M49"] = "Semáforos"
    ws_dash["M49"].fill = PatternFill("solid", fgColor="202638")
    ws_dash["M49"].font = Font(color="FFFFFF", bold=True)
    ws_dash["M49"].alignment = Alignment(horizontal="center")
    for idx, source_row in enumerate(range(60, 65), start=50):
        ws_dash.merge_cells(start_row=idx, start_column=13, end_row=idx, end_column=14)
        ws_dash.merge_cells(start_row=idx, start_column=15, end_row=idx, end_column=18)
        ws_dash.cell(idx, 13).value = f"='Análisis'!B{source_row}"
        ws_dash.cell(idx, 15).value = f"='Análisis'!A{source_row}&\" · \"&'Análisis'!C{source_row}"
        for c in range(13, 19):
            ws_dash.cell(idx, c).fill = PatternFill("solid", fgColor="FFFFFF")
            ws_dash.cell(idx, c).font = Font(color="111827", bold=c < 15)
            ws_dash.cell(idx, c).border = thin_border()
            ws_dash.cell(idx, c).alignment = Alignment(vertical="center", wrap_text=True)

    for col in range(27, 36):
        ws_dash.column_dimensions[get_column_letter(col)].width = 2
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except Exception:
        pass

    output = OUTPUT_DIR / f"Dashboard_Monitoreo_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    wb.save(output)
    return output


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(STATIC_DIR), **kwargs)

    def json_response(self, payload, status=200) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/health":
            self.json_response({"ok": True, "rowCount": row_count()})
            return
        if parsed.path == "/api/filters":
            self.json_response(get_filters())
            return
        if parsed.path == "/api/dashboard":
            self.json_response(build_dashboard(parse_filters(parse_qs(parsed.query))))
            return
        if parsed.path == "/api/export":
            try:
                output = build_export(parse_filters(parse_qs(parsed.query)))
                data = output.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f'attachment; filename="{output.name}"')
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            except Exception as exc:
                self.json_response({"error": str(exc)}, 500)
            return
        super().do_GET()

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/import/preview":
            form = cgi.FieldStorage(fp=self.rfile, headers=self.headers, environ={"REQUEST_METHOD": "POST", "CONTENT_TYPE": self.headers.get("Content-Type")})
            file_item = form["file"] if "file" in form else None
            if file_item is None or not getattr(file_item, "filename", ""):
                self.json_response({"error": "No se recibió archivo."}, 400)
                return
            upload_id = uuid.uuid4().hex
            safe_name = re.sub(r"[^A-Za-z0-9_.-]", "_", Path(file_item.filename).name)
            target = UPLOAD_DIR / f"{upload_id}_{safe_name}"
            with target.open("wb") as handle:
                shutil.copyfileobj(file_item.file, handle)
            parsed_book = parse_workbook(target)
            PREVIEW_CACHE[upload_id] = {"path": str(target), "filename": safe_name, "created": time.time()}
            sources = []
            for period in parsed_book["periodSources"]:
                sources.append({**period, "existingRows": existing_count_for_period(period["periodKey"])})
            self.json_response({
                "uploadId": upload_id,
                "filename": safe_name,
                "rowCount": len(parsed_book["records"]),
                "periodSources": sources,
                "errors": parsed_book["errors"],
                "sampleRows": parsed_book["sampleRows"],
            })
            return

        if parsed.path == "/api/import/commit":
            length = int(self.headers.get("Content-Length", "0"))
            body = self.rfile.read(length)
            payload = json.loads(body or b"{}")
            cached = PREVIEW_CACHE.get(payload.get("uploadId"))
            if not cached:
                self.json_response({"error": "La vista previa expiró. Vuelve a subir el archivo."}, 404)
                return
            parsed_book = parse_workbook(Path(cached["path"]), payload.get("mappings") or {})
            conflicts = [
                period["periodKey"]
                for period in parsed_book["periodSources"]
                if existing_count_for_period(period["periodKey"]) > 0
            ]
            if conflicts:
                self.json_response({
                    "error": "No se guardó la carga porque uno o más trimestres ya existen.",
                    "conflicts": conflicts,
                    "message": "Elimina primero esos trimestres desde la sección Calidad > Periodos cargados.",
                }, 409)
                return
            result = commit_import(cached["filename"], parsed_book["records"], False)
            try:
                Path(cached["path"]).unlink(missing_ok=True)
            except Exception:
                pass
            PREVIEW_CACHE.pop(payload.get("uploadId"), None)
            self.json_response({**result, "filters": get_filters()})
            return

        if parsed.path == "/api/period/delete":
            length = int(self.headers.get("Content-Length", "0"))
            body = self.rfile.read(length)
            payload = json.loads(body or b"{}")
            period_key = clean_text(payload.get("periodKey"))
            if not period_key:
                self.json_response({"error": "Falta periodKey."}, 400)
                return
            result = delete_period(period_key)
            self.json_response({**result, "filters": get_filters()})
            return

        if parsed.path == "/api/settings":
            length = int(self.headers.get("Content-Length", "0"))
            body = self.rfile.read(length)
            payload = json.loads(body or b"{}")
            settings = update_settings(payload)
            self.json_response({"settings": settings, "filters": get_filters()})
            return

        self.json_response({"error": "Ruta no encontrada."}, 404)


def main() -> None:
    ensure_dirs()
    init_db()
    seed_if_empty()
    port = int(os.environ.get("PORT", "8000"))
    server = ThreadingHTTPServer(("0.0.0.0", port), Handler)
    print(f"App lista en http://localhost:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()
