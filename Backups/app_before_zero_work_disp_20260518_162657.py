from __future__ import annotations

import argparse
import base64
import csv
import ctypes
import json
import math
import mimetypes
import os
import shutil
import socket
import sqlite3
import subprocess
import sys
import tempfile
import threading
import unicodedata
import webbrowser
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from tkinter import BOTH, END, HORIZONTAL, LEFT, RIGHT, TOP, W, X, Y, filedialog, messagebox, ttk
import tkinter as tk
from urllib.parse import quote_plus, urljoin, urlparse
from urllib.request import Request, urlopen, urlretrieve

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from PIL import Image, ImageDraw, ImageFont, ImageOps, ImageTk
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.util import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, legal, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.pdfgen import canvas as pdf_canvas
from reportlab.platypus import Image as PdfImage, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

try:
    import fitz
except Exception:
    fitz = None

try:
    import xlrd
except Exception:
    xlrd = None


APP_NAME = "MGA Mantenimiento"
APP_VERSION = "1.3.11"
DB_NAME = "mga_mantenimiento.db"
CONFIG_NAME = "mga_config.json"
APP_DATA_DIR_NAME = "MGA Mantenimiento"
DEFAULT_EXCEL = r"C:\xampp\htdocs\reportes kpi\Reporte Diario de KPI's Mantenimiento Providencia Mayo 2026.xlsm"
DEFAULT_MONTHLY_TEMPLATE = r"C:\Users\Dell\Desktop\reporte mensual abril\Reporte Mensual Abril.pptx"
DEFAULT_TIRE_PPT_TEMPLATE = r"C:\Users\Dell\Desktop\Llantas RETRO 009.pptx"
LOGO_PATH = "assets/logo_mga.png"
ICON_PATH = "assets/logo_mga.ico"
MONTHLY_REPORT_TEMPLATE_ASSET = "assets/monthly_report_template.pptx"
TIRE_REPORT_TEMPLATE_PATH = "assets/tire_report_template.pptx"
APP_USER_MODEL_ID = "MGA.Mantenimiento.Desktop"
MGA_BLUE = "#0b2f6f"
MGA_BLUE_DARK = "#071f49"
MGA_BLUE_LIGHT = "#e8f0ff"
MGA_RED = "#e11d48"
MGA_RED_DARK = "#be123c"
MGA_TEAL = "#00a6a6"
MGA_TEAL_DARK = "#008b8b"
MGA_BG = "#f3f6fa"
MGA_SURFACE = "#ffffff"
MGA_SURFACE_ALT = "#f8fafc"
MGA_BORDER = "#cfd8e3"
MGA_TEXT = "#243244"
MGA_MUTED = "#64748b"
MGA_SUCCESS = "#15803d"
MGA_WARNING = "#b45309"
MONTH_NAMES = [
    "Enero",
    "Febrero",
    "Marzo",
    "Abril",
    "Mayo",
    "Junio",
    "Julio",
    "Agosto",
    "Septiembre",
    "Octubre",
    "Noviembre",
    "Diciembre",
]
MONTH_NAME_TO_NUMBER = {name: idx + 1 for idx, name in enumerate(MONTH_NAMES)}
OIL_FIELDS = [
    ("Aceite Motor 15W40", "oil_motor_15w40"),
    ("Aceite HCO ISO 68", "oil_hco_iso68"),
    ("Aceite Trans. SAE 30", "oil_trans_sae30"),
    ("Aceite SAE 50", "oil_sae50"),
    ("Aceite 85W140", "oil_85w140"),
    ("ALMO", "almo_liters"),
    ("Refrigerante", "coolant_liters"),
]
OIL_DB_COLUMNS = [key for _label, key in OIL_FIELDS]
LUBRICANT_FIELDS = [("Aceite sin clasificar", "oil_liters"), *OIL_FIELDS]
SERVICE_LUBRICANT_FIELDS = [
    ("Aceite Hidraulico ISO VG 46", "oil_hyd_iso46"),
    ("Aceite Hidraulico ISO VG 100", "oil_hyd_iso100"),
    ("Aceite Compresor ISO 32", "oil_compressor_iso32"),
    ("Aceite perforadora Montabert HC", "oil_montabert_hc"),
]
LUBRICANT_CATALOG_FIELDS = [*LUBRICANT_FIELDS, *SERVICE_LUBRICANT_FIELDS]
LUBRICANT_PRESENTATIONS = [
    ("Tambor", 208),
    ("Cubeta", 19),
    ("Garrafa", 20),
    ("Litro", 1),
    ("Granel", 1),
]
TIRE_POSITIONS = ["DD", "DI", "TD", "TI", "EJE 1", "EJE 2", "REFACCION"]
GENERIC_TIRE_CODES = {"", "S/N", "SN", "S N", "SIN SERIE", "SIN NUMERO", "SIN NUMERO DE SERIE", "N/A", "NA"}
LUBRICANT_ORDER_BUFFER_PER_WEEK = 0.05
OIL_REPORT_COLUMNS = [
    ("Motor 15W40", "oil_motor_15w40"),
    ("ISO 68", "oil_hco_iso68"),
    ("SAE 30", "oil_trans_sae30"),
    ("SAE 50", "oil_sae50"),
    ("85W140", "oil_85w140"),
]
OIL_REPORT_GROUPS = ["BARRENACION", "REZAGADO", "UTILITARIO"]
KPI_FORMAT_OIL_GROUP = "KPI Aceites"
KPI_FORMAT_TIRE_GROUP = "KPI Llantas"
KPI_FORMAT_GROUPS = [
    "Equipos de Barrenacion",
    "Equipos de Rezagado",
    "Todos los equipos",
    KPI_FORMAT_OIL_GROUP,
    KPI_FORMAT_TIRE_GROUP,
]
MONTH_SHORT_NAMES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
WORK_ORDER_PRIORITY = ["Inmediato", "24 Hrs", "36 Hrs", "Mas de 1 semana"]
WORK_ORDER_MAINTENANCE_TYPES = ["Preventivo", "Correctivo", "Nueva instalacion", "No programado", "Otro"]
WORK_ORDER_ATTRIBUTES = [
    "Estructural",
    "Frenos",
    "Eje motriz",
    "Eje rodaje",
    "Electrico",
    "Motor",
    "Mangueras",
    "Hidraulico",
    "Transmision",
    "Fugas",
    "Otro",
]
WORK_ORDER_SERVICE_MACHINERY = ["", "PM1=250", "PM2=500", "PM3=750", "PM4=1000"]
WORK_ORDER_SERVICE_TRACTOS = ["", "10,000 KM", "25,000 KM"]
WORK_ORDER_STATUS = ["Abierta", "En proceso", "Terminada", "Cancelada"]
CAPTURE_SHIFTS = ["Turno 1", "Turno 2", "General"]
SERVICE_EXECUTION_REASONS = ["Servicio normal", "Servicio adelantado", "Servicio vencido", "Correccion de registro"]
SERVICE_EXECUTION_OIL_FIELDS = [
    ("15W40 L", "oil_motor_15w40", "oil_motor_15w40"),
    ("Hidraulico L", "oil_hydraulic", "oil_hco_iso68"),
    ("Transmision L", "oil_transmission", "oil_trans_sae30"),
    ("Diferencial L", "oil_differential", "oil_85w140"),
    ("Anticongelante L", "coolant_liters", "coolant_liters"),
    ("ATF L", "atf_liters", "oil_trans_sae30"),
]
FILTER_SERVICE_INTERVALS = ["250H", "500H", "750H", "1000H"]
FILTER_UNITS = ["PZA", "JGO", "LT", "GL", "KIT"]
DONALDSON_HOME_URL = "https://shop.donaldson.com/store/es-mx/home"
DONALDSON_SEARCH_URL = "https://shop.donaldson.com/store/es-mx/search?Ntt="
REQUISITION_PRIORITIES = ["URGENTE", "ORDINARIA"]
REQUISITION_RECOMMENDATIONS = ["ORIGINAL", "FABRICACION LOCAL"]
REQUISITION_STATUS = ["Abierta", "Autorizada", "Surtida", "Cancelada"]
REQUISITION_UNITS = ["PZA", "JGO", "KIT", "LTS", "MTS", "COSTAL", "SERVICIO"]
DEFAULT_REQUISITION_TEMPLATE = r"C:\Users\Dell\Desktop\REQUIS\MGA_0016-Requisicion De Insumos mga 2024 (3)_automatizado.xlsm"
DEFAULT_REQUISITION_PDF_TEMPLATE = r"C:\Users\Dell\Desktop\REQUIS\PDF\REQ-0007.pdf"
REQUISITION_PDF_TEMPLATE_ASSET = "assets/requisition_template.pdf"
AVAILABILITY_REPORT_LEFT_TITLE = "0"
AVAILABILITY_REPORT_PROJECT = "PROYECTO PROVIDENCIA"
AVAILABILITY_CONDITIONS = [
    "DISPONIBLE",
    "FUERA DE SERVICIO",
    "OPERATIVA",
    "STAND BY",
    "EN REPARACION",
]
AVAILABILITY_CATEGORIES = [
    "BARRENACION",
    "ANCLAJE",
    "SCOOP TRAM",
    "RETROEXCAVADORAS",
    "ACARREO",
    "VEHICULOS LIGEROS",
]
AVAILABILITY_TEMPLATE_ROWS = [
    ("BARRENACION", "jumbo joy", "JL-19", "DISPONIBLE", "", 0),
    ("BARRENACION", "jumbo dd311 sandvick", "JL-15", "DISPONIBLE", "", 0),
    ("BARRENACION", "jumbo canon", "JL-24", "FUERA DE SERVICIO", "cable de retroceso dañado (en espera de cable con la REQ022517)", 0),
    ("BARRENACION", "jumbo sandvick dd311", "JL-25", "DISPONIBLE", "", 0),
    ("ANCLAJE", "anclador canon", "JA-04", "DISPONIBLE", "", 0),
    ("ANCLAJE", "anclador resemin", "JA-07", "DISPONIBLE", "PEDIR BOBINA DE CILINDROS DE MOVIMIENTOS", 0),
    ("SCOOP TRAM", "caterpillar 1600", "ST-25", "FUERA DE SERVICIO", "CONTINUAR ARMADO Y REVISIONES", 1),
    ("SCOOP TRAM", "caterpillar 1600", "ST-39", "DISPONIBLE", "", 0),
    ("SCOOP TRAM", "caterpillar 1300", "ST-18", "FUERA DE SERVICIO", "SE PROGRAMA EN TURNO DE 2DA LAVAR ENFRIADORES, FALATA DE LLANTA POSICION 2", 0),
    ("SCOOP TRAM", "caterpillar 1300", "ST-36", "DISPONIBLE", "", 0),
    ("SCOOP TRAM", "st 1030 epiroc", "ST-31", "FUERA DE SERVICIO", "EN ESPERA DE TCU", 0),
    ("RETROEXCAVADORAS", "caterpillar 416f2", "RE-09", "DISPONIBLE", "", 0),
    ("RETROEXCAVADORAS", "caterpillar 416f2", "RE-10", "FUERA DE SERVICIO", "PERSONAL DE MADISA RETIRO LA BOMBA DIESEL Y REALIZO PM1( SE LLEVO BOMBA PARA LLEVAR A LABORATORIO)", 0),
    ("ACARREO", "camion bajo perfil", "CBP-01", "DISPONIBLE", "", 1),
    ("ACARREO", "camion convencional", "MG-044", "FUERA DE SERVICIO", "EN ESPERA BOMBA DE CLOUTCH", 0),
    ("ACARREO", "camion convencional", "MG-105", "FUERA DE SERVICIO", "DAÑO EN COLLARIN DE CLUTCH", 0),
    ("ACARREO", "camion polvorera", "MG-085", "FUERA DE SERVICIO", "POR SATELITES PLANETARIOS EN DIFERENCIAL", 0),
    ("ACARREO", "camion de personal", "MG -033", "DISPONIBLE", "", 0),
    ("VEHICULOS LIGEROS", "toyota hilux", "MG-113", "DISPONIBLE", "", 1),
    ("VEHICULOS LIGEROS", "toyota hilux", "MG-121", "DISPONIBLE", "", 0),
    ("VEHICULOS LIGEROS", "mitsubishi", "MG-086", "OPERATIVA", "POSENFRIADOR TAPADO", 1),
]
METER_TYPE_PREFERRED_ORDER = ["MOTOR", "DIESEL", "ELECTRICO", "COMPRESOR", "PERCUSION", "KILOMETROS", "DIAS", "HOROMETRO"]
SERVICE_FAMILY_PREFERRED_ORDER = ["JUMBO", "SCOOP", "RETRO"]
CONFIG_DEFAULTS = {
    "UNIDAD": "Providencia",
    "META_DISPONIBILIDAD": "85",
    "META_UTILIZACION": "75",
    "META_TMEF": "8",
    "META_TMPR": "4",
    "META_CUMPLIMIENTO_PM": "90",
    "META_CUMPLIMIENTO_PLAN": "90",
    "HORAS_TURNO": "9",
    "TURNOS_DIA": "2",
}
CONFIG_FIELDS = [
    ("Unidad / proyecto", "UNIDAD", "text", "Nombre usado en reportes y encabezados."),
    ("Meta disponibilidad %", "META_DISPONIBILIDAD", "float", "Meta para KPI de disponibilidad."),
    ("Meta utilizacion %", "META_UTILIZACION", "float", "Meta para KPI de utilizacion."),
    ("Meta TMEF horas", "META_TMEF", "float", "Meta de tiempo medio entre fallas."),
    ("Meta TMPR horas", "META_TMPR", "float", "Meta de tiempo medio para reparar."),
    ("Meta cumplimiento PM %", "META_CUMPLIMIENTO_PM", "float", "Meta de preventivos terminados a tiempo."),
    ("Meta cumplimiento plan %", "META_CUMPLIMIENTO_PLAN", "float", "Meta de cumplimiento del plan semanal."),
    ("Horas por turno", "HORAS_TURNO", "float", "Base para horas periodo en KPI."),
    ("Turnos por dia", "TURNOS_DIA", "float", "Base para horas periodo en KPI."),
]
EQUIPMENT_CODE_ALIASES = {
    "JL-004": "JA-004",
    "JL-007": "JA-007",
}
EQUIPMENT_DESCRIPTION_FALLBACKS = {
    "JA-004": "JUMBO ANCLADOR CANNON",
    "JA-007": "JUMBO ANCLADOR RESEMIN",
}


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def app_data_dir() -> Path:
    override = os.environ.get("MGA_MANTENIMIENTO_HOME")
    if override:
        path = Path(override)
    elif getattr(sys, "frozen", False):
        base = os.environ.get("PROGRAMDATA") or str(app_dir())
        path = Path(base) / APP_DATA_DIR_NAME
    else:
        path = app_dir()
    path.mkdir(parents=True, exist_ok=True)
    return path


def app_config_path() -> Path:
    return app_data_dir() / CONFIG_NAME


def default_app_config() -> dict:
    return {
        "db_path": str(app_data_dir() / DB_NAME),
        "update_manifest": "",
        "cloud_url": "",
        "cloud_api_key": "",
    }


def load_app_config() -> dict:
    config = default_app_config()
    path = app_config_path()
    if path.exists():
        try:
            loaded = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                config.update({key: str(value) for key, value in loaded.items() if value is not None})
        except Exception:
            pass
    return config


def save_app_config(config: dict) -> None:
    path = app_config_path()
    merged = default_app_config()
    merged.update(config)
    path.write_text(json.dumps(merged, indent=2, ensure_ascii=False), encoding="utf-8")


def db_path() -> Path:
    configured = Path(load_app_config().get("db_path") or (app_data_dir() / DB_NAME))
    try:
        configured.parent.mkdir(parents=True, exist_ok=True)
    except Exception:
        pass
    template = app_dir() / DB_NAME
    if not configured.exists() and template.exists():
        try:
            if template.resolve() != configured.resolve():
                shutil.copy2(template, configured)
        except Exception:
            pass
    return configured


def resource_path(relative_path: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", app_dir()))
    return base / relative_path


def local_ip() -> str:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
            sock.connect(("8.8.8.8", 80))
            return sock.getsockname()[0]
    except OSError:
        return "127.0.0.1"


def mobile_app_dir() -> Path:
    bundled = resource_path("mobile_app")
    if bundled.exists():
        return bundled
    return app_dir() / "mobile_app"


def mobile_evidence_dir() -> Path:
    path = app_data_dir() / "Evidencias_moviles"
    path.mkdir(parents=True, exist_ok=True)
    return path


def decode_data_url(data_url: str) -> tuple[bytes, str]:
    header, _, payload = data_url.partition(",")
    if not payload:
        raise ValueError("Foto invalida: no se recibio contenido.")
    mime_type = "application/octet-stream"
    if header.startswith("data:"):
        mime_type = header[5:].split(";")[0] or mime_type
    return base64.b64decode(payload), mime_type


def save_mobile_evidence_file(capture_id: int, mobile_id: str, photo: dict) -> tuple[Path, str, str]:
    content, detected_mime = decode_data_url(str(photo.get("data") or ""))
    mime_type = str(photo.get("mime_type") or detected_mime or "application/octet-stream")
    suffix = mimetypes.guess_extension(mime_type) or ".jpg"
    captured_at = str(photo.get("captured_at") or datetime.now().isoformat(timespec="seconds"))
    safe_mobile_id = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in mobile_id)[:80]
    folder = mobile_evidence_dir() / str(capture_id)
    folder.mkdir(parents=True, exist_ok=True)
    index = len(list(folder.glob("*"))) + 1
    path = folder / f"{safe_mobile_id}_{index}{suffix}"
    path.write_bytes(content)
    return path, captured_at, mime_type


def set_windows_app_user_model_id() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_USER_MODEL_ID)
    except Exception:
        pass


def version_tuple(version: str) -> tuple[int, ...]:
    parts = []
    for item in str(version).replace("-", ".").split("."):
        digits = "".join(ch for ch in item if ch.isdigit())
        parts.append(int(digits or 0))
    return tuple(parts or [0])


def is_url(value: str) -> bool:
    return urlparse(value).scheme.lower() in {"http", "https"}


def load_update_manifest(manifest_location: str) -> tuple[dict, str]:
    location = manifest_location.strip()
    if not location:
        raise ValueError("Configura primero la ruta o URL del manifiesto de actualizacion.")
    if is_url(location):
        with urlopen(location, timeout=20) as response:
            data = json.loads(response.read().decode("utf-8"))
        base = location
    else:
        manifest_path = Path(location)
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        base = str(manifest_path.parent)
    if not isinstance(data, dict):
        raise ValueError("El manifiesto de actualizacion no tiene formato valido.")
    return data, base


def resolve_update_source(source: str, base: str) -> str:
    source = source.strip()
    if is_url(source) or Path(source).is_absolute():
        return source
    if is_url(base):
        return urljoin(base, source)
    return str(Path(base) / source)


def download_update_installer(source: str) -> Path:
    target = Path(tempfile.gettempdir()) / Path(urlparse(source).path or source).name
    if target.suffix.lower() != ".exe":
        target = target.with_suffix(".exe")
    if is_url(source):
        urlretrieve(source, target)
    else:
        shutil.copy2(Path(source), target)
    return target


def parse_date(value) -> str | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            pass
    return None


def parse_float(value, default: float | None = None) -> float | None:
    if value is None or value == "":
        return default
    try:
        return float(str(value).replace(",", "."))
    except ValueError:
        return default


def source_value(source, key: str, default=None):
    if hasattr(source, "keys"):
        return source[key] if key in source.keys() else default
    if isinstance(source, dict):
        return source.get(key, default)
    return default


def normalize_capture_shift(value) -> str:
    text = normalize_meter_type(value or "")
    compact = text.replace(" ", "")
    if compact in {"1", "T1", "TURNO1", "PRIMERO", "DIA"}:
        return "Turno 1"
    if compact in {"2", "T2", "TURNO2", "SEGUNDO", "NOCHE"}:
        return "Turno 2"
    if text == "GENERAL":
        return "General"
    return "Turno 1"


def capture_shift_order(value) -> int:
    shift = normalize_capture_shift(value)
    if shift == "Turno 1":
        return 1
    if shift == "Turno 2":
        return 2
    return 0


def capture_lubricant_items(source) -> list[dict]:
    detailed = []
    for label, column in OIL_FIELDS:
        liters = parse_float(source_value(source, column), 0) or 0
        if liters > 0:
            detailed.append({"label": label, "oil_column": column, "liters": liters})
    if detailed:
        return detailed
    total = parse_float(source_value(source, "oil_liters"), 0) or 0
    if total > 0:
        return [{"label": "Aceite sin clasificar", "oil_column": "oil_liters", "liters": total}]
    return []


def service_interval_label(value) -> str:
    interval = parse_float(value, 0) or 0
    if interval <= 0:
        return ""
    return f"{int(interval)}H" if float(interval).is_integer() else f"{interval:g}H"


def lubricant_column_from_text(value: str) -> str:
    text = normalize_meter_type(value)
    compact = text.replace(" ", "").replace("-", "")
    if "MONTABERT" in text or "HC50" in compact or "HC28" in compact or "PERFORADORA" in text:
        return "oil_montabert_hc"
    if "ISO32" in compact or ("COMPRESOR" in text and "ACEITE" in text):
        return "oil_compressor_iso32"
    if "ISO46" in compact or "VG46" in compact:
        return "oil_hyd_iso46"
    if "ISO100" in compact or "VG100" in compact:
        return "oil_hyd_iso100"
    if "15W40" in compact or ("MOTOR" in text and "ACEITE" in text):
        return "oil_motor_15w40"
    if "ISO68" in compact or "HCO" in text or "HIDRAUL" in text:
        return "oil_hco_iso68"
    if "SAE30" in compact or "TRANS" in text:
        return "oil_trans_sae30"
    if "SAE50" in compact:
        return "oil_sae50"
    if "85W140" in compact or "DIFERENCIAL" in text:
        return "oil_85w140"
    if "ALMO" in text:
        return "almo_liters"
    if "REFRIG" in text or "ANTICONG" in text or "COOLANT" in text:
        return "coolant_liters"
    return "oil_liters"


def is_lubricant_service_item(row) -> bool:
    row_keys = row.keys() if hasattr(row, "keys") else []
    item_type = normalize_filter_item_type(source_value(row, "item_type", ""))
    unit = normalize_meter_type(source_value(row, "unit", ""))
    text = " ".join(
        str(source_value(row, key, "") or "")
        for key in ("item_type", "part_number", "donaldson_part", "description", "notes")
        if not row_keys or key in row_keys
    )
    normalized = normalize_meter_type(text)
    if item_type == "Aceite":
        return True
    if unit in {"L", "LT", "LTS", "LITRO", "LITROS"}:
        return True
    return any(token in normalized for token in ("ACEITE", "15W40", "HCO", "ISO 68", "SAE 30", "SAE 50", "85W140", "HIDRAUL", "REFRIG", "ANTICONG"))


def is_generic_tire_code(value: str | None) -> bool:
    text = normalize_meter_type(value or "").replace(".", "").replace("-", " ")
    text = " ".join(text.split())
    compact = text.replace(" ", "")
    return text in GENERIC_TIRE_CODES or compact in {"S/N", "SN", "N/A", "NA"}


def compact_tire_position(value: str | None) -> str:
    text = normalize_meter_type(value or "")
    return text.replace(" ", "") or "SINPOS"


def lubricant_order_buffer_factor(days: int) -> float:
    return 1 + LUBRICANT_ORDER_BUFFER_PER_WEEK * (max(days, 0) / 7)


def lubricant_drum_count(liters: float, drum_liters: float = 208) -> int:
    value = parse_float(liters, 0) or 0
    return int(math.ceil(value / drum_liters)) if value > 0 else 0


def lubricant_system_from_text(value: str) -> str:
    text = normalize_meter_type(value)
    compact = text.replace(" ", "").replace("-", "")
    if "MONTABERT" in text or "PERFORADORA" in text or "HC50" in compact or "HC28" in compact:
        return "Perforadoras"
    if "COMPRESOR" in text:
        return "Compresor"
    if "DIFERENCIAL" in text or "MANDO" in text or "85W140" in compact or "EJE" in text:
        return "Diferenciales/mandos"
    if "TRANSMISION" in text or "SAE30" in compact or "FUNK" in text:
        return "Transmision"
    if "HIDRAUL" in text or "ISO46" in compact or "ISO68" in compact or "ISO100" in compact or "HCO" in text:
        return "Hidraulico"
    if "MOTOR" in text or "15W40" in compact or "C4.4" in compact or "DEUTZ" in text or "CUMMINS" in text:
        return "Motor"
    return "Servicio"


def service_status_rank(status: str | None) -> int:
    return {"VENCIDO": 0, "URGENTE": 1, "PROXIMO": 2, "PROGRAMADO": 3}.get(normalize_meter_type(status), 9)


def normalize_import_key(value) -> str:
    text = str(value or "").strip().lower()
    text = "".join(
        ch for ch in unicodedata.normalize("NFKD", text)
        if not unicodedata.combining(ch)
    )
    return "".join(ch for ch in text if ch.isalnum())


def normalize_part_key(value) -> str:
    text = str(value or "").strip().upper()
    text = "".join(
        ch for ch in unicodedata.normalize("NFKD", text)
        if not unicodedata.combining(ch)
    )
    return "".join(ch for ch in text if ch.isalnum())


FILTER_IMPORT_ALIASES = {
    "equipment": {"equipo", "codigo", "codigoequipo", "noeconomico", "numeconomico", "economico", "maquina"},
    "equipment_description": {"descripcionequipo", "descripciondelequipo", "equipodescripcion", "modelo", "modeloequipo"},
    "family": {"familia", "grupo", "tipoequipo"},
    "service_interval": {"servicio", "intervalo", "intervaloservicio", "intervalopm", "pm", "horas", "serviciopm"},
    "item_type": {"tipo", "tiporefaccion", "tipoparte", "categoria"},
    "part_number": {
        "noparte",
        "nparte",
        "numeroparte",
        "numerodeparte",
        "numerodepartes",
        "numparte",
        "nodeparte",
        "parte",
        "partnumber",
        "refaccion",
        "referencia",
    },
    "donaldson_part": {"donaldson", "equivalentedonaldson", "equivalente", "nodonaldson", "partedonaldson", "refdonaldson"},
    "donaldson_url": {"urldonaldson", "linkdonaldson", "ligadonaldson", "url", "link"},
    "description": {"descripcion", "descripcionrefaccion", "descripcionparte", "filtro", "item", "material", "refacciondescripcion"},
    "quantity": {"cantidad", "cant", "qty"},
    "unit": {"unidad", "um", "uom", "medida"},
    "notes": {"notas", "observaciones", "comentarios"},
}

INVENTORY_IMPORT_ALIASES = {
    "part_number": {
        "noparte",
        "nparte",
        "numeroparte",
        "numerodeparte",
        "numerodepartes",
        "numparte",
        "nodeparte",
        "numero",
        "parte",
        "partnumber",
        "refaccion",
        "referencia",
        "codigo",
        "material",
        "sku",
    },
    "quantity": {"cantidad", "cant", "qty", "existencia", "existencias", "stock", "disponible", "saldo"},
    "description": {"descripcion", "descripcionrefaccion", "descripcionparte", "filtro", "item", "materialdescripcion"},
}


CAPTURE_ASSISTANT_ALIASES = {
    "work_date": {"fecha", "fechacaptura", "fechaoperacion", "workdate", "date"},
    "shift": {"turno", "shift", "jornada"},
    "equipment_code": {
        "equipo",
        "codigo",
        "codigoequipo",
        "noeconomico",
        "numeconomico",
        "economico",
        "maquina",
        "unidad",
    },
    "component_name": {"componente", "sistema", "component", "parteequipo"},
    "hi": {"hi", "horometroinicial", "horainicial", "inicial"},
    "hf": {"hf", "horometrofinal", "horafinal", "final", "horometro"},
    "worked_hours": {"hrstrabajadas", "horastrabajadas", "horasoperacion", "hrsoperacion", "trabajadas"},
    "mp_hours": {"mp", "hrsmp", "horasmp", "mantenimientopreventivo"},
    "mc_hours": {"mc", "hrsmc", "horasmc", "mantenimientocorrectivo"},
    "standby_hours": {"standby", "standbyhours", "standbyhrs", "horasstandby", "hrsstandby", "sb"},
    "stops": {"paradas", "paro", "paros", "noparadas", "numeroparadas"},
    "oil_liters": {"aceite", "aceitetotal", "aceitel", "litrosaceite", "oilliters"},
    "oil_motor_15w40": {"aceitemotor15w40", "motor15w40", "15w40"},
    "oil_hco_iso68": {"aceitehcoiso68", "hcoiso68", "iso68", "hidraulico68"},
    "oil_trans_sae30": {"aceitetranssae30", "transsae30", "sae30", "transmision30"},
    "oil_sae50": {"aceitesae50", "sae50"},
    "oil_85w140": {"aceite85w140", "85w140"},
    "almo_liters": {"almo", "almolitros", "litrosalmo"},
    "coolant_liters": {"refrigerante", "coolant", "anticongelante"},
    "status": {"estatus", "estado", "status", "disponibilidad"},
    "fault": {"falla", "fallareportada", "reportedfailure"},
    "wear": {"desgaste", "wear"},
    "observations": {"observaciones", "comentarios", "notas", "detalle", "detalles"},
}
CAPTURE_ASSISTANT_NUMERIC_FIELDS = {
    "hi",
    "hf",
    "worked_hours",
    "mp_hours",
    "mc_hours",
    "standby_hours",
    "stops",
    "oil_liters",
    *OIL_DB_COLUMNS,
}
CAPTURE_ASSISTANT_UPDATE_FIELDS = [
    "work_date",
    "shift",
    "equipment_id",
    "component_id",
    "hi",
    "hf",
    "worked_hours",
    "mp_hours",
    "mc_hours",
    "standby_hours",
    "stops",
    "oil_liters",
    *OIL_DB_COLUMNS,
    "fault",
    "wear",
    "status",
    "observations",
]


def capture_assistant_field_for(header) -> str | None:
    key = normalize_import_key(header)
    for field, aliases in CAPTURE_ASSISTANT_ALIASES.items():
        if key in aliases:
            return field
    return None


def create_capture_assistant_template(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Capturas"
    headers = [
        "Fecha",
        "Turno",
        "Equipo",
        "Componente",
        "HI",
        "HF",
        "Hrs trabajadas",
        "Hrs MP",
        "Hrs MC",
        "Stand By",
        "Paradas",
        "Aceite total",
        *[label for label, _key in OIL_FIELDS],
        "Estatus",
        "Falla",
        "Desgaste",
        "Observaciones",
    ]
    ws.append(headers)
    ws.append([today_iso(), "Turno 1", "", "", "", "", "", 0, 0, 0, 0, 0, *([0] * len(OIL_FIELDS)), "Disponible", "", "", ""])
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(1, col_idx)
        cell.fill = PatternFill("solid", fgColor="0B2F6F")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(col_idx)].width = max(len(header) + 4, 14)
    ws.freeze_panes = "A2"
    wb.save(path)


def read_capture_assistant_rows(path: Path) -> list[dict]:
    raw_rows = read_tabular_import_rows(path)
    if not raw_rows:
        return []
    header_map: dict[str, int] = {}
    header_index = -1
    for idx, row in enumerate(raw_rows[:30]):
        current: dict[str, int] = {}
        for col_idx, value in enumerate(row):
            field = capture_assistant_field_for(value)
            if field and field not in current:
                current[field] = col_idx
        if "work_date" in current and "equipment_code" in current:
            header_map = current
            header_index = idx
            break
    if header_index < 0:
        raise ValueError("No encontre encabezados validos. La plantilla debe incluir al menos Fecha y Equipo.")

    rows: list[dict] = []
    for row_number, row in enumerate(raw_rows[header_index + 1 :], start=header_index + 2):
        item = {"_row": row_number, "_raw": {}}
        has_value = False
        for field, col_idx in header_map.items():
            value = row[col_idx] if col_idx < len(row) else None
            if value is None:
                continue
            text_value = str(value).strip()
            if text_value == "":
                continue
            item[field] = value
            item["_raw"][field] = text_value
            has_value = True
        if has_value:
            rows.append(item)
    return rows


def filter_import_field_for(header) -> str | None:
    key = normalize_import_key(header)
    for field, aliases in FILTER_IMPORT_ALIASES.items():
        if key in aliases:
            return field
    return None


def inventory_import_field_for(header) -> str | None:
    key = normalize_import_key(header)
    for field, aliases in INVENTORY_IMPORT_ALIASES.items():
        if key in aliases:
            return field
    return None


def normalize_filter_interval(value) -> str:
    text = str(value or "").strip().upper().replace(" ", "")
    if not text:
        return "250H"
    number = parse_float(text.replace("H", ""), None)
    if number is not None:
        return f"{int(number) if number.is_integer() else number:g}H"
    return text


def normalize_filter_item_type(value) -> str:
    text = str(value or "Filtro").strip().capitalize()
    if not text:
        return "Filtro"
    normalized = normalize_import_key(text)
    if normalized in {"filtro", "filter"}:
        return "Filtro"
    if normalized in {"aceite", "oil"}:
        return "Aceite"
    if normalized in {"refaccion", "refacciones", "parte", "part"}:
        return "Refaccion"
    if normalized in {"kit", "juego"}:
        return "Kit"
    return text


def donaldson_search_url(query: str) -> str:
    clean = str(query or "").strip()
    if not clean:
        return DONALDSON_HOME_URL
    return DONALDSON_SEARCH_URL + quote_plus(clean)


def worked_hours_from_meters(hi_value, hf_value, fallback=None) -> float:
    hi = parse_float(hi_value)
    hf = parse_float(hf_value)
    if hi is not None and hf is not None:
        return max(hf - hi, 0)
    return parse_float(fallback, 0) or 0


def clamp_percent(value: float) -> float:
    return max(min(value, 100), 0)


def calculate_kpi_metrics(period_hours, worked_hours, mp_hours, mc_hours, stops, reliability_hours=12) -> dict[str, float]:
    period = max(parse_float(period_hours, 0) or 0, 0)
    worked = max(parse_float(worked_hours, 0) or 0, 0)
    mp = max(parse_float(mp_hours, 0) or 0, 0)
    mc = max(parse_float(mc_hours, 0) or 0, 0)
    stop_count = max(int(parse_float(stops, 0) or 0), 0)
    mission_hours = max(parse_float(reliability_hours, 12) or 0, 0)
    available = max(period - mp - mc, 0)

    availability = clamp_percent((available / period) * 100) if period else 0
    utilization = clamp_percent((worked / available) * 100) if available else 0
    if stop_count:
        tmef = worked / stop_count if worked else 0
        tmpr = mc / stop_count
        reliability = clamp_percent(math.exp(-(mission_hours / tmef)) * 100) if tmef and mission_hours else 0
    else:
        tmef = worked
        tmpr = 0
        reliability = 100 if worked else 0
    return {
        "available": available,
        "availability": availability,
        "utilization": utilization,
        "tmef": tmef,
        "tmpr": tmpr,
        "reliability": reliability,
    }


def today_iso() -> str:
    return date.today().isoformat()


def date_options_around(anchor: str | None = None, days_before: int = 120, days_after: int = 45) -> list[str]:
    anchor_text = parse_date(anchor) or today_iso()
    anchor_date = date.fromisoformat(anchor_text)
    start = anchor_date - timedelta(days=days_before)
    return [(start + timedelta(days=idx)).isoformat() for idx in range(days_before + days_after + 1)]


def canonical_equipment_code(code: str) -> str:
    normalized = (code or "").strip().upper()
    return EQUIPMENT_CODE_ALIASES.get(normalized, normalized)


def equipment_description_for(code: str, description: str | None) -> str:
    text = (description or "").strip()
    return text or EQUIPMENT_DESCRIPTION_FALLBACKS.get(canonical_equipment_code(code), "")


def normalize_meter_type(value: str | None) -> str:
    text = (value or "").strip().upper()
    replacements = {
        "Á": "A",
        "À": "A",
        "É": "E",
        "È": "E",
        "Í": "I",
        "Ó": "O",
        "Ú": "U",
        "Ü": "U",
        "Ñ": "N",
    }
    for source, target in replacements.items():
        text = text.replace(source, target)
    return " ".join(text.split())


def is_real_equipment_code(code: str | None) -> bool:
    text = normalize_meter_type(code)
    if not text:
        return False
    if text in {"HORAS DE OPERACION DIARIAS", "MAQUINA Y/O EQUIPO"}:
        return False
    if " " in text and "-" not in text:
        return False
    return True


def meter_types_from_text(value: str | None) -> list[str]:
    text = normalize_meter_type(value)
    if not text:
        return []
    found: list[str] = []
    checks = [
        ("MOTOR", "MOTOR" in text),
        ("DIESEL", "DIESEL" in text),
        ("ELECTRICO", "ELECT" in text),
        ("COMPRESOR", "COMPRES" in text),
        ("PERCUSION", "PERC" in text or "PERFOR" in text or text in {"PER", "PER 1", "PER 2"}),
        ("KILOMETROS", "KMS" in text or " KM" in f" {text}" or "KILOMET" in text),
        ("DIAS", "DIA" in text),
    ]
    for label, matches in checks:
        if matches and label not in found:
            found.append(label)
    if not found and text != "HOROMETRO":
        found.append(text)
    return found


def meter_types_for_component(meter_type: str | None, component_name: str | None) -> list[str]:
    values: list[str] = []
    configured = normalize_meter_type(meter_type)
    if configured and configured != "HOROMETRO":
        values.extend(meter_types_from_text(configured) or [configured])
    values.extend(meter_types_from_text(component_name))
    unique: list[str] = []
    for value in values:
        if value and value not in unique:
            unique.append(value)
    return unique or ["HOROMETRO"]


def meter_type_label(meter_type: str | None, component_name: str | None) -> str:
    return " / ".join(meter_types_for_component(meter_type, component_name))


def meter_type_filter_values(selected: str | list[str] | tuple[str, ...] | set[str] | None) -> list[str]:
    if selected is None:
        return []
    raw_values = [selected] if isinstance(selected, str) else list(selected)
    values: list[str] = []
    for raw_value in raw_values:
        text = normalize_meter_type(str(raw_value))
        if not text or text == "TODOS":
            return []
        for part in text.replace(",", "+").replace(";", "+").split("+"):
            value = normalize_meter_type(part)
            if value and value != "TODOS" and value not in values:
                values.append(value)
    return values


def meter_type_filter_label(selected: str | list[str] | tuple[str, ...] | set[str] | None) -> str:
    values = meter_type_filter_values(selected)
    return "Todos" if not values else " + ".join(values)


def meter_type_matches(label: str, selected: str | list[str] | tuple[str, ...] | set[str] | None) -> bool:
    selected_values = meter_type_filter_values(selected)
    if not selected_values:
        return True
    label_values = [normalize_meter_type(part) for part in label.split("/")]
    return any(selected_value in label_values for selected_value in selected_values)


def service_family_label(code: str | None, description: str | None, family: str | None) -> str:
    text = normalize_meter_type(f"{code or ''} {description or ''} {family or ''}")
    code_text = normalize_meter_type(code)
    if code_text.startswith(("JA", "JL")) or "JUMBO" in text or "ANCLADOR" in text:
        return "JUMBO"
    if code_text.startswith("ST") or "SCOOP" in text or "CATERPILLAR" in text or "EPIROC" in text or "R1300" in text or "R1600" in text:
        return "SCOOP"
    if code_text.startswith("RET") or "RETRO" in text:
        return "RETRO"
    return normalize_meter_type(family) or "SIN FAMILIA"


def filter_summary_label(selected: str | list[str] | tuple[str, ...] | set[str] | None, default: str = "Todos") -> str:
    values = meter_type_filter_values(selected)
    return default if not values else " + ".join(values)


def service_filter_summary(
    meter_type: str | list[str] | tuple[str, ...] | set[str] | None = None,
    families: str | list[str] | tuple[str, ...] | set[str] | None = None,
    equipment_label: str | None = None,
) -> str:
    parts = []
    meter_text = meter_type_filter_label(meter_type)
    family_text = filter_summary_label(families)
    equipment_text = (equipment_label or "").strip()
    if meter_text != "Todos":
        parts.append(f"Tipo horometro: {meter_text}")
    if family_text != "Todos":
        parts.append(f"Familia: {family_text}")
    if equipment_text and equipment_text != "Todos":
        parts.append(f"Equipo: {equipment_text}")
    return " | ".join(parts)


@dataclass
class ServiceRow:
    equipment_id: int
    component_id: int
    equipment_code: str
    component: str
    meter_type: str
    current_meter: float
    last_service_meter: float
    service_interval: float
    next_service_meter: float
    hours_remaining: float
    projected_date: str | None
    status: str
    equipment_description: str = ""
    equipment_family: str = ""
    daily_average: float = 0
    last_service_date: str = ""


@dataclass
class KpiEquipmentRow:
    code: str
    description: str
    period_hours: float
    mp_hours: float
    mc_hours: float
    worked_hours: float
    stops: int
    availability: float
    utilization: float
    tmef: float
    tmpr: float
    reliability: float
    status: str


@dataclass
class OilEquipmentRow:
    code: str
    description: str
    group: str
    period_hours: float
    worked_hours: float
    oil_motor_15w40: float
    oil_hco_iso68: float
    oil_trans_sae30: float
    oil_sae50: float
    oil_85w140: float


@dataclass
class LubricantStockRow:
    id: int
    name: str
    oil_column: str
    default_presentation: str
    default_liters_per_unit: float
    min_stock_liters: float
    stock_liters: float
    entries_liters: float
    consumption_liters: float
    other_outputs_liters: float


@dataclass
class LubricantOrderRow:
    id: int
    name: str
    oil_column: str
    stock_liters: float
    min_stock_liters: float
    weekly_liters: float
    fortnight_liters: float
    monthly_liters: float
    monthly_history_liters: float
    monthly_service_liters: float
    weekly_order_liters: float
    weekly_order_units: int
    fortnight_order_liters: float
    fortnight_order_units: int
    monthly_order_liters: float
    monthly_order_units: int
    weekly_buffer_liters: float
    fortnight_buffer_liters: float
    monthly_buffer_liters: float
    suggested_liters: float
    suggested_units: int
    presentation: str
    liters_per_unit: float


@dataclass
class LubricantMachineConsumptionRow:
    equipment_code: str
    component: str
    system: str
    lubricant: str
    oil_column: str
    service_interval: str
    projected_dates: str
    status: str
    weekly_liters: float
    fortnight_liters: float
    monthly_liters: float
    weekly_buffer_liters: float
    fortnight_buffer_liters: float
    monthly_buffer_liters: float


@dataclass
class TireRow:
    id: int
    tire_code: str
    equipment_code: str
    position: str
    brand: str
    model: str
    size: str
    install_date: str
    install_meter: float
    current_meter: float
    hours_used: float
    target_life_hours: float
    life_percent: float
    tread_initial: float
    tread_current: float
    pressure_current: float
    status: str
    notes: str
    life_remaining_hours: float
    tread_remaining_percent: float
    control_status: str
    recommendation: str


TIRE_LIFE_WARNING_PERCENT = 80.0
TIRE_LIFE_CRITICAL_PERCENT = 100.0
TIRE_REMAINING_WARNING_HOURS = 250.0
TIRE_TREAD_WARNING_PERCENT = 35.0
TIRE_TREAD_CRITICAL_PERCENT = 20.0


def tire_tread_remaining_percent(tread_initial: float, tread_current: float) -> float:
    if tread_initial <= 0 or tread_current <= 0:
        return 0.0
    return max(min((tread_current / tread_initial) * 100, 100), 0)


def tire_control_status(
    status: str,
    life_percent: float,
    life_remaining_hours: float,
    tread_initial: float,
    tread_current: float,
) -> tuple[str, str]:
    normalized = normalize_meter_type(status)
    has_tread_reference = tread_initial > 0 and tread_current > 0
    tread_remaining = tire_tread_remaining_percent(tread_initial, tread_current)
    if normalized == "BAJA":
        return "BAJA", "Fuera de servicio"
    if normalized == "REPARACION":
        return "REVISION", "Validar reparacion"
    if normalized == "ALMACEN":
        return "ALMACEN", "Disponible en almacen"
    if life_percent >= TIRE_LIFE_CRITICAL_PERCENT or (
        has_tread_reference and tread_remaining <= TIRE_TREAD_CRITICAL_PERCENT
    ):
        return "CRITICA", "Cambiar / dar de baja"
    if tread_initial > 0 and tread_current <= 0:
        return "REVISION", "Capturar piso actual"
    if life_percent >= TIRE_LIFE_WARNING_PERCENT or life_remaining_hours <= TIRE_REMAINING_WARNING_HOURS or (
        has_tread_reference and tread_remaining <= TIRE_TREAD_WARNING_PERCENT
    ):
        return "PROXIMA", "Programar cambio"
    return "OK", "Seguimiento normal"


def tire_condition_matches(row: TireRow, condition_filter: str) -> bool:
    selected = normalize_meter_type(condition_filter)
    if not selected or selected in {"TODAS", "TODO"}:
        return True
    if selected == "CRITICAS":
        return row.control_status == "CRITICA"
    if selected == "PROXIMAS":
        return row.control_status == "PROXIMA"
    if selected == "REVISION":
        return row.control_status == "REVISION"
    if selected in {"ALMACEN", "REPARACION"}:
        return row.control_status == selected
    return row.control_status == selected


class Repository:
    def __init__(self, path: Path):
        self.path = path
        self.conn = sqlite3.connect(path, timeout=30)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA busy_timeout=30000")
        self.init_schema()

    def init_schema(self) -> None:
        self.conn.executescript(
            """
            PRAGMA foreign_keys = ON;

            CREATE TABLE IF NOT EXISTS config (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS equipment (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                code TEXT NOT NULL UNIQUE,
                description TEXT NOT NULL DEFAULT '',
                family TEXT NOT NULL DEFAULT '',
                status TEXT NOT NULL DEFAULT 'DISPONIBLE',
                active INTEGER NOT NULL DEFAULT 1
            );

            CREATE TABLE IF NOT EXISTS component (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                equipment_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                meter_type TEXT NOT NULL DEFAULT 'HOROMETRO',
                current_meter REAL NOT NULL DEFAULT 0,
                service_interval REAL NOT NULL DEFAULT 250,
                last_service_meter REAL NOT NULL DEFAULT 0,
                daily_average REAL NOT NULL DEFAULT 8,
                active INTEGER NOT NULL DEFAULT 1,
                UNIQUE(equipment_id, name),
                FOREIGN KEY(equipment_id) REFERENCES equipment(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS capture (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                captured_at TEXT NOT NULL,
                work_date TEXT NOT NULL,
                shift TEXT NOT NULL DEFAULT 'Turno 1',
                equipment_id INTEGER NOT NULL,
                component_id INTEGER,
                hi REAL,
                hf REAL,
                worked_hours REAL NOT NULL DEFAULT 0,
                mp_hours REAL NOT NULL DEFAULT 0,
                mc_hours REAL NOT NULL DEFAULT 0,
                standby_hours REAL NOT NULL DEFAULT 0,
                stops INTEGER NOT NULL DEFAULT 0,
                oil_liters REAL NOT NULL DEFAULT 0,
                oil_motor_15w40 REAL NOT NULL DEFAULT 0,
                oil_hco_iso68 REAL NOT NULL DEFAULT 0,
                oil_trans_sae30 REAL NOT NULL DEFAULT 0,
                oil_sae50 REAL NOT NULL DEFAULT 0,
                oil_85w140 REAL NOT NULL DEFAULT 0,
                almo_liters REAL NOT NULL DEFAULT 0,
                coolant_liters REAL NOT NULL DEFAULT 0,
                fault TEXT NOT NULL DEFAULT '',
                wear TEXT NOT NULL DEFAULT '',
                status TEXT NOT NULL DEFAULT 'Disponible',
                observations TEXT NOT NULL DEFAULT '',
                FOREIGN KEY(equipment_id) REFERENCES equipment(id) ON DELETE CASCADE,
                FOREIGN KEY(component_id) REFERENCES component(id) ON DELETE SET NULL
            );

            CREATE TABLE IF NOT EXISTS preventive_service (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                equipment_id INTEGER NOT NULL,
                component_id INTEGER NOT NULL,
                service_name TEXT NOT NULL,
                scheduled_meter REAL NOT NULL,
                due_date TEXT,
                completed_date TEXT,
                completed_meter REAL,
                notes TEXT NOT NULL DEFAULT '',
                FOREIGN KEY(equipment_id) REFERENCES equipment(id) ON DELETE CASCADE,
                FOREIGN KEY(component_id) REFERENCES component(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS tire (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tire_code TEXT NOT NULL UNIQUE,
                equipment_id INTEGER,
                position TEXT NOT NULL DEFAULT '',
                brand TEXT NOT NULL DEFAULT '',
                model TEXT NOT NULL DEFAULT '',
                size TEXT NOT NULL DEFAULT '',
                install_date TEXT NOT NULL DEFAULT '',
                install_meter REAL NOT NULL DEFAULT 0,
                current_meter REAL NOT NULL DEFAULT 0,
                target_life_hours REAL NOT NULL DEFAULT 3000,
                tread_initial REAL NOT NULL DEFAULT 0,
                tread_current REAL NOT NULL DEFAULT 0,
                pressure_current REAL NOT NULL DEFAULT 0,
                status TEXT NOT NULL DEFAULT 'Montada',
                notes TEXT NOT NULL DEFAULT '',
                FOREIGN KEY(equipment_id) REFERENCES equipment(id) ON DELETE SET NULL
            );

            CREATE TABLE IF NOT EXISTS tire_event (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tire_id INTEGER NOT NULL,
                event_date TEXT NOT NULL,
                event_type TEXT NOT NULL,
                equipment_id INTEGER,
                position TEXT NOT NULL DEFAULT '',
                meter REAL NOT NULL DEFAULT 0,
                tread_mm REAL NOT NULL DEFAULT 0,
                pressure_psi REAL NOT NULL DEFAULT 0,
                cost REAL NOT NULL DEFAULT 0,
                notes TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY(tire_id) REFERENCES tire(id) ON DELETE CASCADE,
                FOREIGN KEY(equipment_id) REFERENCES equipment(id) ON DELETE SET NULL
            );

            CREATE TABLE IF NOT EXISTS work_order (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_number TEXT NOT NULL UNIQUE,
                created_at TEXT NOT NULL,
                work_date TEXT NOT NULL,
                supervisor TEXT NOT NULL DEFAULT '',
                mechanic TEXT NOT NULL DEFAULT '',
                assistant TEXT NOT NULL DEFAULT '',
                start_time TEXT NOT NULL DEFAULT '',
                end_time TEXT NOT NULL DEFAULT '',
                estimated_time TEXT NOT NULL DEFAULT '',
                shift TEXT NOT NULL DEFAULT '',
                location TEXT NOT NULL DEFAULT '',
                equipment_id INTEGER,
                component_id INTEGER,
                equipment_model TEXT NOT NULL DEFAULT '',
                serial_number TEXT NOT NULL DEFAULT '',
                motor TEXT NOT NULL DEFAULT '',
                equipment_number TEXT NOT NULL DEFAULT '',
                diesel_meter REAL NOT NULL DEFAULT 0,
                electric_meter REAL NOT NULL DEFAULT 0,
                percussion_hours REAL NOT NULL DEFAULT 0,
                compressor_hours REAL NOT NULL DEFAULT 0,
                priority TEXT NOT NULL DEFAULT '',
                maintenance_type TEXT NOT NULL DEFAULT '',
                attribute TEXT NOT NULL DEFAULT '',
                service_machinery TEXT NOT NULL DEFAULT '',
                service_tractos TEXT NOT NULL DEFAULT '',
                oil_motor_15w40 REAL NOT NULL DEFAULT 0,
                oil_hydraulic REAL NOT NULL DEFAULT 0,
                oil_transmission REAL NOT NULL DEFAULT 0,
                oil_differential REAL NOT NULL DEFAULT 0,
                coolant_liters REAL NOT NULL DEFAULT 0,
                atf_liters REAL NOT NULL DEFAULT 0,
                instructions TEXT NOT NULL DEFAULT '',
                reported_failure TEXT NOT NULL DEFAULT '',
                correction TEXT NOT NULL DEFAULT '',
                other_failures TEXT NOT NULL DEFAULT '',
                status TEXT NOT NULL DEFAULT 'Abierta',
                FOREIGN KEY(equipment_id) REFERENCES equipment(id) ON DELETE SET NULL,
                FOREIGN KEY(component_id) REFERENCES component(id) ON DELETE SET NULL
            );

            CREATE TABLE IF NOT EXISTS service_filter (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                equipment_id INTEGER NOT NULL,
                service_interval TEXT NOT NULL,
                item_type TEXT NOT NULL DEFAULT 'Filtro',
                part_number TEXT NOT NULL DEFAULT '',
                donaldson_part TEXT NOT NULL DEFAULT '',
                donaldson_url TEXT NOT NULL DEFAULT '',
                description TEXT NOT NULL DEFAULT '',
                quantity REAL NOT NULL DEFAULT 1,
                unit TEXT NOT NULL DEFAULT 'PZA',
                notes TEXT NOT NULL DEFAULT '',
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(equipment_id) REFERENCES equipment(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS filter_inventory (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                part_number TEXT NOT NULL UNIQUE,
                quantity REAL NOT NULL DEFAULT 0,
                description TEXT NOT NULL DEFAULT '',
                source_file TEXT NOT NULL DEFAULT '',
                imported_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS lubricant_product (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                oil_column TEXT NOT NULL UNIQUE,
                default_presentation TEXT NOT NULL DEFAULT 'Tambor',
                default_liters_per_unit REAL NOT NULL DEFAULT 208,
                min_stock_liters REAL NOT NULL DEFAULT 0,
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS lubricant_movement (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                movement_date TEXT NOT NULL,
                movement_type TEXT NOT NULL,
                product_id INTEGER NOT NULL,
                capture_id INTEGER,
                presentation TEXT NOT NULL DEFAULT '',
                units REAL NOT NULL DEFAULT 0,
                liters_per_unit REAL NOT NULL DEFAULT 0,
                liters REAL NOT NULL DEFAULT 0,
                reference TEXT NOT NULL DEFAULT '',
                supplier TEXT NOT NULL DEFAULT '',
                notes TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY(product_id) REFERENCES lubricant_product(id) ON DELETE CASCADE,
                FOREIGN KEY(capture_id) REFERENCES capture(id) ON DELETE CASCADE
            );

            CREATE INDEX IF NOT EXISTS idx_lubricant_movement_date ON lubricant_movement(movement_date);
            CREATE INDEX IF NOT EXISTS idx_lubricant_movement_capture ON lubricant_movement(capture_id);

            CREATE TABLE IF NOT EXISTS requisition (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                folio TEXT NOT NULL UNIQUE,
                created_at TEXT NOT NULL,
                request_date TEXT NOT NULL DEFAULT '',
                authorization_date TEXT NOT NULL DEFAULT '',
                equipment TEXT NOT NULL DEFAULT '',
                cost_center TEXT NOT NULL DEFAULT '',
                request_area TEXT NOT NULL DEFAULT '',
                location TEXT NOT NULL DEFAULT '',
                requesting_unit TEXT NOT NULL DEFAULT '',
                operating_unit TEXT NOT NULL DEFAULT '',
                work_order_id INTEGER,
                priority TEXT NOT NULL DEFAULT 'URGENTE',
                recommendation TEXT NOT NULL DEFAULT 'ORIGINAL',
                status TEXT NOT NULL DEFAULT 'Abierta',
                notes TEXT NOT NULL DEFAULT '',
                FOREIGN KEY(work_order_id) REFERENCES work_order(id) ON DELETE SET NULL
            );

            CREATE TABLE IF NOT EXISTS requisition_item (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                requisition_id INTEGER NOT NULL,
                quantity REAL NOT NULL DEFAULT 1,
                unit TEXT NOT NULL DEFAULT 'PZA',
                part_number TEXT NOT NULL DEFAULT '',
                description TEXT NOT NULL DEFAULT '',
                sort_order INTEGER NOT NULL DEFAULT 0,
                active INTEGER NOT NULL DEFAULT 1,
                FOREIGN KEY(requisition_id) REFERENCES requisition(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS capture_evidence (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                capture_id INTEGER NOT NULL,
                file_path TEXT NOT NULL,
                file_name TEXT NOT NULL DEFAULT '',
                mime_type TEXT NOT NULL DEFAULT '',
                captured_at TEXT NOT NULL DEFAULT '',
                source TEXT NOT NULL DEFAULT 'mobile',
                created_at TEXT NOT NULL,
                FOREIGN KEY(capture_id) REFERENCES capture(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS availability_report_row (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                category TEXT NOT NULL DEFAULT '',
                equipment TEXT NOT NULL DEFAULT '',
                eco TEXT NOT NULL DEFAULT '',
                condition TEXT NOT NULL DEFAULT 'DISPONIBLE',
                observations TEXT NOT NULL DEFAULT '',
                highlight_observation INTEGER NOT NULL DEFAULT 0,
                sort_order INTEGER NOT NULL DEFAULT 0,
                active INTEGER NOT NULL DEFAULT 1
            );

            CREATE TABLE IF NOT EXISTS mobile_sync_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                mobile_id TEXT NOT NULL UNIQUE,
                capture_id INTEGER NOT NULL,
                source_device TEXT NOT NULL DEFAULT '',
                user_name TEXT NOT NULL DEFAULT '',
                payload_json TEXT NOT NULL DEFAULT '',
                synced_at TEXT NOT NULL,
                FOREIGN KEY(capture_id) REFERENCES capture(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS assistant_change_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                source_file TEXT NOT NULL DEFAULT '',
                action TEXT NOT NULL DEFAULT '',
                capture_id INTEGER,
                equipment_code TEXT NOT NULL DEFAULT '',
                work_date TEXT NOT NULL DEFAULT '',
                shift TEXT NOT NULL DEFAULT '',
                summary TEXT NOT NULL DEFAULT '',
                payload_json TEXT NOT NULL DEFAULT '',
                FOREIGN KEY(capture_id) REFERENCES capture(id) ON DELETE SET NULL
            );
            """
        )
        for key, value in CONFIG_DEFAULTS.items():
            self.conn.execute("INSERT OR IGNORE INTO config(key, value) VALUES(?, ?)", (key, value))
        self.ensure_capture_shift_column()
        self.ensure_capture_oil_columns()
        self.ensure_component_active()
        self.ensure_component_meter_type()
        self.ensure_work_order_component_column()
        self.ensure_requisition_work_order_column()
        self.ensure_service_filter_donaldson_columns()
        self.ensure_lubricant_schema()
        self.ensure_availability_seed()
        self.conn.commit()

    def ensure_capture_shift_column(self) -> None:
        existing = {
            row["name"]
            for row in self.conn.execute("PRAGMA table_info(capture)").fetchall()
        }
        if "shift" not in existing:
            self.conn.execute("ALTER TABLE capture ADD COLUMN shift TEXT NOT NULL DEFAULT 'General'")

    def ensure_capture_oil_columns(self) -> None:
        existing = {
            row["name"]
            for row in self.conn.execute("PRAGMA table_info(capture)").fetchall()
        }
        for column in OIL_DB_COLUMNS:
            if column not in existing:
                self.conn.execute(f"ALTER TABLE capture ADD COLUMN {column} REAL NOT NULL DEFAULT 0")

    def ensure_component_active(self) -> None:
        existing = {
            row["name"]
            for row in self.conn.execute("PRAGMA table_info(component)").fetchall()
        }
        if "active" not in existing:
            self.conn.execute("ALTER TABLE component ADD COLUMN active INTEGER NOT NULL DEFAULT 1")

    def ensure_component_meter_type(self) -> None:
        existing = {
            row["name"]
            for row in self.conn.execute("PRAGMA table_info(component)").fetchall()
        }
        if "meter_type" not in existing:
            self.conn.execute("ALTER TABLE component ADD COLUMN meter_type TEXT NOT NULL DEFAULT 'HOROMETRO'")
        rows = self.conn.execute(
            "SELECT id, name, meter_type FROM component WHERE meter_type='' OR meter_type='HOROMETRO' OR meter_type IS NULL"
        ).fetchall()
        for row in rows:
            inferred = meter_types_for_component("", row["name"])[0]
            if inferred != "HOROMETRO":
                self.conn.execute("UPDATE component SET meter_type=? WHERE id=?", (inferred, row["id"]))

    def ensure_work_order_component_column(self) -> None:
        existing = {
            row["name"]
            for row in self.conn.execute("PRAGMA table_info(work_order)").fetchall()
        }
        if "component_id" not in existing:
            self.conn.execute("ALTER TABLE work_order ADD COLUMN component_id INTEGER REFERENCES component(id) ON DELETE SET NULL")

    def ensure_requisition_work_order_column(self) -> None:
        existing = {
            row["name"]
            for row in self.conn.execute("PRAGMA table_info(requisition)").fetchall()
        }
        if "work_order_id" not in existing:
            self.conn.execute("ALTER TABLE requisition ADD COLUMN work_order_id INTEGER REFERENCES work_order(id) ON DELETE SET NULL")
        for row in self.conn.execute("SELECT id, order_number FROM work_order WHERE order_number <> ''").fetchall():
            marker = f"%OT {row['order_number']}%"
            self.conn.execute(
                """
                UPDATE requisition
                SET work_order_id=?
                WHERE work_order_id IS NULL
                  AND notes LIKE ?
                """,
                (row["id"], marker),
            )

    def ensure_service_filter_donaldson_columns(self) -> None:
        existing = {
            row["name"]
            for row in self.conn.execute("PRAGMA table_info(service_filter)").fetchall()
        }
        if "donaldson_part" not in existing:
            self.conn.execute("ALTER TABLE service_filter ADD COLUMN donaldson_part TEXT NOT NULL DEFAULT ''")
        if "donaldson_url" not in existing:
            self.conn.execute("ALTER TABLE service_filter ADD COLUMN donaldson_url TEXT NOT NULL DEFAULT ''")

    def ensure_lubricant_schema(self) -> None:
        product_columns = {
            row["name"]
            for row in self.conn.execute("PRAGMA table_info(lubricant_product)").fetchall()
        }
        if "min_stock_liters" not in product_columns:
            self.conn.execute("ALTER TABLE lubricant_product ADD COLUMN min_stock_liters REAL NOT NULL DEFAULT 0")
        if "active" not in product_columns:
            self.conn.execute("ALTER TABLE lubricant_product ADD COLUMN active INTEGER NOT NULL DEFAULT 1")
        now = datetime.now().isoformat(timespec="seconds")
        default_liters = dict(LUBRICANT_PRESENTATIONS)
        for label, column in LUBRICANT_CATALOG_FIELDS:
            presentation = "Granel" if column == "oil_liters" else "Tambor"
            liters_per_unit = default_liters.get(presentation, 1)
            self.conn.execute(
                """
                INSERT INTO lubricant_product(
                    name, oil_column, default_presentation, default_liters_per_unit,
                    min_stock_liters, active, created_at, updated_at
                ) VALUES(?, ?, ?, ?, 0, 1, ?, ?)
                ON CONFLICT(oil_column) DO UPDATE SET
                    name=excluded.name,
                    active=1,
                    updated_at=excluded.updated_at
                """,
                (label, column, presentation, liters_per_unit, now, now),
            )

    def ensure_availability_seed(self) -> None:
        seeded = self.setting("DISPONIBILIDAD_SEEDED", "")
        total = self.conn.execute("SELECT COUNT(*) AS total FROM availability_report_row").fetchone()["total"]
        if total:
            if not seeded:
                self.conn.execute(
                    "INSERT OR REPLACE INTO config(key, value) VALUES('DISPONIBILIDAD_SEEDED', '1')"
                )
            return
        if seeded:
            return
        now_order = 10
        for category, equipment, eco, condition, observations, highlight in AVAILABILITY_TEMPLATE_ROWS:
            self.conn.execute(
                """
                INSERT INTO availability_report_row(
                    category, equipment, eco, condition, observations,
                    highlight_observation, sort_order, active
                ) VALUES(?, ?, ?, ?, ?, ?, ?, 1)
                """,
                (category, equipment, eco, condition, observations, int(highlight), now_order),
            )
            now_order += 10
        self.conn.execute("INSERT OR REPLACE INTO config(key, value) VALUES('DISPONIBILIDAD_SEEDED', '1')")

    def close(self) -> None:
        self.conn.close()

    def setting(self, key: str, default: str = "") -> str:
        row = self.conn.execute("SELECT value FROM config WHERE key=?", (key,)).fetchone()
        return row["value"] if row else default

    def set_setting(self, key: str, value: str) -> None:
        self.conn.execute(
            "INSERT INTO config(key, value) VALUES(?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
            (key, value),
        )
        self.conn.commit()

    def availability_rows(self, active_only: bool = True):
        where = "WHERE active=1" if active_only else ""
        return self.conn.execute(
            f"""
            SELECT *
            FROM availability_report_row
            {where}
            ORDER BY sort_order, id
            """
        ).fetchall()

    def availability_row_by_id(self, row_id: int):
        return self.conn.execute("SELECT * FROM availability_report_row WHERE id=?", (row_id,)).fetchone()

    def save_availability_row(self, data: dict, row_id: int | None = None) -> int:
        category = str(data.get("category") or "").strip().upper()
        equipment = str(data.get("equipment") or "").strip()
        eco = str(data.get("eco") or "").strip().upper()
        condition = str(data.get("condition") or "DISPONIBLE").strip().upper() or "DISPONIBLE"
        observations = str(data.get("observations") or "").strip()
        highlight = 1 if str(data.get("highlight_observation") or "").strip().upper() in {"1", "SI", "SÍ", "TRUE", "YES"} else 0
        if not category:
            raise ValueError("Captura la categoria.")
        if not equipment:
            raise ValueError("Captura el equipo.")
        if row_id:
            self.conn.execute(
                """
                UPDATE availability_report_row
                SET category=?, equipment=?, eco=?, condition=?, observations=?, highlight_observation=?
                WHERE id=?
                """,
                (category, equipment, eco, condition, observations, highlight, row_id),
            )
            self.conn.commit()
            return row_id
        next_order = self.conn.execute(
            "SELECT COALESCE(MAX(sort_order), 0) + 10 AS next_order FROM availability_report_row"
        ).fetchone()["next_order"]
        cur = self.conn.execute(
            """
            INSERT INTO availability_report_row(
                category, equipment, eco, condition, observations,
                highlight_observation, sort_order, active
            ) VALUES(?, ?, ?, ?, ?, ?, ?, 1)
            """,
            (category, equipment, eco, condition, observations, highlight, next_order),
        )
        self.conn.commit()
        return int(cur.lastrowid)

    def delete_availability_row(self, row_id: int) -> None:
        self.conn.execute("UPDATE availability_report_row SET active=0 WHERE id=?", (row_id,))
        self.conn.commit()

    def move_availability_row(self, row_id: int, direction: int) -> None:
        rows = self.availability_rows()
        current_index = next((idx for idx, row in enumerate(rows) if int(row["id"]) == int(row_id)), None)
        if current_index is None:
            return
        target_index = current_index - 1 if direction < 0 else current_index + 1
        if target_index < 0 or target_index >= len(rows):
            return
        current = rows[current_index]
        target = rows[target_index]
        with self.conn:
            self.conn.execute("UPDATE availability_report_row SET sort_order=? WHERE id=?", (target["sort_order"], current["id"]))
            self.conn.execute("UPDATE availability_report_row SET sort_order=? WHERE id=?", (current["sort_order"], target["id"]))

    def reset_availability_template(self) -> None:
        with self.conn:
            self.conn.execute("DELETE FROM availability_report_row")
            sort_order = 10
            for category, equipment, eco, condition, observations, highlight in AVAILABILITY_TEMPLATE_ROWS:
                self.conn.execute(
                    """
                    INSERT INTO availability_report_row(
                        category, equipment, eco, condition, observations,
                        highlight_observation, sort_order, active
                    ) VALUES(?, ?, ?, ?, ?, ?, ?, 1)
                    """,
                    (category, equipment, eco, condition, observations, int(highlight), sort_order),
                )
                sort_order += 10
            self.conn.execute("INSERT OR REPLACE INTO config(key, value) VALUES('DISPONIBILIDAD_SEEDED', '1')")

    def lubricant_products(self, active_only: bool = True):
        where = "WHERE active=1" if active_only else ""
        return self.conn.execute(
            f"""
            SELECT *
            FROM lubricant_product
            {where}
            ORDER BY CASE oil_column
                WHEN 'oil_motor_15w40' THEN 1
                WHEN 'oil_hco_iso68' THEN 2
                WHEN 'oil_trans_sae30' THEN 3
                WHEN 'oil_sae50' THEN 4
                WHEN 'oil_85w140' THEN 5
                WHEN 'almo_liters' THEN 6
                WHEN 'coolant_liters' THEN 7
                ELSE 99
            END, name
            """
        ).fetchall()

    def lubricant_product_by_id(self, product_id: int):
        return self.conn.execute("SELECT * FROM lubricant_product WHERE id=?", (product_id,)).fetchone()

    def lubricant_product_by_column(self, oil_column: str):
        return self.conn.execute(
            "SELECT * FROM lubricant_product WHERE oil_column=? AND active=1",
            (oil_column,),
        ).fetchone()

    def update_lubricant_product(self, product_id: int, data: dict) -> None:
        name = str(data.get("name") or "").strip()
        if not name:
            raise ValueError("Captura el nombre del lubricante.")
        min_stock = parse_float(data.get("min_stock_liters"), 0)
        liters_per_unit = parse_float(data.get("default_liters_per_unit"), 1)
        if min_stock is None or min_stock < 0:
            raise ValueError("El minimo debe ser numerico y no negativo.")
        if liters_per_unit is None or liters_per_unit <= 0:
            raise ValueError("Los litros por presentacion deben ser mayores a cero.")
        self.conn.execute(
            """
            UPDATE lubricant_product
            SET name=?, default_presentation=?, default_liters_per_unit=?,
                min_stock_liters=?, updated_at=?
            WHERE id=?
            """,
            (
                name,
                str(data.get("default_presentation") or "Tambor").strip(),
                liters_per_unit,
                min_stock,
                datetime.now().isoformat(timespec="seconds"),
                product_id,
            ),
        )
        self.conn.commit()

    def save_lubricant_movement(self, data: dict) -> int:
        product_id = int(data["product_id"])
        product = self.lubricant_product_by_id(product_id)
        if not product:
            raise ValueError("Selecciona un lubricante valido.")
        movement_type = str(data.get("movement_type") or "ENTRADA").strip().upper()
        movement_date = parse_date(data.get("movement_date")) or today_iso()
        presentation = str(data.get("presentation") or "").strip() or product["default_presentation"]
        units = parse_float(data.get("units"), 0) or 0
        liters_per_unit = parse_float(data.get("liters_per_unit"), 0) or 0
        liters = parse_float(data.get("liters"), None)
        if liters is None:
            liters = units * liters_per_unit
        if movement_type in {"SALIDA", "SALIDA MANUAL", "CONSUMO", "CONSUMO_BITACORA"} and liters > 0:
            liters = -liters
        if liters == 0:
            raise ValueError("Captura litros o unidades para registrar el movimiento.")
        now = datetime.now().isoformat(timespec="seconds")
        self.conn.execute(
            """
            INSERT INTO lubricant_movement(
                movement_date, movement_type, product_id, capture_id, presentation,
                units, liters_per_unit, liters, reference, supplier, notes, created_at
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                movement_date,
                movement_type,
                product_id,
                data.get("capture_id"),
                presentation,
                units,
                liters_per_unit,
                liters,
                str(data.get("reference") or "").strip(),
                str(data.get("supplier") or "").strip(),
                str(data.get("notes") or "").strip(),
                now,
            ),
        )
        self.conn.commit()
        return int(self.conn.execute("SELECT last_insert_rowid() AS id").fetchone()["id"])

    def sync_capture_lubricant_movements(self, capture_id: int, data) -> None:
        self.conn.execute(
            "DELETE FROM lubricant_movement WHERE movement_type='CONSUMO_BITACORA' AND capture_id=?",
            (capture_id,),
        )
        now = datetime.now().isoformat(timespec="seconds")
        movement_date = parse_date(source_value(data, "work_date")) or today_iso()
        for item in capture_lubricant_items(data):
            product = self.lubricant_product_by_column(item["oil_column"])
            if not product:
                continue
            liters = parse_float(item["liters"], 0) or 0
            if liters <= 0:
                continue
            self.conn.execute(
                """
                INSERT INTO lubricant_movement(
                    movement_date, movement_type, product_id, capture_id, presentation,
                    units, liters_per_unit, liters, reference, supplier, notes, created_at
                ) VALUES(?, 'CONSUMO_BITACORA', ?, ?, 'Bitacora', 0, 1, ?, ?, '', ?, ?)
                """,
                (
                    movement_date,
                    product["id"],
                    capture_id,
                    -liters,
                    f"CAP-{capture_id}",
                    str(item["label"]),
                    now,
                ),
            )

    def rebuild_lubricant_capture_movements(self, start: str | None = None, end: str | None = None) -> int:
        where = []
        params: list = []
        if start:
            where.append("work_date>=?")
            params.append(start)
        if end:
            where.append("work_date<=?")
            params.append(end)
        where_sql = f"WHERE {' AND '.join(where)}" if where else ""
        try:
            self.conn.execute("BEGIN")
            delete_sql = "DELETE FROM lubricant_movement WHERE movement_type='CONSUMO_BITACORA'"
            delete_params: list = []
            if where:
                delete_sql += " AND capture_id IN (SELECT id FROM capture " + where_sql + ")"
                delete_params = params
            self.conn.execute(delete_sql, delete_params)
            rows = self.conn.execute(f"SELECT * FROM capture {where_sql}", params).fetchall()
            for row in rows:
                self.sync_capture_lubricant_movements(int(row["id"]), row)
            self.conn.commit()
            return len(rows)
        except Exception:
            self.conn.rollback()
            raise

    def lubricant_stock_summary(self, start: str | None = None, end: str | None = None) -> list[LubricantStockRow]:
        start = start or "0001-01-01"
        end = end or "9999-12-31"
        rows = []
        for product in self.lubricant_products():
            agg = self.conn.execute(
                """
                SELECT
                    COALESCE(SUM(liters), 0) AS stock,
                    COALESCE(SUM(CASE WHEN movement_date BETWEEN ? AND ? AND liters > 0 THEN liters ELSE 0 END), 0) AS entries,
                    COALESCE(SUM(CASE WHEN movement_date BETWEEN ? AND ? AND movement_type='CONSUMO_BITACORA' THEN -liters ELSE 0 END), 0) AS consumption,
                    COALESCE(SUM(CASE WHEN movement_date BETWEEN ? AND ? AND liters < 0 AND movement_type<>'CONSUMO_BITACORA' THEN -liters ELSE 0 END), 0) AS other_outputs
                FROM lubricant_movement
                WHERE product_id=?
                """,
                (start, end, start, end, start, end, product["id"]),
            ).fetchone()
            rows.append(
                LubricantStockRow(
                    int(product["id"]),
                    product["name"],
                    product["oil_column"],
                    product["default_presentation"],
                    parse_float(product["default_liters_per_unit"], 0) or 0,
                    parse_float(product["min_stock_liters"], 0) or 0,
                    parse_float(agg["stock"], 0) or 0,
                    parse_float(agg["entries"], 0) or 0,
                    parse_float(agg["consumption"], 0) or 0,
                    parse_float(agg["other_outputs"], 0) or 0,
                )
            )
        return rows

    def capture_lubricant_totals(self, start: str, end: str) -> dict[str, float]:
        detailed_sum = " + ".join(f"COALESCE({column}, 0)" for _label, column in OIL_FIELDS)
        select_parts = [
            f"COALESCE(SUM(CASE WHEN ({detailed_sum}) > 0 THEN 0 ELSE oil_liters END), 0) AS oil_liters",
            *[f"COALESCE(SUM({column}), 0) AS {column}" for _label, column in OIL_FIELDS],
        ]
        row = self.conn.execute(
            f"""
            SELECT {', '.join(select_parts)}
            FROM capture
            WHERE work_date BETWEEN ? AND ?
            """,
            (start, end),
        ).fetchone()
        return {column: parse_float(row[column], 0) or 0 for _label, column in LUBRICANT_FIELDS}

    def planned_lubricant_service_totals(self, start: str, end: str) -> dict:
        start_date = datetime.strptime(parse_date(start) or today_iso(), "%Y-%m-%d").date()
        end_date = datetime.strptime(parse_date(end) or today_iso(), "%Y-%m-%d").date()
        if end_date < start_date:
            start_date, end_date = end_date, start_date
        totals = {column: 0.0 for _label, column in LUBRICANT_CATALOG_FIELDS}
        services: list[dict] = []
        items: list[dict] = []
        seen_service_items: set[tuple] = set()
        for service in self.service_rows():
            projected = parse_date(service.projected_date)
            projected_day = datetime.strptime(projected, "%Y-%m-%d").date() if projected else start_date
            if not (service.status in {"VENCIDO", "URGENTE"} or start_date <= projected_day <= end_date):
                continue
            interval_label = service_interval_label(service.service_interval)
            rows = [
                row
                for row in (self.filter_parts(service.equipment_id, interval_label) if interval_label else self.filter_parts(service.equipment_id))
                if is_lubricant_service_item(row)
            ]
            if not rows:
                continue
            service_total = 0.0
            for row in rows:
                key = (
                    service.equipment_id,
                    interval_label,
                    row["id"],
                )
                if key in seen_service_items:
                    continue
                seen_service_items.add(key)
                text = " ".join(
                    str(row[field] or "")
                    for field in ("item_type", "part_number", "donaldson_part", "description", "notes")
                    if field in row.keys()
                )
                column = lubricant_column_from_text(text)
                system = lubricant_system_from_text(text)
                quantity = parse_float(row["quantity"], 0) or 0
                if quantity <= 0:
                    continue
                totals[column] = totals.get(column, 0.0) + quantity
                service_total += quantity
                items.append(
                    {
                        "equipment_code": service.equipment_code,
                        "component": service.component,
                        "system": system,
                        "service_interval": interval_label,
                        "projected_date": projected_day.isoformat(),
                        "status": service.status,
                        "oil_column": column,
                        "description": row["description"],
                        "liters": quantity,
                    }
                )
            if service_total:
                services.append(
                    {
                        "equipment_code": service.equipment_code,
                        "component": service.component,
                        "service_interval": interval_label,
                        "projected_date": projected_day.isoformat(),
                        "status": service.status,
                        "liters": service_total,
                    }
                )
        return {"totals": totals, "services": services, "items": items}

    def lubricant_order_projection(self, anchor: str | None = None, history_days: int = 30) -> dict:
        anchor_date = datetime.strptime(parse_date(anchor) or today_iso(), "%Y-%m-%d").date()
        history_days = max(int(history_days or 30), 1)
        history_start = (anchor_date - timedelta(days=history_days - 1)).isoformat()
        history_end = anchor_date.isoformat()
        history_totals = self.capture_lubricant_totals(history_start, history_end)
        daily_avg = {column: value / history_days for column, value in history_totals.items()}

        def end_for(days: int) -> str:
            return (anchor_date + timedelta(days=days - 1)).isoformat()

        planned_7 = self.planned_lubricant_service_totals(anchor_date.isoformat(), end_for(7))
        planned_15 = self.planned_lubricant_service_totals(anchor_date.isoformat(), end_for(15))
        planned_30 = self.planned_lubricant_service_totals(anchor_date.isoformat(), end_for(30))
        planned_totals = {
            7: planned_7["totals"],
            15: planned_15["totals"],
            30: planned_30["totals"],
        }
        products_by_column = {product["oil_column"]: product for product in self.lubricant_products()}
        machine_buckets: dict[tuple, dict] = {}
        for days, planned in ((7, planned_7), (15, planned_15), (30, planned_30)):
            for item in planned.get("items", []):
                key = (item["equipment_code"], item["component"], item["system"], item["oil_column"], item["service_interval"])
                bucket = machine_buckets.setdefault(
                    key,
                    {
                        "equipment_code": item["equipment_code"],
                        "component": item["component"],
                        "system": item["system"],
                        "oil_column": item["oil_column"],
                        "service_interval": item["service_interval"],
                        "projected_dates": set(),
                        "status": item["status"],
                        "weekly_liters": 0.0,
                        "fortnight_liters": 0.0,
                        "monthly_liters": 0.0,
                    },
                )
                bucket["projected_dates"].add(item["projected_date"])
                if service_status_rank(item["status"]) < service_status_rank(bucket["status"]):
                    bucket["status"] = item["status"]
                if days == 7:
                    bucket["weekly_liters"] += item["liters"]
                elif days == 15:
                    bucket["fortnight_liters"] += item["liters"]
                elif days == 30:
                    bucket["monthly_liters"] += item["liters"]
        machine_rows: list[LubricantMachineConsumptionRow] = []
        for bucket in machine_buckets.values():
            product = products_by_column.get(bucket["oil_column"])
            lubricant = product["name"] if product else bucket["oil_column"]
            weekly_liters = bucket["weekly_liters"]
            fortnight_liters = bucket["fortnight_liters"]
            monthly_liters = bucket["monthly_liters"]
            machine_rows.append(
                LubricantMachineConsumptionRow(
                    bucket["equipment_code"],
                    bucket["component"],
                    bucket["system"],
                    lubricant,
                    bucket["oil_column"],
                    bucket["service_interval"],
                    ", ".join(sorted(bucket["projected_dates"])),
                    bucket["status"],
                    weekly_liters,
                    fortnight_liters,
                    monthly_liters,
                    weekly_liters * (lubricant_order_buffer_factor(7) - 1),
                    fortnight_liters * (lubricant_order_buffer_factor(15) - 1),
                    monthly_liters * (lubricant_order_buffer_factor(30) - 1),
                )
            )
        stock_by_column = {row.oil_column: row for row in self.lubricant_stock_summary(anchor_date.isoformat(), end_for(30))}
        rows: list[LubricantOrderRow] = []
        for product in products_by_column.values():
            column = product["oil_column"]
            stock = stock_by_column.get(column)
            stock_liters = stock.stock_liters if stock else 0.0
            min_stock = parse_float(product["min_stock_liters"], 0) or 0
            weekly = (daily_avg.get(column, 0.0) * 7) + planned_totals[7].get(column, 0.0)
            fortnight = (daily_avg.get(column, 0.0) * 15) + planned_totals[15].get(column, 0.0)
            monthly_history = daily_avg.get(column, 0.0) * 30
            monthly_service = planned_totals[30].get(column, 0.0)
            monthly = monthly_history + monthly_service
            liters_per_unit = parse_float(product["default_liters_per_unit"], 1) or 1
            weekly_buffer = weekly * (lubricant_order_buffer_factor(7) - 1)
            fortnight_buffer = fortnight * (lubricant_order_buffer_factor(15) - 1)
            monthly_buffer = monthly * (lubricant_order_buffer_factor(30) - 1)
            weekly_order = max(weekly + weekly_buffer + min_stock - stock_liters, 0)
            fortnight_order = max(fortnight + fortnight_buffer + min_stock - stock_liters, 0)
            monthly_order = max(monthly + monthly_buffer + min_stock - stock_liters, 0)
            rows.append(
                LubricantOrderRow(
                    int(product["id"]),
                    product["name"],
                    column,
                    stock_liters,
                    min_stock,
                    weekly,
                    fortnight,
                    monthly,
                    monthly_history,
                    monthly_service,
                    weekly_order,
                    int(math.ceil(weekly_order / liters_per_unit)) if weekly_order > 0 else 0,
                    fortnight_order,
                    int(math.ceil(fortnight_order / liters_per_unit)) if fortnight_order > 0 else 0,
                    monthly_order,
                    int(math.ceil(monthly_order / liters_per_unit)) if monthly_order > 0 else 0,
                    weekly_buffer,
                    fortnight_buffer,
                    monthly_buffer,
                    monthly_order,
                    int(math.ceil(monthly_order / liters_per_unit)) if monthly_order > 0 else 0,
                    product["default_presentation"],
                    liters_per_unit,
                )
            )
        return {
            "anchor": anchor_date.isoformat(),
            "history_start": history_start,
            "history_end": history_end,
            "rows": rows,
            "services": planned_30["services"],
            "service_items": planned_30.get("items", []),
            "machine_rows": sorted(machine_rows, key=lambda row: (row.equipment_code, row.system, row.lubricant)),
        }

    def lubricant_movements(self, start: str | None = None, end: str | None = None):
        where = []
        params: list = []
        if start:
            where.append("m.movement_date>=?")
            params.append(start)
        if end:
            where.append("m.movement_date<=?")
            params.append(end)
        where_sql = f"WHERE {' AND '.join(where)}" if where else ""
        return self.conn.execute(
            f"""
            SELECT m.*, p.name AS product_name, p.oil_column,
                   e.code AS equipment_code, COALESCE(comp.name, '') AS component_name
            FROM lubricant_movement m
            JOIN lubricant_product p ON p.id=m.product_id
            LEFT JOIN capture c ON c.id=m.capture_id
            LEFT JOIN equipment e ON e.id=c.equipment_id
            LEFT JOIN component comp ON comp.id=c.component_id
            {where_sql}
            ORDER BY m.movement_date DESC, m.id DESC
            """,
            params,
        ).fetchall()

    def equipment(self):
        return self.conn.execute(
            "SELECT * FROM equipment WHERE active=1 ORDER BY code"
        ).fetchall()

    def equipment_by_id(self, equipment_id: int):
        return self.conn.execute("SELECT * FROM equipment WHERE id=?", (equipment_id,)).fetchone()

    def equipment_by_code(self, code: str):
        return self.conn.execute(
            "SELECT * FROM equipment WHERE code=?",
            ((code or "").strip().upper(),),
        ).fetchone()

    def capture_by_id(self, capture_id: int):
        return self.conn.execute(
            """
            SELECT c.*, e.code, e.description, COALESCE(comp.name, '') AS component
            FROM capture c
            JOIN equipment e ON e.id=c.equipment_id
            LEFT JOIN component comp ON comp.id=c.component_id
            WHERE c.id=?
            """,
            (capture_id,),
        ).fetchone()

    def capture_by_unique(self, work_date: str, shift: str, equipment_id: int, component_id: int | None):
        return self.conn.execute(
            """
            SELECT c.*, e.code, e.description, COALESCE(comp.name, '') AS component
            FROM capture c
            JOIN equipment e ON e.id=c.equipment_id
            LEFT JOIN component comp ON comp.id=c.component_id
            WHERE c.work_date=?
              AND COALESCE(c.shift, 'General')=?
              AND c.equipment_id=?
              AND COALESCE(c.component_id, 0)=COALESCE(?, 0)
            ORDER BY c.captured_at DESC, c.id DESC
            LIMIT 1
            """,
            (work_date, normalize_capture_shift(shift), equipment_id, component_id),
        ).fetchone()

    def capture_rows_for_key(self, work_date: str, shift: str, equipment_id: int):
        return self.conn.execute(
            """
            SELECT c.*, e.code, e.description, COALESCE(comp.name, '') AS component
            FROM capture c
            JOIN equipment e ON e.id=c.equipment_id
            LEFT JOIN component comp ON comp.id=c.component_id
            WHERE c.work_date=?
              AND COALESCE(c.shift, 'General')=?
              AND c.equipment_id=?
            ORDER BY c.captured_at DESC, c.id DESC
            """,
            (work_date, normalize_capture_shift(shift), equipment_id),
        ).fetchall()

    def capture_dates(self) -> list[str]:
        return [
            row["work_date"]
            for row in self.conn.execute(
                "SELECT DISTINCT work_date FROM capture WHERE work_date <> '' ORDER BY work_date DESC"
            ).fetchall()
        ]

    def previous_horometer(self, equipment_id: int, component_id: int | None = None, work_date: str | None = None, shift: str | None = None) -> float | None:
        filters = ["equipment_id=?", "hf IS NOT NULL", "hf > 0"]
        params: list = [equipment_id]
        if component_id:
            filters.append("component_id=?")
            params.append(component_id)
        normalized_date = parse_date(work_date)
        current_shift_order = capture_shift_order(shift) if shift else None
        if normalized_date:
            if current_shift_order is not None:
                filters.append(
                    """
                    (
                        work_date < ?
                        OR (
                            work_date = ?
                            AND CASE COALESCE(shift, '')
                                WHEN 'Turno 1' THEN 1
                                WHEN 'Turno 2' THEN 2
                                WHEN 'General' THEN 0
                                ELSE 0
                            END < ?
                        )
                    )
                    """
                )
                params.extend([normalized_date, normalized_date, current_shift_order])
            else:
                filters.append("work_date < ?")
                params.append(normalized_date)
        row = self.conn.execute(
            f"""
            SELECT hf
            FROM capture
            WHERE {' AND '.join(filters)}
            ORDER BY work_date DESC,
                     CASE COALESCE(shift, '')
                        WHEN 'Turno 1' THEN 1
                        WHEN 'Turno 2' THEN 2
                        WHEN 'General' THEN 0
                        ELSE 0
                     END DESC,
                     captured_at DESC, id DESC
            LIMIT 1
            """,
            params,
        ).fetchone()
        if row and row["hf"]:
            return float(row["hf"])
        if component_id:
            row = self.conn.execute(
                "SELECT current_meter FROM component WHERE id=? AND current_meter > 0",
                (component_id,),
            ).fetchone()
            if row and row["current_meter"]:
                return float(row["current_meter"])
        return None

    def capture_evidence_rows(self, capture_id: int):
        return self.conn.execute(
            """
            SELECT *
            FROM capture_evidence
            WHERE capture_id=?
            ORDER BY id
            """,
            (capture_id,),
        ).fetchall()

    def meter_progression_error(
        self,
        equipment_id: int,
        component_id: int | None,
        work_date: str,
        hi_value,
        hf_value,
        shift: str | None = None,
    ) -> str:
        previous = self.previous_horometer(equipment_id, component_id, work_date, shift)
        if previous is None:
            return ""
        hi = parse_float(hi_value)
        hf = parse_float(hf_value)
        if hi is not None and hi > 0 and hi < previous:
            return f"HI {hi:g} es menor que el ultimo horometro registrado {previous:g}."
        if hf is not None and hf > 0 and hf < previous:
            return f"HF {hf:g} es menor que el ultimo horometro registrado {previous:g}."
        return ""

    def component_by_id(self, component_id: int):
        return self.conn.execute(
            """
            SELECT c.*, e.code AS equipment_code, e.description AS equipment_description
            FROM component c
            JOIN equipment e ON e.id=c.equipment_id
            WHERE c.id=?
            """,
            (component_id,),
        ).fetchone()

    def components(self, equipment_id: int | None = None):
        if equipment_id:
            return self.conn.execute(
                "SELECT * FROM component WHERE equipment_id=? AND active=1 ORDER BY name", (equipment_id,)
            ).fetchall()
        return self.conn.execute(
            """
            SELECT c.*, e.code AS equipment_code
            FROM component c
            JOIN equipment e ON e.id=c.equipment_id
            WHERE c.active=1
            ORDER BY e.code, c.name
            """
        ).fetchall()

    def service_meter_types(self) -> list[str]:
        rows = self.conn.execute("SELECT meter_type, name FROM component WHERE active=1 ORDER BY meter_type, name").fetchall()
        values: set[str] = set()
        for row in rows:
            values.update(meter_types_for_component(row["meter_type"], row["name"]))
        preferred = [item for item in METER_TYPE_PREFERRED_ORDER if item in values]
        extra = sorted(values - set(preferred))
        return ["Todos"] + preferred + extra

    def service_families(self) -> list[str]:
        rows = self.conn.execute(
            """
            SELECT DISTINCT e.code, e.description, e.family
            FROM equipment e
            JOIN component c ON c.equipment_id=e.id
            WHERE e.active=1 AND c.active=1
            ORDER BY e.code
            """
        ).fetchall()
        values = {service_family_label(row["code"], row["description"], row["family"]) for row in rows}
        preferred = [item for item in SERVICE_FAMILY_PREFERRED_ORDER if item in values]
        extra = sorted(values - set(preferred))
        return ["Todos"] + preferred + extra

    def service_equipment(self):
        return self.conn.execute(
            """
            SELECT DISTINCT e.*
            FROM equipment e
            JOIN component c ON c.equipment_id=e.id
            WHERE e.active=1 AND c.active=1
            ORDER BY e.code
            """
        ).fetchall()

    def next_work_order_number(self) -> str:
        prefix = f"OT-{date.today().strftime('%Y%m%d')}-"
        row = self.conn.execute(
            "SELECT COUNT(*) AS total FROM work_order WHERE order_number LIKE ?",
            (prefix + "%",),
        ).fetchone()
        return f"{prefix}{int(row['total']) + 1:03d}"

    def work_order_by_id(self, work_order_id: int):
        return self.conn.execute(
            """
            SELECT wo.*, COALESCE(e.code, '') AS equipment_code,
                   COALESCE(e.description, '') AS equipment_description,
                   COALESCE(c.name, '') AS component_name
            FROM work_order wo
            LEFT JOIN equipment e ON e.id=wo.equipment_id
            LEFT JOIN component c ON c.id=wo.component_id
            WHERE wo.id=?
            """,
            (work_order_id,),
        ).fetchone()

    def work_order_rows(
        self,
        start: str | None = None,
        end: str | None = None,
        status: str | None = None,
        query: str | None = None,
    ):
        params: list = []
        where = "1=1"
        normalized_start = parse_date(start)
        normalized_end = parse_date(end)
        if normalized_start and normalized_end:
            if normalized_end < normalized_start:
                normalized_start, normalized_end = normalized_end, normalized_start
            where += " AND wo.work_date BETWEEN ? AND ?"
            params.extend([normalized_start, normalized_end])
        elif normalized_start:
            where += " AND wo.work_date >= ?"
            params.append(normalized_start)
        elif normalized_end:
            where += " AND wo.work_date <= ?"
            params.append(normalized_end)

        status_key = normalize_meter_type(status)
        if status_key and status_key != "TODAS":
            if status_key == "ABIERTAS":
                where += " AND UPPER(wo.status) NOT IN ('TERMINADA', 'CANCELADA')"
            else:
                where += " AND UPPER(wo.status)=?"
                params.append(status_key)

        query_text = (query or "").strip()
        if query_text:
            like = f"%{query_text.upper()}%"
            where += """
                AND (
                    UPPER(wo.order_number) LIKE ?
                    OR UPPER(COALESCE(e.code, wo.equipment_number, '')) LIKE ?
                    OR UPPER(COALESCE(e.description, wo.equipment_model, '')) LIKE ?
                    OR UPPER(wo.mechanic) LIKE ?
                    OR UPPER(wo.maintenance_type) LIKE ?
                    OR UPPER(wo.status) LIKE ?
                )
            """
            params.extend([like] * 6)
        return self.conn.execute(
            f"""
            SELECT wo.*, COALESCE(e.code, wo.equipment_number) AS equipment_code,
                   COALESCE(e.description, wo.equipment_model) AS equipment_description,
                   COALESCE(c.name, '') AS component_name,
                   COALESCE(req.req_count, 0) AS requisition_count
            FROM work_order wo
            LEFT JOIN equipment e ON e.id=wo.equipment_id
            LEFT JOIN component c ON c.id=wo.component_id
            LEFT JOIN (
                SELECT work_order_id, COUNT(*) AS req_count
                FROM requisition
                WHERE work_order_id IS NOT NULL
                  AND UPPER(status) <> 'CANCELADA'
                GROUP BY work_order_id
            ) req ON req.work_order_id=wo.id
            WHERE {where}
            ORDER BY wo.work_date DESC, wo.id DESC
            """,
            params,
        ).fetchall()

    def open_preventive_work_order(
        self,
        equipment_id: int,
        work_date: str,
        service_machinery: str,
        component: str,
        component_id: int | None = None,
    ) -> sqlite3.Row | None:
        component_filter = "OR component_id=?" if component_id else ""
        params: list = [equipment_id, work_date, service_machinery, f"%{component}%", f"%{component}%"]
        if component_id:
            params.append(component_id)
        return self.conn.execute(
            f"""
            SELECT *
            FROM work_order
            WHERE equipment_id=?
              AND work_date=?
              AND UPPER(maintenance_type)='PREVENTIVO'
              AND UPPER(status) NOT IN ('TERMINADA', 'CANCELADA')
              AND (
                    service_machinery=?
                    OR instructions LIKE ?
                    OR reported_failure LIKE ?
                    {component_filter}
              )
            ORDER BY id DESC
            LIMIT 1
            """,
            params,
        ).fetchone()

    def _work_order_values(self, data: dict, include_created: bool = True) -> tuple:
        equipment_id = int(data["equipment_id"]) if data.get("equipment_id") else None
        component_id = int(data["component_id"]) if data.get("component_id") else None
        values = [
            data.get("order_number", "").strip().upper() or self.next_work_order_number(),
        ]
        if include_created:
            values.append(datetime.now().isoformat(timespec="seconds"))
        values.extend(
            [
                data.get("work_date", "") or today_iso(),
                data.get("supervisor", "").strip(),
                data.get("mechanic", "").strip(),
                data.get("assistant", "").strip(),
                data.get("start_time", "").strip(),
                data.get("end_time", "").strip(),
                data.get("estimated_time", "").strip(),
                data.get("shift", "").strip(),
                data.get("location", "").strip(),
                equipment_id,
                component_id,
                data.get("equipment_model", "").strip(),
                data.get("serial_number", "").strip(),
                data.get("motor", "").strip(),
                data.get("equipment_number", "").strip().upper(),
                parse_float(data.get("diesel_meter"), 0) or 0,
                parse_float(data.get("electric_meter"), 0) or 0,
                parse_float(data.get("percussion_hours"), 0) or 0,
                parse_float(data.get("compressor_hours"), 0) or 0,
                data.get("priority", "").strip(),
                data.get("maintenance_type", "").strip(),
                data.get("attribute", "").strip(),
                data.get("service_machinery", "").strip(),
                data.get("service_tractos", "").strip(),
                parse_float(data.get("oil_motor_15w40"), 0) or 0,
                parse_float(data.get("oil_hydraulic"), 0) or 0,
                parse_float(data.get("oil_transmission"), 0) or 0,
                parse_float(data.get("oil_differential"), 0) or 0,
                parse_float(data.get("coolant_liters"), 0) or 0,
                parse_float(data.get("atf_liters"), 0) or 0,
                data.get("instructions", "").strip(),
                data.get("reported_failure", "").strip(),
                data.get("correction", "").strip(),
                data.get("other_failures", "").strip(),
                data.get("status", "Abierta").strip() or "Abierta",
            ]
        )
        return tuple(values)

    def save_work_order(self, data: dict) -> int:
        if not data.get("order_number", "").strip():
            data["order_number"] = self.next_work_order_number()
        self.conn.execute(
            """
            INSERT INTO work_order(
                order_number, created_at, work_date, supervisor, mechanic, assistant,
                start_time, end_time, estimated_time, shift, location, equipment_id,
                component_id, equipment_model, serial_number, motor, equipment_number,
                diesel_meter, electric_meter, percussion_hours, compressor_hours, priority,
                maintenance_type, attribute, service_machinery, service_tractos,
                oil_motor_15w40, oil_hydraulic, oil_transmission, oil_differential,
                coolant_liters, atf_liters, instructions, reported_failure, correction,
                other_failures, status
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            self._work_order_values(data),
        )
        self.conn.commit()
        return self.conn.execute(
            "SELECT id FROM work_order WHERE order_number=?",
            (data["order_number"].strip().upper(),),
        ).fetchone()["id"]

    def update_work_order(self, work_order_id: int, data: dict) -> None:
        self.conn.execute(
            """
            UPDATE work_order
            SET order_number=?, work_date=?, supervisor=?, mechanic=?, assistant=?,
                start_time=?, end_time=?, estimated_time=?, shift=?, location=?,
                equipment_id=?, component_id=?, equipment_model=?, serial_number=?, motor=?,
                equipment_number=?, diesel_meter=?, electric_meter=?, percussion_hours=?,
                compressor_hours=?, priority=?, maintenance_type=?, attribute=?,
                service_machinery=?, service_tractos=?, oil_motor_15w40=?,
                oil_hydraulic=?, oil_transmission=?, oil_differential=?,
                coolant_liters=?, atf_liters=?, instructions=?, reported_failure=?,
                correction=?, other_failures=?, status=?
            WHERE id=?
            """,
            (*self._work_order_values(data, include_created=False), work_order_id),
        )
        self.conn.commit()

    def update_work_order_status(self, work_order_id: int, status: str) -> None:
        status_text = status.strip() or "Abierta"
        start_time = datetime.now().strftime("%H:%M") if normalize_meter_type(status_text) == "EN PROCESO" else ""
        self.conn.execute(
            """
            UPDATE work_order
            SET status=?,
                start_time=CASE WHEN ? <> '' AND start_time='' THEN ? ELSE start_time END
            WHERE id=?
            """,
            (status_text, start_time, start_time, work_order_id),
        )
        self.conn.commit()

    def component_for_work_order(self, row) -> sqlite3.Row | None:
        component_id = row["component_id"] if "component_id" in row.keys() else None
        if component_id:
            component = self.component_by_id(int(component_id))
            if component:
                return component
        equipment_id = row["equipment_id"] if "equipment_id" in row.keys() else None
        if not equipment_id:
            return None
        components = self.components(int(equipment_id))
        if not components:
            return None
        search_text = normalize_meter_type(
            " ".join(
                str(row[key] or "")
                for key in ("component_name", "instructions", "reported_failure", "correction")
                if key in row.keys()
            )
        )
        for component in components:
            component_name = normalize_meter_type(component["name"])
            if component_name and component_name in search_text:
                return component

        meter_hints: list[str] = []
        for key, hint in (
            ("electric_meter", "ELECTRICO"),
            ("compressor_hours", "COMPRESOR"),
            ("percussion_hours", "PERCUSION"),
            ("diesel_meter", "MOTOR"),
        ):
            if parse_float(row[key] if key in row.keys() else 0, 0):
                meter_hints.append(hint)
        meter_hints.extend(meter_types_from_text(row["attribute"] if "attribute" in row.keys() else ""))
        meter_hints.extend(meter_types_from_text(row["motor"] if "motor" in row.keys() else ""))
        unique_hints = []
        for hint in meter_hints:
            if hint and hint not in unique_hints:
                unique_hints.append(hint)
        for hint in unique_hints:
            for component in components:
                component_types = meter_types_for_component(component["meter_type"], component["name"])
                if hint in component_types:
                    return component
        return components[0] if len(components) == 1 else None

    def work_order_completion_meter(self, row, component) -> float:
        component_types = meter_types_for_component(component["meter_type"], component["name"]) if component else []
        meter_sources = [
            ("ELECTRICO", "electric_meter"),
            ("COMPRESOR", "compressor_hours"),
            ("PERCUSION", "percussion_hours"),
            ("MOTOR", "diesel_meter"),
            ("DIESEL", "diesel_meter"),
        ]
        for meter_type, key in meter_sources:
            if meter_type in component_types:
                value = parse_float(row[key] if key in row.keys() else 0, 0) or 0
                if value > 0:
                    return value
        values = [parse_float(row[key] if key in row.keys() else 0, 0) or 0 for _meter_type, key in meter_sources]
        values.append(parse_float(component["current_meter"] if component else 0, 0) or 0)
        return max(values)

    def close_work_order(self, work_order_id: int) -> dict:
        row = self.work_order_by_id(work_order_id)
        if not row:
            raise ValueError("No se encontro la orden de trabajo.")
        status = normalize_meter_type(row["status"])
        if status == "TERMINADA":
            return {"status": "already_closed", "component": "", "meter": 0, "pm_updated": False}

        is_preventive = normalize_meter_type(row["maintenance_type"]) == "PREVENTIVO"
        component = self.component_for_work_order(row) if is_preventive else None
        completed_meter = self.work_order_completion_meter(row, component) if component else 0
        service_name = row["service_machinery"] or row["service_tractos"] or "Preventivo"
        correction_default = (
            f"Servicio preventivo {service_name} terminado y actualizado en cronograma."
            if is_preventive
            else "Orden de trabajo terminada."
        )
        end_time = datetime.now().strftime("%H:%M")

        try:
            self.conn.execute("BEGIN")
            self.conn.execute(
                """
                UPDATE work_order
                SET status='Terminada',
                    end_time=CASE WHEN end_time='' THEN ? ELSE end_time END,
                    correction=CASE WHEN correction='' THEN ? ELSE correction END,
                    component_id=COALESCE(component_id, ?)
                WHERE id=?
                """,
                (end_time, correction_default, component["id"] if component else None, work_order_id),
            )
            pm_updated = False
            if is_preventive and component and completed_meter > 0:
                scheduled_meter = (component["last_service_meter"] or 0) + (component["service_interval"] or 0)
                self.conn.execute(
                    """
                    UPDATE component
                    SET last_service_meter=MAX(last_service_meter, ?),
                        current_meter=MAX(current_meter, ?)
                    WHERE id=?
                    """,
                    (completed_meter, completed_meter, component["id"]),
                )
                self.conn.execute(
                    """
                    INSERT INTO preventive_service(
                        equipment_id, component_id, service_name, scheduled_meter,
                        due_date, completed_date, completed_meter, notes
                    ) VALUES(?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        component["equipment_id"],
                        component["id"],
                        service_name,
                        scheduled_meter,
                        row["work_date"],
                        today_iso(),
                        completed_meter,
                        f"Cierre automatico desde OT {row['order_number']}",
                    ),
                )
                pm_updated = True
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

        return {
            "status": "closed",
            "component": component["name"] if component else "",
            "meter": completed_meter,
            "pm_updated": pm_updated,
        }

    def execute_preventive_service(self, data: dict) -> dict:
        component_id = int(data["component_id"])
        component = self.component_by_id(component_id)
        if not component:
            raise ValueError("No se encontro el componente del servicio.")
        equipment = self.equipment_by_id(component["equipment_id"])
        if not equipment:
            raise ValueError("No se encontro el equipo del servicio.")

        completed_date = parse_date(data.get("completed_date")) or today_iso()
        completed_meter = parse_float(data.get("completed_meter"), None)
        if completed_meter is None:
            completed_meter = parse_float(component["current_meter"], 0) or parse_float(component["last_service_meter"], 0) or 0
        if completed_meter <= 0:
            raise ValueError("Captura el horometro en el que se realizo el servicio.")

        last_meter = parse_float(component["last_service_meter"], 0) or 0
        if completed_meter < last_meter:
            raise ValueError(f"El horometro realizado {completed_meter:g} no puede ser menor al ultimo servicio {last_meter:g}.")

        interval = parse_float(component["service_interval"], 0) or 0
        scheduled_meter = parse_float(data.get("scheduled_meter"), 0) or (last_meter + interval if interval else completed_meter)
        due_date = parse_date(data.get("due_date")) or completed_date
        service_name = str(data.get("service_name") or "").strip() or work_order_service_label(interval) or service_interval_label(interval) or "Preventivo"
        meter_type = meter_type_label(component["meter_type"], component["name"])
        reason = str(data.get("reason") or "").strip() or "Servicio normal"
        create_order = str(data.get("create_order", "Si")).strip().upper() not in {"NO", "0", "FALSE"}
        discount_filters = str(data.get("discount_filters", "Si")).strip().upper() not in {"NO", "0", "FALSE"}
        discount_lubricants = str(data.get("discount_lubricants", "Si")).strip().upper() not in {"NO", "0", "FALSE"}
        start_time = str(data.get("start_time") or "").strip()
        end_time = str(data.get("end_time") or "").strip() or datetime.now().strftime("%H:%M")
        supervisor = str(data.get("supervisor") or "").strip()
        mechanic = str(data.get("mechanic") or "").strip()
        assistant = str(data.get("assistant") or "").strip()
        notes = str(data.get("notes") or "").strip()
        oil_values = {
            key: parse_float(data.get(key), 0) or 0
            for _label, key, _oil_column in SERVICE_EXECUTION_OIL_FIELDS
        }

        service_interval_text = normalize_filter_interval(service_interval_label(interval) or service_name)
        filter_rows = [
            row
            for row in self.filter_parts(int(component["equipment_id"]), service_interval_text)
            if normalize_filter_item_type(row["item_type"]) == "Filtro"
        ] if discount_filters and service_interval_text else []
        filter_note_parts = []
        filter_updates: dict[str, float] = {}
        for row in filter_rows:
            key = normalize_part_key(row["part_number"] or row["donaldson_part"])
            quantity = parse_float(row["quantity"], 0) or 0
            if not key or quantity <= 0:
                continue
            filter_updates[key] = filter_updates.get(key, 0.0) + quantity
            filter_note_parts.append(f"{row['part_number'] or row['donaldson_part']}: {quantity:g} {row['unit']}")
        filter_inventory = self.filter_inventory_map() if filter_updates else {}

        advance_hours = max(scheduled_meter - completed_meter, 0)
        service_state = "adelantado" if advance_hours > 0 else "vencido/en fecha"
        service_notes = [
            f"Servicio ejecutado desde modulo rapido ({reason}).",
            f"Servicio: {service_name} | Estado: {service_state}.",
            f"Horometro realizado: {completed_meter:g}. Programado: {scheduled_meter:g}.",
        ]
        if advance_hours > 0:
            service_notes.append(f"Adelanto: {advance_hours:g} h antes del programado; el proximo PM parte del horometro realizado.")
        if mechanic or supervisor:
            service_notes.append(f"Mecanico: {mechanic or '-'} | Supervisor: {supervisor or '-'}.")
        if filter_note_parts:
            service_notes.append("Filtros descontados: " + "; ".join(filter_note_parts))
        if notes:
            service_notes.append(notes)
        notes_text = "\n".join(service_notes)

        order_id = None
        order_number = ""
        try:
            self.conn.execute("BEGIN")
            if create_order:
                existing = self.conn.execute(
                    """
                    SELECT *
                    FROM work_order
                    WHERE component_id=?
                      AND UPPER(maintenance_type)='PREVENTIVO'
                      AND UPPER(status) NOT IN ('TERMINADA', 'CANCELADA')
                    ORDER BY work_date, id
                    LIMIT 1
                    """,
                    (component_id,),
                ).fetchone()
                order_data = {
                    "order_number": existing["order_number"] if existing else self.next_work_order_number(),
                    "work_date": completed_date,
                    "supervisor": supervisor,
                    "mechanic": mechanic,
                    "assistant": assistant,
                    "start_time": start_time,
                    "end_time": end_time,
                    "estimated_time": str(data.get("estimated_time") or "").strip(),
                    "shift": str(data.get("shift") or "").strip(),
                    "location": str(data.get("location") or self.setting("UNIDAD", "Providencia")).strip(),
                    "equipment_id": component["equipment_id"],
                    "component_id": component_id,
                    "equipment_model": equipment["description"],
                    "serial_number": "",
                    "motor": meter_type,
                    "equipment_number": equipment["code"],
                    "diesel_meter": completed_meter if normalize_meter_type(meter_type) in {"MOTOR", "DIESEL", "HOROMETRO"} else 0,
                    "electric_meter": completed_meter if "ELECT" in normalize_meter_type(meter_type) else 0,
                    "percussion_hours": completed_meter if "PERCUS" in normalize_meter_type(meter_type) else 0,
                    "compressor_hours": completed_meter if "COMPRES" in normalize_meter_type(meter_type) else 0,
                    "priority": "24 Hrs",
                    "maintenance_type": "Preventivo",
                    "attribute": work_order_attribute_for_meter(meter_type),
                    "service_machinery": service_name,
                    "service_tractos": "",
                    **oil_values,
                    "instructions": f"Ejecutar servicio preventivo {service_name} del componente {component['name']}.",
                    "reported_failure": f"Servicio preventivo {reason}.",
                    "correction": notes_text,
                    "other_failures": "",
                    "status": "Terminada",
                }
                if existing:
                    order_id = int(existing["id"])
                    self.conn.execute(
                        """
                        UPDATE work_order
                        SET order_number=?, work_date=?, supervisor=?, mechanic=?, assistant=?,
                            start_time=?, end_time=?, estimated_time=?, shift=?, location=?,
                            equipment_id=?, component_id=?, equipment_model=?, serial_number=?, motor=?,
                            equipment_number=?, diesel_meter=?, electric_meter=?, percussion_hours=?,
                            compressor_hours=?, priority=?, maintenance_type=?, attribute=?,
                            service_machinery=?, service_tractos=?, oil_motor_15w40=?,
                            oil_hydraulic=?, oil_transmission=?, oil_differential=?,
                            coolant_liters=?, atf_liters=?, instructions=?, reported_failure=?,
                            correction=?, other_failures=?, status='Terminada'
                        WHERE id=?
                        """,
                        (*self._work_order_values(order_data, include_created=False), order_id),
                    )
                else:
                    self.conn.execute(
                        """
                        INSERT INTO work_order(
                            order_number, created_at, work_date, supervisor, mechanic, assistant,
                            start_time, end_time, estimated_time, shift, location, equipment_id,
                            component_id, equipment_model, serial_number, motor, equipment_number,
                            diesel_meter, electric_meter, percussion_hours, compressor_hours, priority,
                            maintenance_type, attribute, service_machinery, service_tractos,
                            oil_motor_15w40, oil_hydraulic, oil_transmission, oil_differential,
                            coolant_liters, atf_liters, instructions, reported_failure, correction,
                            other_failures, status
                        ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        self._work_order_values(order_data),
                    )
                    order_id = int(self.conn.execute("SELECT last_insert_rowid() AS id").fetchone()["id"])
                order_number = order_data["order_number"]

            self.conn.execute(
                """
                UPDATE component
                SET last_service_meter=MAX(last_service_meter, ?),
                    current_meter=MAX(current_meter, ?)
                WHERE id=?
                """,
                (completed_meter, completed_meter, component_id),
            )
            self.conn.execute(
                """
                INSERT INTO preventive_service(
                    equipment_id, component_id, service_name, scheduled_meter,
                    due_date, completed_date, completed_meter, notes
                ) VALUES(?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    component["equipment_id"],
                    component_id,
                    service_name,
                    scheduled_meter,
                    due_date,
                    completed_date,
                    completed_meter,
                    notes_text + (f"\nOT: {order_number}" if order_number else ""),
                ),
            )
            service_id = int(self.conn.execute("SELECT last_insert_rowid() AS id").fetchone()["id"])

            if discount_lubricants:
                now = datetime.now().isoformat(timespec="seconds")
                reference = order_number or f"SERV-{service_id}"
                for label, key, oil_column in SERVICE_EXECUTION_OIL_FIELDS:
                    liters = oil_values.get(key, 0) or 0
                    if liters <= 0:
                        continue
                    product = self.lubricant_product_by_column(oil_column)
                    if not product:
                        continue
                    self.conn.execute(
                        """
                        INSERT INTO lubricant_movement(
                            movement_date, movement_type, product_id, capture_id, presentation,
                            units, liters_per_unit, liters, reference, supplier, notes, created_at
                        ) VALUES(?, 'CONSUMO_SERVICIO', ?, NULL, 'Servicio', 0, 1, ?, ?, '', ?, ?)
                        """,
                        (completed_date, product["id"], -liters, reference, label, now),
                    )

            if discount_filters and filter_updates:
                for part_key, quantity in filter_updates.items():
                    inventory_row = filter_inventory.get(part_key)
                    if inventory_row:
                        self.conn.execute(
                            "UPDATE filter_inventory SET quantity=MAX(quantity - ?, 0) WHERE id=?",
                            (quantity, inventory_row["id"]),
                        )

            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

        return {
            "service_id": service_id,
            "order_id": order_id,
            "order_number": order_number,
            "component": component["name"],
            "equipment": equipment["code"],
            "completed_meter": completed_meter,
            "next_meter": completed_meter + interval if interval else completed_meter,
            "advanced_hours": advance_hours,
        }

    def filter_part_by_id(self, filter_id: int):
        return self.conn.execute(
            """
            SELECT sf.*, e.code AS equipment_code, e.description AS equipment_description
            FROM service_filter sf
            JOIN equipment e ON e.id=sf.equipment_id
            WHERE sf.id=?
            """,
            (filter_id,),
        ).fetchone()

    def filter_parts(self, equipment_id: int | None = None, service_interval: str | None = None):
        where = ["sf.active=1"]
        params: list = []
        if equipment_id:
            where.append("sf.equipment_id=?")
            params.append(equipment_id)
        if service_interval:
            where.append("sf.service_interval=?")
            params.append(service_interval)
        return self.conn.execute(
            f"""
            SELECT sf.*, e.code AS equipment_code, e.description AS equipment_description
            FROM service_filter sf
            JOIN equipment e ON e.id=sf.equipment_id
            WHERE {' AND '.join(where)}
            ORDER BY e.code, sf.service_interval, sf.description, sf.part_number
            """,
            params,
        ).fetchall()

    def save_filter_part(self, data: dict) -> int:
        equipment_id = int(data["equipment_id"])
        service_interval = normalize_filter_interval(data.get("service_interval", "250H"))
        now = datetime.now().isoformat(timespec="seconds")
        self.conn.execute(
            """
            INSERT INTO service_filter(
                equipment_id, service_interval, item_type, part_number, donaldson_part, donaldson_url, description,
                quantity, unit, notes, active, created_at, updated_at
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?)
            """,
            (
                equipment_id,
                service_interval,
                normalize_filter_item_type(data.get("item_type", "Filtro")),
                data.get("part_number", "").strip().upper(),
                data.get("donaldson_part", "").strip().upper(),
                data.get("donaldson_url", "").strip(),
                data.get("description", "").strip().upper(),
                parse_float(data.get("quantity"), 1) or 1,
                data.get("unit", "PZA").strip().upper() or "PZA",
                data.get("notes", "").strip(),
                now,
                now,
            ),
        )
        self.conn.commit()
        return self.conn.execute("SELECT last_insert_rowid() AS id").fetchone()["id"]

    def update_filter_part(self, filter_id: int, data: dict) -> None:
        self.conn.execute(
            """
            UPDATE service_filter
            SET equipment_id=?, service_interval=?, item_type=?, part_number=?,
                donaldson_part=?, donaldson_url=?, description=?, quantity=?, unit=?, notes=?, active=1, updated_at=?
            WHERE id=?
            """,
            (
                int(data["equipment_id"]),
                normalize_filter_interval(data.get("service_interval", "250H")),
                normalize_filter_item_type(data.get("item_type", "Filtro")),
                data.get("part_number", "").strip().upper(),
                data.get("donaldson_part", "").strip().upper(),
                data.get("donaldson_url", "").strip(),
                data.get("description", "").strip().upper(),
                parse_float(data.get("quantity"), 1) or 1,
                data.get("unit", "PZA").strip().upper() or "PZA",
                data.get("notes", "").strip(),
                datetime.now().isoformat(timespec="seconds"),
                filter_id,
            ),
        )
        self.conn.commit()

    def upsert_filter_part(self, data: dict) -> tuple[int, bool]:
        equipment_id = int(data["equipment_id"])
        service_interval = normalize_filter_interval(data.get("service_interval", "250H"))
        item_type = normalize_filter_item_type(data.get("item_type", "Filtro"))
        part_number = data.get("part_number", "").strip().upper()
        donaldson_part = data.get("donaldson_part", "").strip().upper()
        description = data.get("description", "").strip().upper()
        row = None
        if part_number:
            row = self.conn.execute(
                """
                SELECT id FROM service_filter
                WHERE active=1 AND equipment_id=? AND service_interval=? AND part_number=?
                LIMIT 1
                """,
                (equipment_id, service_interval, part_number),
            ).fetchone()
        if row is None and donaldson_part:
            row = self.conn.execute(
                """
                SELECT id FROM service_filter
                WHERE active=1 AND equipment_id=? AND service_interval=? AND donaldson_part=?
                LIMIT 1
                """,
                (equipment_id, service_interval, donaldson_part),
            ).fetchone()
        if row is None and description:
            row = self.conn.execute(
                """
                SELECT id FROM service_filter
                WHERE active=1 AND equipment_id=? AND service_interval=? AND item_type=? AND description=?
                LIMIT 1
                """,
                (equipment_id, service_interval, item_type, description),
            ).fetchone()
        normalized = {**data, "service_interval": service_interval, "item_type": item_type}
        if row:
            self.update_filter_part(int(row["id"]), normalized)
            return int(row["id"]), False
        return self.save_filter_part(normalized), True

    def copy_filter_parts_to_equipment(
        self,
        filter_ids: list[int],
        target_equipment_id: int,
        target_service_interval: str | None = None,
    ) -> dict:
        if not self.equipment_by_id(target_equipment_id):
            raise ValueError("Selecciona un equipo destino valido.")
        created = 0
        updated = 0
        skipped = 0
        for filter_id in dict.fromkeys(filter_ids):
            row = self.filter_part_by_id(int(filter_id))
            if not row:
                skipped += 1
                continue
            service_interval = normalize_filter_interval(target_service_interval or row["service_interval"])
            if int(row["equipment_id"]) == int(target_equipment_id) and normalize_filter_interval(row["service_interval"]) == service_interval:
                skipped += 1
                continue
            _new_id, was_created = self.upsert_filter_part(
                {
                    "equipment_id": target_equipment_id,
                    "service_interval": service_interval,
                    "item_type": row["item_type"],
                    "part_number": row["part_number"],
                    "donaldson_part": row["donaldson_part"],
                    "donaldson_url": row["donaldson_url"],
                    "description": row["description"],
                    "quantity": row["quantity"],
                    "unit": row["unit"],
                    "notes": row["notes"],
                }
            )
            if was_created:
                created += 1
            else:
                updated += 1
        return {"created": created, "updated": updated, "skipped": skipped}

    def import_filter_parts(self, path: Path) -> dict:
        rows = read_filter_import_rows(path)
        imported = 0
        updated = 0
        skipped = 0
        created_equipment = 0
        errors: list[str] = []
        for idx, row in enumerate(rows, 2):
            equipment_code = str(row.get("equipment") or "").strip().upper()
            if not equipment_code:
                skipped += 1
                errors.append(f"Fila {idx}: sin equipo.")
                continue
            part_number = str(row.get("part_number") or "").strip().upper()
            donaldson_part = str(row.get("donaldson_part") or "").strip().upper()
            description = str(row.get("description") or "").strip().upper()
            if not any((part_number, donaldson_part, description)):
                skipped += 1
                continue
            equipment = self.equipment_by_code(equipment_code)
            if equipment:
                equipment_id = equipment["id"]
            else:
                equipment_id = self.add_equipment(
                    equipment_code,
                    str(row.get("equipment_description") or "").strip(),
                    str(row.get("family") or "").strip(),
                )
                created_equipment += 1
            try:
                _filter_id, created = self.upsert_filter_part(
                    {
                        "equipment_id": equipment_id,
                        "service_interval": normalize_filter_interval(row.get("service_interval") or "250H"),
                        "item_type": normalize_filter_item_type(row.get("item_type") or "Filtro"),
                        "part_number": part_number,
                        "donaldson_part": donaldson_part,
                        "donaldson_url": str(row.get("donaldson_url") or "").strip(),
                        "description": description,
                        "quantity": row.get("quantity") or 1,
                        "unit": str(row.get("unit") or "PZA").strip().upper() or "PZA",
                        "notes": str(row.get("notes") or "").strip(),
                    }
                )
                if created:
                    imported += 1
                else:
                    updated += 1
            except Exception as exc:
                skipped += 1
                errors.append(f"Fila {idx}: {exc}")
        return {
            "imported": imported,
            "updated": updated,
            "skipped": skipped,
            "created_equipment": created_equipment,
            "errors": errors[:10],
        }

    def import_filter_inventory(self, path: Path) -> dict:
        rows = read_inventory_import_rows(path)
        aggregated: dict[str, dict] = {}
        skipped = 0
        errors: list[str] = []
        for idx, row in enumerate(rows, 2):
            part_number = str(row.get("part_number") or "").strip().upper()
            part_key = normalize_part_key(part_number)
            quantity = parse_float(row.get("quantity"), None)
            if not part_key:
                skipped += 1
                errors.append(f"Fila {idx}: sin numero de parte.")
                continue
            if quantity is None:
                skipped += 1
                errors.append(f"Fila {idx}: cantidad invalida para {part_number}.")
                continue
            bucket = aggregated.setdefault(
                part_key,
                {
                    "part_number": part_number,
                    "quantity": 0.0,
                    "description": str(row.get("description") or "").strip().upper(),
                },
            )
            bucket["quantity"] += quantity
            if not bucket["description"] and row.get("description"):
                bucket["description"] = str(row.get("description") or "").strip().upper()
        now = datetime.now().isoformat(timespec="seconds")
        try:
            self.conn.execute("BEGIN")
            self.conn.execute("DELETE FROM filter_inventory")
            for item in aggregated.values():
                self.conn.execute(
                    """
                    INSERT INTO filter_inventory(part_number, quantity, description, source_file, imported_at)
                    VALUES(?, ?, ?, ?, ?)
                    """,
                    (item["part_number"], item["quantity"], item["description"], path.name, now),
                )
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise
        summary = self.filter_inventory_summary()
        return {
            "imported": len(aggregated),
            "total_quantity": sum(item["quantity"] for item in aggregated.values()),
            "skipped": skipped,
            "errors": errors[:10],
            "matched_filters": summary["matched_filters"],
            "shortage_filters": summary["shortage_filters"],
            "source_file": path.name,
        }

    def filter_inventory_rows(self):
        return self.conn.execute(
            """
            SELECT *
            FROM filter_inventory
            ORDER BY part_number
            """
        ).fetchall()

    def filter_inventory_map(self) -> dict[str, sqlite3.Row]:
        return {
            normalize_part_key(row["part_number"]): row
            for row in self.filter_inventory_rows()
            if normalize_part_key(row["part_number"])
        }

    def filter_inventory_quantity_for_part(self, part_number: str | None) -> float:
        key = normalize_part_key(part_number)
        if not key:
            return 0
        row = self.filter_inventory_map().get(key)
        return parse_float(row["quantity"], 0) if row else 0

    def filter_part_match_keys(self, row) -> list[str]:
        keys = []
        row_keys = row.keys() if hasattr(row, "keys") else []
        for field in ("part_number", "donaldson_part"):
            key = normalize_part_key(row[field] if field in row_keys else "")
            if key and key not in keys:
                keys.append(key)
        return keys

    def filter_inventory_status_for_rows(self, rows) -> dict[int, dict]:
        inventory = self.filter_inventory_map()
        status: dict[int, dict] = {}
        if not inventory:
            for row in rows:
                status[int(row["id"])] = {"available": None, "shortage": 0, "matched_part": ""}
            return status
        remaining = {key: parse_float(row["quantity"], 0) or 0 for key, row in inventory.items()}
        for row in rows:
            required = parse_float(row["quantity"], 0) or 0
            keys = self.filter_part_match_keys(row)
            selected_key = next((key for key in keys if key in remaining), keys[0] if keys else f"FILTER-{row['id']}")
            match = inventory.get(selected_key)
            available_before = remaining.get(selected_key, 0) if match else None
            used = min(required, max(available_before or 0, 0))
            if selected_key in remaining:
                remaining[selected_key] = (available_before or 0) - used
            shortage = max(required - used, 0)
            status[int(row["id"])] = {
                "available": available_before,
                "shortage": shortage,
                "matched_part": match["part_number"] if match else "",
            }
        return status

    def filter_inventory_shortages(self, filter_ids: list[int] | None = None) -> list[dict]:
        where = ["sf.active=1"]
        params: list = []
        if filter_ids:
            placeholders = ",".join("?" for _item in filter_ids)
            where.append(f"sf.id IN ({placeholders})")
            params.extend(filter_ids)
        rows = self.conn.execute(
            f"""
            SELECT sf.*, e.code AS equipment_code, e.description AS equipment_description
            FROM service_filter sf
            JOIN equipment e ON e.id=sf.equipment_id
            WHERE {' AND '.join(where)}
            ORDER BY e.code, sf.service_interval, sf.description, sf.part_number
            """,
            params,
        ).fetchall()
        inventory = self.filter_inventory_map()
        remaining = {key: parse_float(row["quantity"], 0) or 0 for key, row in inventory.items()}
        shortages: list[dict] = []
        for row in rows:
            required = parse_float(row["quantity"], 0) or 0
            keys = self.filter_part_match_keys(row)
            selected_key = next((key for key in keys if key in remaining), keys[0] if keys else f"FILTER-{row['id']}")
            available_before = remaining.get(selected_key, 0)
            used = min(required, max(available_before, 0))
            if selected_key in remaining:
                remaining[selected_key] = available_before - used
            shortage = max(required - used, 0)
            if shortage <= 0:
                continue
            matched = inventory.get(selected_key)
            shortages.append(
                {
                    "filter_id": row["id"],
                    "equipment_id": row["equipment_id"],
                    "equipment_code": row["equipment_code"],
                    "equipment_description": row["equipment_description"],
                    "service_interval": row["service_interval"],
                    "item_type": row["item_type"],
                    "part_number": row["part_number"],
                    "donaldson_part": row["donaldson_part"],
                    "description": row["description"],
                    "required": required,
                    "available_before": available_before if matched else 0,
                    "shortage": shortage,
                    "unit": row["unit"] or "PZA",
                    "matched_part": matched["part_number"] if matched else "",
                }
            )
        return shortages

    def filter_inventory_summary(self) -> dict:
        inventory_count = self.conn.execute("SELECT COUNT(*) AS total FROM filter_inventory").fetchone()["total"]
        rows = self.filter_parts()
        status = self.filter_inventory_status_for_rows(rows)
        matched = sum(1 for item in status.values() if item["available"] is not None)
        shortage = sum(1 for item in status.values() if item["shortage"] > 0)
        return {
            "inventory_parts": inventory_count,
            "registered_filters": len(rows),
            "matched_filters": matched,
            "shortage_filters": shortage,
        }

    def create_requisitions_from_filter_inventory_shortages(self, filter_ids: list[int] | None = None) -> dict:
        if not self.filter_inventory_rows():
            raise ValueError("Importa primero el inventario de almacen.")
        shortages = self.filter_inventory_shortages(filter_ids)
        if not shortages:
            return {"created": 0, "items": 0, "ids": [], "folios": []}
        grouped: dict[int, list[dict]] = {}
        for item in shortages:
            grouped.setdefault(int(item["equipment_id"]), []).append(item)
        unit_name = self.setting("UNIDAD", "Providencia").strip() or "Providencia"
        requisition_ids: list[int] = []
        folios: list[str] = []
        for equipment_id, items in grouped.items():
            equipment = self.equipment_by_id(equipment_id)
            equipment_code = equipment["code"] if equipment else items[0]["equipment_code"]
            requisition_id = self.save_requisition(
                {
                    "folio": self.next_requisition_folio(),
                    "request_date": today_iso(),
                    "authorization_date": today_iso(),
                    "equipment": equipment_code,
                    "cost_center": "",
                    "request_area": "MTTO",
                    "location": unit_name.upper(),
                    "requesting_unit": "TALLER CENTRAL",
                    "operating_unit": unit_name.upper(),
                    "priority": "URGENTE",
                    "recommendation": "ORIGINAL",
                    "status": "Abierta",
                    "notes": "Generada por faltantes detectados contra inventario de almacen.",
                }
            )
            for item in items:
                part_number = (item["part_number"] or item["donaldson_part"] or item["matched_part"] or "").strip().upper()
                description = item["description"] or "FILTRO/REFACCION"
                extra = f"Servicio {item['service_interval']}. Requerido {item['required']:g}, existencia {item['available_before']:g}."
                if item["donaldson_part"] and item["donaldson_part"] != item["part_number"]:
                    extra += f" Donaldson {item['donaldson_part']}."
                self.save_requisition_item(
                    requisition_id,
                    {
                        "quantity": item["shortage"] or 1,
                        "unit": item["unit"] or "PZA",
                        "part_number": part_number,
                        "description": f"{description} | {extra}",
                    },
                )
            row = self.requisition_by_id(requisition_id)
            requisition_ids.append(requisition_id)
            folios.append(row["folio"] if row else str(requisition_id))
        return {"created": len(requisition_ids), "items": len(shortages), "ids": requisition_ids, "folios": folios}

    def delete_filter_part(self, filter_id: int) -> None:
        self.conn.execute(
            "UPDATE service_filter SET active=0, updated_at=? WHERE id=?",
            (datetime.now().isoformat(timespec="seconds"), filter_id),
        )
        self.conn.commit()

    def next_requisition_folio(self) -> str:
        rows = self.conn.execute("SELECT folio FROM requisition WHERE folio LIKE 'REQ-%'").fetchall()
        last = 0
        for row in rows:
            try:
                last = max(last, int(str(row["folio"]).split("-")[-1]))
            except ValueError:
                pass
        return f"REQ-{last + 1:04d}"

    def requisition_rows(
        self,
        start: str | None = None,
        end: str | None = None,
        status: str | None = None,
        query: str | None = None,
        only_without_items: bool = False,
    ):
        params: list = []
        where = "1=1"
        normalized_start = parse_date(start)
        normalized_end = parse_date(end)
        if normalized_start and normalized_end:
            if normalized_end < normalized_start:
                normalized_start, normalized_end = normalized_end, normalized_start
            where += " AND r.request_date BETWEEN ? AND ?"
            params.extend([normalized_start, normalized_end])
        elif normalized_start:
            where += " AND r.request_date >= ?"
            params.append(normalized_start)
        elif normalized_end:
            where += " AND r.request_date <= ?"
            params.append(normalized_end)

        status_key = normalize_meter_type(status)
        if status_key and status_key != "TODAS":
            if status_key == "ABIERTAS":
                where += " AND UPPER(r.status) NOT IN ('SURTIDA', 'CANCELADA')"
            else:
                where += " AND UPPER(r.status)=?"
                params.append(status_key)

        query_text = (query or "").strip()
        if query_text:
            like = f"%{query_text.upper()}%"
            where += """
                AND (
                    UPPER(r.folio) LIKE ?
                    OR UPPER(r.equipment) LIKE ?
                    OR UPPER(r.request_area) LIKE ?
                    OR UPPER(r.priority) LIKE ?
                    OR UPPER(r.status) LIKE ?
                    OR UPPER(r.notes) LIKE ?
                    OR UPPER(COALESCE(wo.order_number, '')) LIKE ?
                )
            """
            params.extend([like] * 7)

        having = "HAVING items = 0" if only_without_items else ""
        return self.conn.execute(
            f"""
            SELECT r.*,
                   COALESCE(wo.order_number, '') AS work_order_number,
                   COALESCE(SUM(CASE WHEN ri.active=1 THEN 1 ELSE 0 END), 0) AS items
            FROM requisition r
            LEFT JOIN work_order wo ON wo.id=r.work_order_id
            LEFT JOIN requisition_item ri ON ri.requisition_id=r.id
            WHERE {where}
            GROUP BY r.id
            {having}
            ORDER BY r.request_date DESC, r.id DESC
            """,
            params,
        ).fetchall()

    def requisition_by_id(self, requisition_id: int):
        return self.conn.execute(
            """
            SELECT r.*, COALESCE(wo.order_number, '') AS work_order_number
            FROM requisition r
            LEFT JOIN work_order wo ON wo.id=r.work_order_id
            WHERE r.id=?
            """,
            (requisition_id,),
        ).fetchone()

    def requisition_by_folio(self, folio: str):
        return self.conn.execute(
            "SELECT * FROM requisition WHERE folio=?",
            ((folio or "").strip().upper(),),
        ).fetchone()

    def requisition_items(self, requisition_id: int):
        return self.conn.execute(
            """
            SELECT *
            FROM requisition_item
            WHERE requisition_id=? AND active=1
            ORDER BY sort_order, id
            """,
            (requisition_id,),
        ).fetchall()

    def requisition_item_by_id(self, item_id: int):
        return self.conn.execute("SELECT * FROM requisition_item WHERE id=?", (item_id,)).fetchone()

    def save_requisition(self, data: dict) -> int:
        folio = data.get("folio", "").strip().upper() or self.next_requisition_folio()
        self.conn.execute(
            """
            INSERT INTO requisition(
                folio, created_at, request_date, authorization_date, equipment, cost_center,
                request_area, location, requesting_unit, operating_unit, work_order_id, priority,
                recommendation, status, notes
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                folio,
                datetime.now().isoformat(timespec="seconds"),
                parse_date(data.get("request_date")) or today_iso(),
                parse_date(data.get("authorization_date")) or parse_date(data.get("request_date")) or today_iso(),
                data.get("equipment", "").strip().upper(),
                data.get("cost_center", "").strip().upper(),
                data.get("request_area", "").strip().upper(),
                data.get("location", "").strip().upper(),
                data.get("requesting_unit", "").strip().upper(),
                data.get("operating_unit", "").strip().upper(),
                int(data["work_order_id"]) if data.get("work_order_id") else None,
                data.get("priority", "URGENTE").strip().upper() or "URGENTE",
                data.get("recommendation", "ORIGINAL").strip().upper() or "ORIGINAL",
                data.get("status", "Abierta").strip() or "Abierta",
                data.get("notes", "").strip(),
            ),
        )
        self.conn.commit()
        return self.conn.execute("SELECT id FROM requisition WHERE folio=?", (folio,)).fetchone()["id"]

    def update_requisition(self, requisition_id: int, data: dict) -> None:
        self.conn.execute(
            """
            UPDATE requisition
            SET folio=?, request_date=?, authorization_date=?, equipment=?, cost_center=?,
                request_area=?, location=?, requesting_unit=?, operating_unit=?, priority=?,
                recommendation=?, status=?, notes=?
            WHERE id=?
            """,
            (
                data.get("folio", "").strip().upper() or self.next_requisition_folio(),
                parse_date(data.get("request_date")) or today_iso(),
                parse_date(data.get("authorization_date")) or parse_date(data.get("request_date")) or today_iso(),
                data.get("equipment", "").strip().upper(),
                data.get("cost_center", "").strip().upper(),
                data.get("request_area", "").strip().upper(),
                data.get("location", "").strip().upper(),
                data.get("requesting_unit", "").strip().upper(),
                data.get("operating_unit", "").strip().upper(),
                data.get("priority", "URGENTE").strip().upper() or "URGENTE",
                data.get("recommendation", "ORIGINAL").strip().upper() or "ORIGINAL",
                data.get("status", "Abierta").strip() or "Abierta",
                data.get("notes", "").strip(),
                requisition_id,
            ),
        )
        self.conn.commit()

    def update_requisition_status(self, requisition_id: int, status: str) -> None:
        status_text = status.strip() or "Abierta"
        authorization_date = today_iso() if normalize_meter_type(status_text) == "AUTORIZADA" else ""
        self.conn.execute(
            """
            UPDATE requisition
            SET status=?,
                authorization_date=CASE WHEN ? <> '' AND authorization_date='' THEN ? ELSE authorization_date END
            WHERE id=?
            """,
            (status_text, authorization_date, authorization_date, requisition_id),
        )
        self.conn.commit()

    def delete_requisition(self, requisition_id: int) -> None:
        self.conn.execute("DELETE FROM requisition WHERE id=?", (requisition_id,))
        self.conn.commit()

    def save_requisition_item(self, requisition_id: int, data: dict) -> int:
        row = self.conn.execute(
            "SELECT COALESCE(MAX(sort_order), 0) + 1 AS next_order FROM requisition_item WHERE requisition_id=?",
            (requisition_id,),
        ).fetchone()
        self.conn.execute(
            """
            INSERT INTO requisition_item(
                requisition_id, quantity, unit, part_number, description, sort_order, active
            ) VALUES(?, ?, ?, ?, ?, ?, 1)
            """,
            (
                requisition_id,
                parse_float(data.get("quantity"), 1) or 1,
                data.get("unit", "PZA").strip().upper() or "PZA",
                data.get("part_number", "").strip().upper(),
                data.get("description", "").strip().upper(),
                int(row["next_order"] or 1),
            ),
        )
        self.conn.commit()
        return self.conn.execute("SELECT last_insert_rowid() AS id").fetchone()["id"]

    def update_requisition_item(self, item_id: int, data: dict) -> None:
        self.conn.execute(
            """
            UPDATE requisition_item
            SET quantity=?, unit=?, part_number=?, description=?, active=1
            WHERE id=?
            """,
            (
                parse_float(data.get("quantity"), 1) or 1,
                data.get("unit", "PZA").strip().upper() or "PZA",
                data.get("part_number", "").strip().upper(),
                data.get("description", "").strip().upper(),
                item_id,
            ),
        )
        self.conn.commit()

    def delete_requisition_item(self, item_id: int) -> None:
        self.conn.execute("UPDATE requisition_item SET active=0 WHERE id=?", (item_id,))
        self.conn.commit()

    def import_requisitions_excel(self, path: Path) -> dict:
        wb = load_workbook(path, read_only=True, data_only=True, keep_vba=True)
        imported = 0
        skipped = 0
        for sheet_name in wb.sheetnames:
            if not sheet_name.upper().startswith("REQ-"):
                continue
            ws = wb[sheet_name]
            folio = str(ws["C15"].value or sheet_name).strip().upper()
            if self.conn.execute("SELECT 1 FROM requisition WHERE folio=?", (folio,)).fetchone():
                skipped += 1
                continue
            data = {
                "folio": folio,
                "request_date": parse_date(ws["K10"].value) or parse_date(ws["I10"].value) or today_iso(),
                "authorization_date": parse_date(ws["I10"].value) or parse_date(ws["K10"].value) or today_iso(),
                "equipment": ws["C14"].value or "",
                "cost_center": ws["C12"].value or "",
                "request_area": ws["F15"].value or "",
                "location": ws["J15"].value or "",
                "requesting_unit": ws["D10"].value or "",
                "operating_unit": ws["G10"].value or "",
                "priority": ws["H14"].value or "URGENTE",
                "recommendation": ws["G17"].value or "ORIGINAL",
                "status": "Abierta",
            }
            requisition_id = self.save_requisition(data)
            for row in ws.iter_rows(min_row=20, max_row=ws.max_row, max_col=6, values_only=True):
                quantity, unit, part_number, _d, _e, description = row
                if quantity is None and not part_number and not description:
                    continue
                if parse_float(quantity) is None and not description:
                    continue
                self.save_requisition_item(
                    requisition_id,
                    {
                        "quantity": quantity or 1,
                        "unit": unit or "PZA",
                        "part_number": part_number or "",
                        "description": description or "",
                    },
                )
            imported += 1
        wb.close()
        return {"imported": imported, "skipped": skipped}

    def add_equipment(self, code: str, description: str, family: str, status: str = "DISPONIBLE") -> int:
        code = code.strip().upper()
        if not code:
            raise ValueError("El numero economico es obligatorio.")
        self.conn.execute(
            """
            INSERT INTO equipment(code, description, family, status)
            VALUES(?, ?, ?, ?)
            ON CONFLICT(code) DO UPDATE SET
                description=COALESCE(NULLIF(excluded.description,''), equipment.description),
                family=COALESCE(NULLIF(excluded.family,''), equipment.family),
                status=COALESCE(NULLIF(excluded.status,''), equipment.status),
                active=1
            """,
            (code, description.strip(), family.strip(), status.strip() or "DISPONIBLE"),
        )
        self.conn.commit()
        return self.conn.execute("SELECT id FROM equipment WHERE code=?", (code,)).fetchone()["id"]

    def add_component(
        self,
        equipment_id: int,
        name: str,
        current_meter: float = 0,
        last_service_meter: float | None = None,
        interval: float = 250,
        daily_average: float = 8,
        meter_type: str = "HOROMETRO",
    ) -> int:
        name = (name or "MOTOR").strip().upper()
        last = current_meter if last_service_meter is None else last_service_meter
        meter_type_value = normalize_meter_type(meter_type)
        if not meter_type_value or meter_type_value == "HOROMETRO":
            meter_type_value = meter_types_for_component("", name)[0]
        self.conn.execute(
            """
            INSERT INTO component(equipment_id, name, meter_type, current_meter, last_service_meter, service_interval, daily_average, active)
            VALUES(?, ?, ?, ?, ?, ?, ?, 1)
            ON CONFLICT(equipment_id, name) DO UPDATE SET
                meter_type=CASE
                    WHEN excluded.meter_type <> '' THEN excluded.meter_type
                    ELSE component.meter_type
                END,
                current_meter=MAX(component.current_meter, excluded.current_meter),
                last_service_meter=CASE
                    WHEN excluded.last_service_meter > 0 THEN excluded.last_service_meter
                    ELSE component.last_service_meter
                END,
                service_interval=CASE
                    WHEN excluded.service_interval > 0 THEN excluded.service_interval
                    ELSE component.service_interval
                END,
                daily_average=CASE
                    WHEN excluded.daily_average > 0 THEN excluded.daily_average
                    ELSE component.daily_average
                END,
                active=1
            """,
            (equipment_id, name, meter_type_value, current_meter or 0, last or 0, interval or 250, daily_average or 8),
        )
        self.conn.commit()
        return self.conn.execute(
            "SELECT id FROM component WHERE equipment_id=? AND name=?", (equipment_id, name)
        ).fetchone()["id"]

    def update_equipment(self, equipment_id: int, code: str, description: str, family: str, status: str) -> None:
        code = code.strip().upper()
        if not code:
            raise ValueError("El numero economico es obligatorio.")
        self.conn.execute(
            """
            UPDATE equipment
            SET code=?, description=?, family=?, status=?
            WHERE id=?
            """,
            (code, description.strip(), family.strip(), status.strip() or "DISPONIBLE", equipment_id),
        )
        self.conn.commit()

    def merge_equipment(self, source_id: int, target_id: int, data: dict) -> None:
        if source_id == target_id:
            return
        source = self.equipment_by_id(source_id)
        target = self.equipment_by_id(target_id)
        if not source or not target:
            raise ValueError("No se encontro el equipo para fusionar.")
        description = data.get("description", "").strip() or target["description"]
        family = data.get("family", "").strip() or target["family"]
        status = data.get("status", "").strip() or target["status"] or "DISPONIBLE"
        try:
            self.conn.execute("BEGIN")
            for component in self.conn.execute(
                "SELECT * FROM component WHERE equipment_id=?",
                (source_id,),
            ).fetchall():
                target_component = self.conn.execute(
                    "SELECT * FROM component WHERE equipment_id=? AND name=?",
                    (target_id, component["name"]),
                ).fetchone()
                if target_component:
                    target_component_id = target_component["id"]
                    self.conn.execute(
                        """
                        UPDATE component
                        SET meter_type=CASE WHEN meter_type='' OR meter_type='HOROMETRO' THEN ? ELSE meter_type END,
                            current_meter=MAX(current_meter, ?),
                            last_service_meter=MAX(last_service_meter, ?),
                            service_interval=CASE WHEN service_interval > 0 THEN service_interval ELSE ? END,
                            daily_average=CASE WHEN daily_average > 0 THEN daily_average ELSE ? END,
                            active=CASE WHEN ? > 0 THEN 1 ELSE active END
                        WHERE id=?
                        """,
                        (
                            component["meter_type"] or meter_types_for_component("", component["name"])[0],
                            component["current_meter"] or 0,
                            component["last_service_meter"] or 0,
                            component["service_interval"] or 250,
                            component["daily_average"] or 8,
                            component["active"] if "active" in component.keys() else 1,
                            target_component_id,
                        ),
                    )
                    self.conn.execute(
                        "UPDATE capture SET component_id=? WHERE component_id=?",
                        (target_component_id, component["id"]),
                    )
                    self.conn.execute(
                        "UPDATE preventive_service SET component_id=? WHERE component_id=?",
                        (target_component_id, component["id"]),
                    )
                    self.conn.execute(
                        "UPDATE work_order SET component_id=? WHERE component_id=?",
                        (target_component_id, component["id"]),
                    )
                    self.conn.execute("DELETE FROM component WHERE id=?", (component["id"],))
                else:
                    self.conn.execute(
                        "UPDATE component SET equipment_id=? WHERE id=?",
                        (target_id, component["id"]),
                    )
            for table in ("capture", "preventive_service", "tire", "tire_event", "work_order", "service_filter"):
                self.conn.execute(
                    f"UPDATE {table} SET equipment_id=? WHERE equipment_id=?",
                    (target_id, source_id),
                )
            self.conn.execute(
                """
                UPDATE equipment
                SET description=?, family=?, status=?, active=1
                WHERE id=?
                """,
                (description, family, status, target_id),
            )
            self.conn.execute("DELETE FROM equipment WHERE id=?", (source_id,))
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

    def delete_equipment(self, equipment_id: int) -> None:
        self.conn.execute(
            """
            UPDATE equipment
            SET active=0, status='ELIMINADO'
            WHERE id=?
            """,
            (equipment_id,),
        )
        self.conn.commit()

    def update_component(
        self,
        component_id: int,
        name: str,
        meter_type: str,
        current_meter: float,
        last_service_meter: float,
        service_interval: float,
        daily_average: float,
    ) -> None:
        name = (name or "MOTOR").strip().upper()
        meter_type_value = normalize_meter_type(meter_type) or meter_types_for_component("", name)[0]
        self.conn.execute(
            """
            UPDATE component
            SET name=?, meter_type=?, current_meter=?, last_service_meter=?, service_interval=?, daily_average=?, active=1
            WHERE id=?
            """,
            (name, meter_type_value, current_meter, last_service_meter, service_interval, daily_average, component_id),
        )
        self.conn.commit()

    def delete_component(self, component_id: int) -> None:
        self.conn.execute("UPDATE component SET active=0 WHERE id=?", (component_id,))
        self.conn.commit()

    def update_capture(self, capture_id: int, data: dict) -> None:
        equipment_id = int(data["equipment_id"])
        component_id = int(data["component_id"]) if data.get("component_id") else None
        hi = parse_float(data.get("hi"), 0) or 0
        hf = parse_float(data.get("hf"), 0) or 0
        worked = worked_hours_from_meters(data.get("hi"), data.get("hf"), data.get("worked_hours"))
        oil_values = [parse_float(data.get(column), 0) or 0 for column in OIL_DB_COLUMNS]
        detailed_oil_total = sum(oil_values)
        oil_total = detailed_oil_total or (parse_float(data.get("oil_liters"), 0) or 0)
        self.conn.execute(
            """
            UPDATE capture
            SET work_date=?, shift=?, equipment_id=?, component_id=?, hi=?, hf=?, worked_hours=?,
                mp_hours=?, mc_hours=?, standby_hours=?, stops=?, oil_liters=?,
                oil_motor_15w40=?, oil_hco_iso68=?, oil_trans_sae30=?, oil_sae50=?,
                oil_85w140=?, almo_liters=?, coolant_liters=?,
                fault=?, wear=?, status=?, observations=?
            WHERE id=?
            """,
            (
                data["work_date"],
                normalize_capture_shift(data.get("shift")),
                equipment_id,
                component_id,
                hi,
                hf,
                worked,
                parse_float(data.get("mp_hours"), 0) or 0,
                parse_float(data.get("mc_hours"), 0) or 0,
                parse_float(data.get("standby_hours"), 0) or 0,
                int(parse_float(data.get("stops"), 0) or 0),
                oil_total,
                *oil_values,
                data.get("fault", "").strip(),
                data.get("wear", "").strip(),
                data.get("status", "Disponible").strip(),
                data.get("observations", "").strip(),
                capture_id,
            ),
        )
        if component_id and hf:
            self.conn.execute("UPDATE component SET current_meter=MAX(current_meter, ?) WHERE id=?", (hf, component_id))
        self.conn.execute("UPDATE equipment SET status=? WHERE id=?", (data.get("status", "Disponible"), equipment_id))
        self.sync_capture_lubricant_movements(capture_id, data)
        self.conn.commit()

    def delete_capture(self, capture_id: int) -> None:
        row = self.conn.execute(
            "SELECT equipment_id, component_id FROM capture WHERE id=?",
            (capture_id,),
        ).fetchone()
        if not row:
            raise ValueError("No se encontro la captura seleccionada.")
        equipment_id = row["equipment_id"]
        component_id = row["component_id"]
        self.conn.execute("DELETE FROM lubricant_movement WHERE movement_type='CONSUMO_BITACORA' AND capture_id=?", (capture_id,))
        self.conn.execute("DELETE FROM capture WHERE id=?", (capture_id,))
        if component_id:
            meter_row = self.conn.execute(
                """
                SELECT COALESCE(MAX(hf), 0) AS current_meter
                FROM capture
                WHERE component_id=? AND hf IS NOT NULL AND hf > 0
                """,
                (component_id,),
            ).fetchone()
            self.conn.execute(
                "UPDATE component SET current_meter=? WHERE id=?",
                (meter_row["current_meter"] or 0, component_id),
            )
        status_row = self.conn.execute(
            """
            SELECT status
            FROM capture
            WHERE equipment_id=? AND status <> ''
            ORDER BY work_date DESC, captured_at DESC, id DESC
            LIMIT 1
            """,
            (equipment_id,),
        ).fetchone()
        if status_row:
            self.conn.execute("UPDATE equipment SET status=? WHERE id=?", (status_row["status"], equipment_id))
        self.conn.commit()

    def save_capture(self, data: dict) -> int:
        equipment_id = int(data["equipment_id"])
        component_id = int(data["component_id"]) if data.get("component_id") else None
        hi = parse_float(data.get("hi"), 0) or 0
        hf = parse_float(data.get("hf"), 0) or 0
        worked = worked_hours_from_meters(data.get("hi"), data.get("hf"), data.get("worked_hours"))
        oil_values = [parse_float(data.get(column), 0) or 0 for column in OIL_DB_COLUMNS]
        detailed_oil_total = sum(oil_values)
        oil_total = detailed_oil_total or (parse_float(data.get("oil_liters"), 0) or 0)
        values = (
            datetime.now().isoformat(timespec="seconds"),
            data["work_date"],
            normalize_capture_shift(data.get("shift")),
            equipment_id,
            component_id,
            hi,
            hf,
            worked,
            parse_float(data.get("mp_hours"), 0) or 0,
            parse_float(data.get("mc_hours"), 0) or 0,
            parse_float(data.get("standby_hours"), 0) or 0,
            int(parse_float(data.get("stops"), 0) or 0),
            oil_total,
            *oil_values,
            data.get("fault", "").strip(),
            data.get("wear", "").strip(),
            data.get("status", "Disponible").strip(),
            data.get("observations", "").strip(),
        )
        self.conn.execute(
            """
            INSERT INTO capture(
                captured_at, work_date, shift, equipment_id, component_id, hi, hf, worked_hours,
                mp_hours, mc_hours, standby_hours, stops, oil_liters,
                oil_motor_15w40, oil_hco_iso68, oil_trans_sae30, oil_sae50,
                oil_85w140, almo_liters, coolant_liters,
                fault, wear, status, observations
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            values,
        )
        capture_id = self.conn.execute("SELECT last_insert_rowid() AS id").fetchone()["id"]
        if component_id and hf:
            self.conn.execute(
                "UPDATE component SET current_meter=MAX(current_meter, ?) WHERE id=?",
                (hf, component_id),
            )
        self.conn.execute("UPDATE equipment SET status=? WHERE id=?", (data.get("status", "Disponible"), equipment_id))
        self.sync_capture_lubricant_movements(int(capture_id), data)
        self.conn.commit()
        return int(capture_id)

    def save_mobile_capture(self, data: dict, source_device: str = "", user_name: str = "") -> tuple[int, bool]:
        mobile_id = str(data.get("mobile_id") or "").strip()
        if not mobile_id:
            raise ValueError("La captura movil no trae identificador.")
        existing = self.conn.execute(
            "SELECT capture_id FROM mobile_sync_log WHERE mobile_id=?",
            (mobile_id,),
        ).fetchone()
        if existing:
            return int(existing["capture_id"]), False

        equipment_code = canonical_equipment_code(str(data.get("equipment_code") or data.get("equipment") or ""))
        if not equipment_code:
            raise ValueError("La captura movil no trae equipo.")
        equipment = self.equipment_by_code(equipment_code)
        if not equipment:
            raise ValueError(f"No existe el equipo {equipment_code} en la base central.")

        component_id = None
        component_name = str(data.get("component_name") or data.get("component") or "").strip().upper()
        if component_name:
            component = self.conn.execute(
                """
                SELECT id
                FROM component
                WHERE equipment_id=? AND UPPER(name)=? AND active=1
                LIMIT 1
                """,
                (equipment["id"], component_name),
            ).fetchone()
            if component:
                component_id = component["id"]

        meter_error = self.meter_progression_error(
            int(equipment["id"]),
            int(component_id) if component_id else None,
            str(data.get("work_date") or today_iso()),
            data.get("hi"),
            data.get("hf"),
            data.get("shift"),
        )
        if meter_error:
            raise ValueError(meter_error)

        observations_parts = [
            str(data.get("observations") or "").strip(),
            str(data.get("details") or "").strip(),
        ]
        observations = "\n".join(part for part in observations_parts if part)
        capture_data = {
            "work_date": parse_date(data.get("work_date")) or today_iso(),
            "shift": normalize_capture_shift(data.get("shift") or data.get("turno") or data.get("shift_name")),
            "equipment_id": equipment["id"],
            "component_id": component_id,
            "hi": data.get("hi", 0),
            "hf": data.get("hf", 0),
            "worked_hours": data.get("worked_hours", ""),
            "mp_hours": data.get("mp_hours", 0),
            "mc_hours": data.get("mc_hours", 0),
            "standby_hours": data.get("standby_hours", 0),
            "stops": data.get("stops", 0),
            "oil_liters": data.get("oil_liters", 0),
            "oil_motor_15w40": data.get("oil_motor_15w40", 0),
            "oil_hco_iso68": data.get("oil_hco_iso68", 0),
            "oil_trans_sae30": data.get("oil_trans_sae30", 0),
            "oil_sae50": data.get("oil_sae50", 0),
            "oil_85w140": data.get("oil_85w140", 0),
            "almo_liters": data.get("almo_liters", 0),
            "coolant_liters": data.get("coolant_liters", 0),
            "fault": str(data.get("fault") or "").strip(),
            "wear": str(data.get("wear") or "").strip(),
            "status": str(data.get("status") or "Disponible").strip(),
            "observations": observations,
        }
        capture_id = self.save_capture(capture_data)
        self.conn.execute(
            """
            INSERT INTO mobile_sync_log(mobile_id, capture_id, source_device, user_name, payload_json, synced_at)
            VALUES(?, ?, ?, ?, ?, ?)
            """,
            (
                mobile_id,
                capture_id,
                source_device.strip(),
                user_name.strip(),
                json.dumps(data, ensure_ascii=False),
                datetime.now().isoformat(timespec="seconds"),
            ),
        )
        self.conn.commit()
        return int(capture_id), True

    def save_assistant_change_log(self, entry: dict) -> None:
        self.conn.execute(
            """
            INSERT INTO assistant_change_log(
                created_at, source_file, action, capture_id, equipment_code, work_date, shift, summary, payload_json
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                datetime.now().isoformat(timespec="seconds"),
                str(entry.get("source_file") or ""),
                str(entry.get("action") or ""),
                entry.get("capture_id"),
                str(entry.get("equipment_code") or ""),
                str(entry.get("work_date") or ""),
                str(entry.get("shift") or ""),
                str(entry.get("summary") or ""),
                json.dumps(entry.get("payload") or {}, ensure_ascii=False),
            ),
        )
        self.conn.commit()

    def add_capture_evidence(
        self,
        capture_id: int,
        file_path: Path,
        file_name: str = "",
        mime_type: str = "",
        captured_at: str = "",
        source: str = "mobile",
    ) -> int:
        self.conn.execute(
            """
            INSERT INTO capture_evidence(capture_id, file_path, file_name, mime_type, captured_at, source, created_at)
            VALUES(?, ?, ?, ?, ?, ?, ?)
            """,
            (
                int(capture_id),
                str(file_path),
                file_name,
                mime_type,
                captured_at,
                source,
                datetime.now().isoformat(timespec="seconds"),
            ),
        )
        evidence_id = self.conn.execute("SELECT last_insert_rowid() AS id").fetchone()["id"]
        self.conn.commit()
        return int(evidence_id)

    def dashboard(self, start: str, end: str) -> dict:
        row = self.conn.execute(
            """
            SELECT
                COUNT(*) AS captures,
                COALESCE(SUM(worked_hours), 0) AS worked,
                COALESCE(SUM(mp_hours), 0) AS mp,
                COALESCE(SUM(mc_hours), 0) AS mc,
                COALESCE(SUM(standby_hours), 0) AS standby,
                COALESCE(SUM(stops), 0) AS stops,
                COALESCE(SUM(oil_liters), 0) AS oil,
                COALESCE(SUM(oil_motor_15w40), 0) AS oil_motor_15w40,
                COALESCE(SUM(oil_hco_iso68), 0) AS oil_hco_iso68,
                COALESCE(SUM(oil_trans_sae30), 0) AS oil_trans_sae30,
                COALESCE(SUM(oil_sae50), 0) AS oil_sae50,
                COALESCE(SUM(oil_85w140), 0) AS oil_85w140,
                COALESCE(SUM(almo_liters), 0) AS almo_liters,
                COALESCE(SUM(coolant_liters), 0) AS coolant_liters
            FROM capture
            WHERE work_date BETWEEN ? AND ?
            """,
            (start, end),
        ).fetchone()
        kpi_totals = self.kpi_report("Todos", start, end)["totals"]
        compliance = self.maintenance_compliance(start, end)
        return {
            "captures": row["captures"],
            "worked": kpi_totals["worked"],
            "mp": kpi_totals["mp"],
            "mc": kpi_totals["mc"],
            "standby": row["standby"],
            "stops": row["stops"],
            "oil": row["oil"],
            "oil_detail": {column: row[column] for column in OIL_DB_COLUMNS},
            "availability": kpi_totals["availability"],
            "utilization": kpi_totals["utilization"],
            "tmef": kpi_totals["tmef"],
            "tmpr": kpi_totals["tmpr"],
            "mtbf": kpi_totals["tmef"],
            "mttr": kpi_totals["tmpr"],
            "pm_compliance": compliance["pm_compliance"],
            "schedule_compliance": compliance["schedule_compliance"],
            "planned_pm": compliance["planned_pm"],
            "completed_pm": compliance["completed_pm"],
            "completed_pm_on_time": compliance["completed_pm_on_time"],
        }

    def maintenance_compliance(self, start: str, end: str) -> dict:
        start_date = datetime.strptime(parse_date(start) or today_iso(), "%Y-%m-%d").date()
        end_date = datetime.strptime(parse_date(end) or today_iso(), "%Y-%m-%d").date()
        if end_date < start_date:
            start_date, end_date = end_date, start_date
        start, end = start_date.isoformat(), end_date.isoformat()

        completed_rows = self.conn.execute(
            """
            SELECT equipment_id, component_id, due_date, completed_date
            FROM preventive_service
            WHERE COALESCE(due_date, completed_date, '') BETWEEN ? AND ?
              AND COALESCE(completed_date, '') <> ''
            """,
            (start, end),
        ).fetchall()
        completed_keys = {
            (row["equipment_id"], row["component_id"], parse_date(row["due_date"]) or parse_date(row["completed_date"]) or "")
            for row in completed_rows
        }
        pending_keys: set[tuple[int, int, str]] = set()
        for row in self.service_rows():
            projected = parse_date(row.projected_date)
            projected_day = datetime.strptime(projected, "%Y-%m-%d").date() if projected else start_date
            if row.status in ("VENCIDO", "URGENTE") or start_date <= projected_day <= end_date:
                key = (row.equipment_id, row.component_id, projected_day.isoformat())
                if key not in completed_keys:
                    pending_keys.add(key)

        completed_pm = len(completed_rows)
        completed_on_time = 0
        for row in completed_rows:
            due_text = parse_date(row["due_date"])
            completed_text = parse_date(row["completed_date"])
            if not due_text or not completed_text:
                completed_on_time += 1
                continue
            due_day = datetime.strptime(due_text, "%Y-%m-%d").date()
            completed_day = datetime.strptime(completed_text, "%Y-%m-%d").date()
            if completed_day <= due_day:
                completed_on_time += 1

        planned_pm = completed_pm + len(pending_keys)
        pm_compliance = clamp_percent((completed_on_time / planned_pm) * 100) if planned_pm else 100

        order_totals = self.conn.execute(
            """
            SELECT
                COUNT(*) AS planned,
                SUM(CASE WHEN UPPER(status)='TERMINADA' THEN 1 ELSE 0 END) AS completed
            FROM work_order
            WHERE work_date BETWEEN ? AND ?
              AND UPPER(maintenance_type)='PREVENTIVO'
            """,
            (start, end),
        ).fetchone()
        planned_orders = int(order_totals["planned"] or 0)
        completed_orders = int(order_totals["completed"] or 0)
        if planned_orders:
            schedule_compliance = clamp_percent((completed_orders / planned_orders) * 100)
        else:
            schedule_compliance = clamp_percent((completed_pm / planned_pm) * 100) if planned_pm else 100

        return {
            "planned_pm": planned_pm,
            "pending_pm": len(pending_keys),
            "completed_pm": completed_pm,
            "completed_pm_on_time": completed_on_time,
            "pm_compliance": pm_compliance,
            "planned_orders": planned_orders,
            "completed_orders": completed_orders,
            "schedule_compliance": schedule_compliance,
        }

    def system_alerts(self, start: str, end: str) -> list[tuple[str, ...]]:
        alerts: list[tuple[str, ...]] = []

        def add_alert(
            level: str,
            module: str,
            detail: str,
            action: str,
            target_type: str = "",
            target_id: str | int = "",
        ) -> None:
            alerts.append((level, module, detail, action, target_type, str(target_id or "")))

        start_date = datetime.strptime(parse_date(start) or today_iso(), "%Y-%m-%d").date()
        end_date = datetime.strptime(parse_date(end) or today_iso(), "%Y-%m-%d").date()
        if end_date < start_date:
            start_date, end_date = end_date, start_date
        start, end = start_date.isoformat(), end_date.isoformat()
        data = self.dashboard(start, end)
        target_availability = parse_float(self.setting("META_DISPONIBILIDAD", "85"), 85) or 85
        target_utilization = parse_float(self.setting("META_UTILIZACION", "75"), 75) or 75
        target_pm_compliance = parse_float(self.setting("META_CUMPLIMIENTO_PM", "90"), 90) or 90
        target_schedule_compliance = parse_float(self.setting("META_CUMPLIMIENTO_PLAN", "90"), 90) or 90
        if data["availability"] < target_availability:
            add_alert(
                "ALTA",
                "KPI",
                f"Disponibilidad {data['availability']:.1f}% por debajo de meta {target_availability:.1f}%.",
                "Revisar MP, MC y fallas del periodo.",
                "dashboard",
            )
        if data["utilization"] < target_utilization:
            add_alert(
                "MEDIA",
                "KPI",
                f"Utilizacion {data['utilization']:.1f}% por debajo de meta {target_utilization:.1f}%.",
                "Validar horas trabajadas y standby.",
                "dashboard",
            )
        if data["pm_compliance"] < target_pm_compliance:
            add_alert(
                "MEDIA",
                "Preventivos",
                f"Cumplimiento PM {data['pm_compliance']:.1f}% por debajo de meta {target_pm_compliance:.1f}%.",
                "Cerrar preventivos programados a tiempo y revisar vencidos.",
                "weekly_plan",
            )
        if data["schedule_compliance"] < target_schedule_compliance:
            add_alert(
                "MEDIA",
                "Plan semanal",
                f"Cumplimiento del plan {data['schedule_compliance']:.1f}% por debajo de meta {target_schedule_compliance:.1f}%.",
                "Revisar OT preventivas abiertas y servicios no ejecutados.",
                "weekly_plan",
            )

        bad_meter_row = self.conn.execute(
            """
            SELECT id
            FROM capture
            WHERE work_date BETWEEN ? AND ?
              AND hi IS NOT NULL AND hf IS NOT NULL
              AND hf < hi
            ORDER BY work_date DESC, id DESC
            LIMIT 1
            """,
            (start, end),
        ).fetchone()
        bad_meters = self.conn.execute(
            """
            SELECT COUNT(*) AS total
            FROM capture
            WHERE work_date BETWEEN ? AND ?
              AND hi IS NOT NULL AND hf IS NOT NULL
              AND hf < hi
            """,
            (start, end),
        ).fetchone()["total"]
        if bad_meters:
            add_alert(
                "ALTA",
                "Captura",
                f"{bad_meters} captura(s) tienen HF menor que HI.",
                "Corregir horometros para evitar horas negativas.",
                "capture",
                bad_meter_row["id"] if bad_meter_row else "",
            )

        zero_capture_row = self.conn.execute(
            """
            SELECT id
            FROM capture
            WHERE work_date BETWEEN ? AND ?
              AND COALESCE(worked_hours, 0)=0
              AND COALESCE(mp_hours, 0)=0
              AND COALESCE(mc_hours, 0)=0
              AND COALESCE(standby_hours, 0)=0
            ORDER BY work_date DESC, id DESC
            LIMIT 1
            """,
            (start, end),
        ).fetchone()
        zero_rows = self.conn.execute(
            """
            SELECT COUNT(*) AS total
            FROM capture
            WHERE work_date BETWEEN ? AND ?
              AND COALESCE(worked_hours, 0)=0
              AND COALESCE(mp_hours, 0)=0
              AND COALESCE(mc_hours, 0)=0
              AND COALESCE(standby_hours, 0)=0
            """,
            (start, end),
        ).fetchone()["total"]
        if zero_rows:
            add_alert(
                "MEDIA",
                "Captura",
                f"{zero_rows} captura(s) estan en cero sin MP, MC ni stand by.",
                "Confirmar si fueron omitidas o si falta capturar horas.",
                "capture",
                zero_capture_row["id"] if zero_capture_row else "",
            )

        alert_day = date.today()
        if not (start_date <= alert_day <= end_date):
            alert_day = end_date
        equipment_rows = [
            row
            for row in self.equipment()
            if is_real_equipment_code(row["code"])
        ]
        captured_ids = {
            row["equipment_id"]
            for row in self.conn.execute(
                "SELECT DISTINCT equipment_id FROM capture WHERE work_date=?",
                (alert_day.isoformat(),),
            ).fetchall()
        }
        missing_equipment = [row for row in equipment_rows if row["id"] not in captured_ids]
        missing_count = len(missing_equipment)
        if equipment_rows and missing_count:
            severity = "ALTA" if missing_count == len(equipment_rows) else "MEDIA"
            add_alert(
                severity,
                "Captura diaria",
                f"{missing_count} de {len(equipment_rows)} equipo(s) sin captura el {alert_day.isoformat()}.",
                "Completar la captura diaria para no afectar KPI.",
                "capture_missing",
                f"{alert_day.isoformat()}|{missing_equipment[0]['id']}",
            )

        services = self.service_rows()
        vencidos = sum(1 for row in services if row.status == "VENCIDO")
        urgentes = sum(1 for row in services if row.status == "URGENTE")
        first_vencido = next((row for row in services if row.status == "VENCIDO"), None)
        first_urgente = next((row for row in services if row.status == "URGENTE"), None)
        if vencidos:
            add_alert(
                "ALTA",
                "Preventivos",
                f"{vencidos} servicio(s) preventivo(s) vencido(s).",
                "Revisar cronograma de preventivos.",
                "service",
                first_vencido.component_id if first_vencido else "",
            )
        if urgentes:
            add_alert(
                "MEDIA",
                "Preventivos",
                f"{urgentes} servicio(s) preventivo(s) urgentes.",
                "Programar antes de que rebasen horometro.",
                "service",
                first_urgente.component_id if first_urgente else "",
            )

        open_req_rows = self.conn.execute(
            """
            SELECT id
            FROM requisition
            WHERE UPPER(status) IN ('ABIERTA', 'AUTORIZADA')
            ORDER BY request_date, id
            """
        ).fetchall()
        open_reqs = len(open_req_rows)
        if open_reqs:
            add_alert(
                "MEDIA",
                "Requisiciones",
                f"{open_reqs} requisicion(es) abiertas o autorizadas.",
                "Dar seguimiento a surtido/cierre.",
                "requisition",
                open_req_rows[0]["id"] if open_req_rows else "",
            )
        req_without_items = self.conn.execute(
            """
            SELECT r.id
            FROM requisition r
            LEFT JOIN requisition_item ri ON ri.requisition_id=r.id AND ri.active=1
            GROUP BY r.id
            HAVING COUNT(ri.id)=0
            ORDER BY r.request_date, r.id
            """
        ).fetchall()
        if req_without_items:
            add_alert(
                "ALTA",
                "Requisiciones",
                f"{len(req_without_items)} requisicion(es) sin partidas.",
                "Agregar partidas antes de imprimir/generar PDF.",
                "requisition",
                req_without_items[0]["id"],
            )

        missing_catalog = [
            row for row in equipment_rows if not (row["description"] or "").strip() or not (row["family"] or "").strip()
        ]
        if missing_catalog:
            add_alert(
                "BAJA",
                "Catalogo",
                f"{len(missing_catalog)} equipo(s) sin descripcion o familia.",
                "Completar catalogo para mejores filtros y reportes.",
                "equipment",
                missing_catalog[0]["id"],
            )
        if not alerts:
            add_alert("OK", "Sistema", "Sin alertas criticas para el periodo.", "Continuar captura normal.")
        order = {"ALTA": 0, "MEDIA": 1, "BAJA": 2, "OK": 3}
        return sorted(alerts, key=lambda item: (order.get(item[0], 9), item[1], item[2]))

    def system_inconsistency_details(self, start: str, end: str) -> list[dict]:
        start_date = datetime.strptime(parse_date(start) or today_iso(), "%Y-%m-%d").date()
        end_date = datetime.strptime(parse_date(end) or today_iso(), "%Y-%m-%d").date()
        if end_date < start_date:
            start_date, end_date = end_date, start_date
        start, end = start_date.isoformat(), end_date.isoformat()
        details: list[dict] = []

        def add_item(
            level: str,
            module: str,
            record: str,
            detail: str,
            action: str,
            target_type: str = "",
            target_id: str | int = "",
        ) -> None:
            details.append(
                {
                    "level": level,
                    "module": module,
                    "record": record,
                    "detail": detail,
                    "action": action,
                    "target_type": target_type,
                    "target_id": str(target_id or ""),
                }
            )

        data = self.dashboard(start, end)
        target_availability = parse_float(self.setting("META_DISPONIBILIDAD", "85"), 85) or 85
        target_utilization = parse_float(self.setting("META_UTILIZACION", "75"), 75) or 75
        target_pm_compliance = parse_float(self.setting("META_CUMPLIMIENTO_PM", "90"), 90) or 90
        target_schedule_compliance = parse_float(self.setting("META_CUMPLIMIENTO_PLAN", "90"), 90) or 90
        if data["availability"] < target_availability:
            add_item(
                "ALTA",
                "KPI",
                f"{start} a {end}",
                f"Disponibilidad {data['availability']:.1f}% por debajo de meta {target_availability:.1f}%.",
                "Revisar MP, MC y fallas del periodo.",
                "dashboard",
            )
        if data["utilization"] < target_utilization:
            add_item(
                "MEDIA",
                "KPI",
                f"{start} a {end}",
                f"Utilizacion {data['utilization']:.1f}% por debajo de meta {target_utilization:.1f}%.",
                "Validar horas trabajadas y standby.",
                "dashboard",
            )
        if data["pm_compliance"] < target_pm_compliance:
            add_item(
                "MEDIA",
                "Preventivos",
                f"{start} a {end}",
                f"Cumplimiento PM {data['pm_compliance']:.1f}% por debajo de meta {target_pm_compliance:.1f}%.",
                "Cerrar preventivos programados a tiempo.",
                "weekly_plan",
            )
        if data["schedule_compliance"] < target_schedule_compliance:
            add_item(
                "MEDIA",
                "Plan semanal",
                f"{start} a {end}",
                f"Cumplimiento del plan {data['schedule_compliance']:.1f}% por debajo de meta {target_schedule_compliance:.1f}%.",
                "Revisar OT preventivas abiertas y servicios pendientes.",
                "weekly_plan",
            )

        bad_meter_rows = self.conn.execute(
            """
            SELECT c.id, c.work_date, e.code, COALESCE(comp.name, '') AS component, c.hi, c.hf
            FROM capture c
            JOIN equipment e ON e.id=c.equipment_id
            LEFT JOIN component comp ON comp.id=c.component_id
            WHERE c.work_date BETWEEN ? AND ?
              AND c.hi IS NOT NULL AND c.hf IS NOT NULL
              AND c.hf < c.hi
            ORDER BY c.work_date DESC, e.code, comp.name
            """,
            (start, end),
        ).fetchall()
        for row in bad_meter_rows:
            add_item(
                "ALTA",
                "Captura",
                f"{row['work_date']} | {row['code']} | {row['component'] or 'SIN COMPONENTE'}",
                f"HF {row['hf']} es menor que HI {row['hi']}.",
                "Corregir horometros para evitar horas negativas.",
                "capture",
                row["id"],
            )

        zero_rows = self.conn.execute(
            """
            SELECT c.id, c.work_date, e.code, COALESCE(comp.name, '') AS component
            FROM capture c
            JOIN equipment e ON e.id=c.equipment_id
            LEFT JOIN component comp ON comp.id=c.component_id
            WHERE c.work_date BETWEEN ? AND ?
              AND COALESCE(c.worked_hours, 0)=0
              AND COALESCE(c.mp_hours, 0)=0
              AND COALESCE(c.mc_hours, 0)=0
              AND COALESCE(c.standby_hours, 0)=0
            ORDER BY c.work_date DESC, e.code, comp.name
            """,
            (start, end),
        ).fetchall()
        for row in zero_rows:
            add_item(
                "MEDIA",
                "Captura",
                f"{row['work_date']} | {row['code']} | {row['component'] or 'SIN COMPONENTE'}",
                "Captura en cero sin horas trabajadas, MP, MC ni stand by.",
                "Confirmar si falta capturar horas o si debe eliminarse.",
                "capture",
                row["id"],
            )

        duplicate_rows = self.conn.execute(
            """
            SELECT MIN(c.id) AS id, c.work_date, COALESCE(c.shift, 'General') AS shift,
                   e.code, COALESCE(comp.name, '') AS component, COUNT(*) AS total
            FROM capture c
            JOIN equipment e ON e.id=c.equipment_id
            LEFT JOIN component comp ON comp.id=c.component_id
            WHERE c.work_date BETWEEN ? AND ?
            GROUP BY c.work_date, COALESCE(c.shift, 'General'), c.equipment_id, COALESCE(c.component_id, 0)
            HAVING COUNT(*) > 1
            ORDER BY c.work_date DESC, e.code, comp.name
            """,
            (start, end),
        ).fetchall()
        for row in duplicate_rows:
            add_item(
                "MEDIA",
                "Captura",
                f"{row['work_date']} | {row['shift']} | {row['code']} | {row['component'] or 'SIN COMPONENTE'}",
                f"{row['total']} captura(s) para el mismo equipo/componente/turno.",
                "Validar duplicados antes de cerrar KPI.",
                "capture",
                row["id"],
            )

        alert_day = date.today()
        if not (start_date <= alert_day <= end_date):
            alert_day = end_date
        equipment_rows = [row for row in self.equipment() if is_real_equipment_code(row["code"])]
        captured_ids = {
            row["equipment_id"]
            for row in self.conn.execute(
                "SELECT DISTINCT equipment_id FROM capture WHERE work_date=?",
                (alert_day.isoformat(),),
            ).fetchall()
        }
        for row in equipment_rows:
            if row["id"] in captured_ids:
                continue
            add_item(
                "ALTA" if not captured_ids else "MEDIA",
                "Captura diaria",
                f"{alert_day.isoformat()} | {row['code']}",
                "Equipo sin captura diaria en la fecha revisada.",
                "Completar captura diaria para no afectar KPI.",
                "capture_missing",
                f"{alert_day.isoformat()}|{row['id']}",
            )

        for row in self.service_rows():
            if row.status not in {"VENCIDO", "URGENTE"}:
                continue
            add_item(
                "ALTA" if row.status == "VENCIDO" else "MEDIA",
                "Preventivos",
                f"{row.equipment_code} | {row.component}",
                f"Servicio {row.status.lower()} con {row.hours_remaining:.1f} hrs restantes.",
                "Programar servicio preventivo y revisar refacciones.",
                "service",
                row.component_id,
            )

        for row in self.requisition_rows(status="Abiertas"):
            add_item(
                "MEDIA",
                "Requisiciones",
                f"{row['folio']} | {row['equipment']}",
                f"Requisicion en estatus {row['status']}.",
                "Dar seguimiento a autorizacion, surtido o cierre.",
                "requisition",
                row["id"],
            )
            if int(row["items"] or 0) == 0:
                add_item(
                    "ALTA",
                    "Requisiciones",
                    f"{row['folio']} | {row['equipment']}",
                    "Requisicion sin partidas.",
                    "Agregar partidas antes de imprimir o generar PDF.",
                    "requisition",
                    row["id"],
                )

        for row in equipment_rows:
            missing = []
            if not (row["description"] or "").strip():
                missing.append("descripcion")
            if not (row["family"] or "").strip():
                missing.append("familia")
            if missing:
                add_item(
                    "BAJA",
                    "Catalogo",
                    row["code"],
                    f"Equipo sin {', '.join(missing)}.",
                    "Completar catalogo para filtros, reportes y programacion.",
                    "equipment",
                    row["id"],
                )

        invalid_components = self.conn.execute(
            """
            SELECT c.id, e.code, c.name, c.service_interval, c.daily_average
            FROM component c
            JOIN equipment e ON e.id=c.equipment_id
            WHERE e.active=1 AND c.active=1
              AND (COALESCE(c.service_interval, 0) <= 0 OR COALESCE(c.daily_average, 0) <= 0)
            ORDER BY e.code, c.name
            """
        ).fetchall()
        for row in invalid_components:
            add_item(
                "ALTA",
                "Catalogo",
                f"{row['code']} | {row['name']}",
                f"Intervalo PM {row['service_interval']} o promedio diario {row['daily_average']} invalido.",
                "Corregir componente en catalogo.",
                "service",
                row["id"],
            )

        if not details:
            add_item("OK", "Sistema", f"{start} a {end}", "Sin inconsistencias criticas para el periodo.", "Continuar captura normal.")
        order = {"ALTA": 0, "MEDIA": 1, "BAJA": 2, "OK": 3}
        return sorted(details, key=lambda item: (order.get(item["level"], 9), item["module"], item["record"]))

    def kpi_report(self, group: str, start: str, end: str) -> dict:
        start_date = datetime.strptime(start, "%Y-%m-%d").date()
        end_date = datetime.strptime(end, "%Y-%m-%d").date()
        days = max((end_date - start_date).days + 1, 1)
        shift_hours = parse_float(self.setting("HORAS_TURNO", "9"), 9) or 9
        turns_per_day = parse_float(self.setting("TURNOS_DIA", "2"), 2) or 2
        daily_hours = shift_hours * turns_per_day
        reliability_hours = parse_float(self.setting("HORAS_TURNO", "12"), 12) or 12
        group_key = group.lower()
        equipment_rows = self.conn.execute(
            """
            SELECT id, code, description, family, status
            FROM equipment
            WHERE active=1
            ORDER BY code
            """
        ).fetchall()
        captures = self.conn.execute(
            """
            SELECT c.equipment_id,
                   COALESCE(SUM(c.worked_hours), 0) AS worked,
                   COALESCE(SUM(c.mp_hours), 0) AS mp,
                   COALESCE(SUM(
                       COALESCE(c.mc_hours, 0) +
                       CASE
                           WHEN UPPER(COALESCE(c.status, '')) LIKE '%NO DISPONIBLE%'
                             OR UPPER(COALESCE(c.status, '')) LIKE '%FUERA%'
                           THEN MAX(
                               (CASE WHEN UPPER(COALESCE(c.shift, ''))='GENERAL' THEN ? ELSE ? END)
                               - COALESCE(c.mp_hours, 0)
                               - COALESCE(c.mc_hours, 0),
                               0
                           )
                           ELSE 0
                       END
                   ), 0) AS mc,
                   COALESCE(SUM(c.stops), 0) AS stops,
                   COALESCE((
                       SELECT c2.status
                       FROM capture c2
                       WHERE c2.equipment_id=c.equipment_id
                         AND c2.work_date BETWEEN ? AND ?
                         AND COALESCE(c2.status, '') <> ''
                       ORDER BY c2.work_date DESC, c2.id DESC
                       LIMIT 1
                   ), '') AS capture_status
            FROM capture c
            WHERE c.work_date BETWEEN ? AND ?
            GROUP BY c.equipment_id
            """,
            (daily_hours, shift_hours, start, end, start, end),
        ).fetchall()
        capture_by_equipment = {row["equipment_id"]: row for row in captures}
        grouped: dict[str, dict] = {}
        for equipment in equipment_rows:
            if not self._equipment_in_kpi_group(equipment, group_key):
                continue
            code = canonical_equipment_code(equipment["code"])
            item = grouped.setdefault(
                code,
                {
                    "code": code,
                    "description": "",
                    "worked": 0.0,
                    "mp": 0.0,
                    "mc": 0.0,
                    "stops": 0,
                    "status": equipment["status"] or "Disponible",
                    "has_capture_status": False,
                },
            )
            description = equipment_description_for(equipment["code"], equipment["description"])
            if description and (not item["description"] or equipment["code"].upper() == code):
                item["description"] = description
            capture = capture_by_equipment.get(equipment["id"])
            if capture:
                item["worked"] += capture["worked"]
                item["mp"] += capture["mp"]
                item["mc"] += capture["mc"]
                item["stops"] += int(capture["stops"])
                if capture["capture_status"]:
                    item["status"] = capture["capture_status"]
                    item["has_capture_status"] = True
            elif not item["has_capture_status"] and equipment["status"]:
                item["status"] = equipment["status"]

        rows: list[KpiEquipmentRow] = []
        for item in sorted(grouped.values(), key=lambda value: value["code"]):
            worked = item["worked"]
            mp = item["mp"]
            mc = item["mc"]
            stops = item["stops"]
            period = days * daily_hours
            metrics = calculate_kpi_metrics(period, worked, mp, mc, stops, reliability_hours)
            rows.append(
                KpiEquipmentRow(
                    item["code"],
                    item["description"],
                    period,
                    mp,
                    mc,
                    worked,
                    stops,
                    metrics["availability"],
                    metrics["utilization"],
                    metrics["tmef"],
                    metrics["tmpr"],
                    metrics["reliability"],
                    item["status"] or "Disponible",
                )
            )
        total_period = sum(row.period_hours for row in rows)
        total_worked = sum(row.worked_hours for row in rows)
        total_mp = sum(row.mp_hours for row in rows)
        total_mc = sum(row.mc_hours for row in rows)
        total_stops = sum(row.stops for row in rows)
        total_metrics = calculate_kpi_metrics(total_period, total_worked, total_mp, total_mc, total_stops, reliability_hours)
        return {
            "group": group,
            "start": start,
            "end": end,
            "start_day": start_date.day,
            "end_day": end_date.day,
            "days": days,
            "daily_hours": daily_hours,
            "reliability_hours": reliability_hours,
            "rows": rows,
            "totals": {
                "period": total_period,
                "worked": total_worked,
                "mp": total_mp,
                "mc": total_mc,
                "stops": total_stops,
                "availability": total_metrics["availability"],
                "utilization": total_metrics["utilization"],
                "tmef": total_metrics["tmef"],
                "tmpr": total_metrics["tmpr"],
                "reliability": total_metrics["reliability"],
            },
        }

    def oil_report(self, start: str, end: str) -> dict:
        start_date = datetime.strptime(start, "%Y-%m-%d").date()
        end_date = datetime.strptime(end, "%Y-%m-%d").date()
        days = max((end_date - start_date).days + 1, 1)
        daily_hours = (parse_float(self.setting("HORAS_TURNO", "9"), 9) or 9) * (
            parse_float(self.setting("TURNOS_DIA", "2"), 2) or 2
        )
        equipment_rows = self.conn.execute(
            """
            SELECT id, code, description, family, status
            FROM equipment
            WHERE active=1
            ORDER BY code
            """
        ).fetchall()
        oil_select = ",\n                   ".join(
            f"COALESCE(SUM({column}), 0) AS {column}" for _label, column in OIL_REPORT_COLUMNS
        )
        captures = self.conn.execute(
            f"""
            SELECT equipment_id,
                   COALESCE(SUM(worked_hours), 0) AS worked,
                   {oil_select}
            FROM capture
            WHERE work_date BETWEEN ? AND ?
            GROUP BY equipment_id
            """,
            (start, end),
        ).fetchall()
        capture_by_equipment = {row["equipment_id"]: row for row in captures}
        preferred_order = {
            "JL-019": 10,
            "JL-015": 11,
            "JL-024": 12,
            "JL-025": 13,
            "JA-007": 14,
            "JA-004": 15,
            "ST-018": 30,
            "ST-31": 31,
            "ST-36": 32,
            "ST-039": 33,
            "CBP-001": 50,
            "MG-105": 51,
            "MG-044": 52,
            "RET-009": 70,
            "RET-010": 71,
        }

        def valid_equipment_code(code: str) -> bool:
            text = (code or "").strip().upper()
            if not text:
                return False
            if text in {"HORAS DE OPERACION DIARIAS", "HORAS DE OPERACIÓN DIARIAS", "MAQUINA Y/O EQUIPO"}:
                return False
            if " " in text and "-" not in text:
                return False
            return True

        def oil_group(equipment: sqlite3.Row) -> str:
            text = f"{equipment['code']} {equipment['description']} {equipment['family']}".upper()
            code = canonical_equipment_code(equipment["code"])
            if self._equipment_in_kpi_group(equipment, "barrenacion"):
                return "BARRENACION"
            if self._equipment_in_kpi_group(equipment, "rezagado"):
                return "REZAGADO"
            if code.startswith(("RET", "MG", "CBP")) or "RETRO" in text or "CAMION" in text or "UTILITARIO" in text:
                return "UTILITARIO"
            return "UTILITARIO"

        grouped: dict[str, dict] = {}
        for equipment in equipment_rows:
            if not valid_equipment_code(equipment["code"]):
                continue
            code = canonical_equipment_code(equipment["code"])
            group_name = oil_group(equipment)
            item = grouped.setdefault(
                code,
                {
                    "code": code,
                    "description": "",
                    "group": group_name,
                    "period": days * daily_hours,
                    "worked": 0.0,
                    **{column: 0.0 for _label, column in OIL_REPORT_COLUMNS},
                },
            )
            description = equipment_description_for(equipment["code"], equipment["description"])
            if description and (not item["description"] or equipment["code"].upper() == code):
                item["description"] = description
            capture = capture_by_equipment.get(equipment["id"])
            if capture:
                item["worked"] += capture["worked"]
                for _label, column in OIL_REPORT_COLUMNS:
                    item[column] += capture[column]

        def sort_key(item: dict) -> tuple[int, str]:
            return preferred_order.get(item["code"], 999), item["code"]

        rows = [
            OilEquipmentRow(
                item["code"],
                item["description"],
                item["group"],
                item["period"],
                item["worked"],
                item["oil_motor_15w40"],
                item["oil_hco_iso68"],
                item["oil_trans_sae30"],
                item["oil_sae50"],
                item["oil_85w140"],
            )
            for item in sorted(grouped.values(), key=sort_key)
        ]
        groups: dict[str, list[OilEquipmentRow]] = {name: [] for name in OIL_REPORT_GROUPS}
        for row in rows:
            groups.setdefault(row.group, []).append(row)

        def empty_totals() -> dict[str, float]:
            return {
                "period": 0.0,
                "worked": 0.0,
                **{column: 0.0 for _label, column in OIL_REPORT_COLUMNS},
            }

        group_totals = {name: empty_totals() for name in OIL_REPORT_GROUPS}
        totals = empty_totals()
        for group_name, group_rows in groups.items():
            subtotal = group_totals.setdefault(group_name, empty_totals())
            for row in group_rows:
                subtotal["period"] += row.period_hours
                subtotal["worked"] += row.worked_hours
                totals["period"] += row.period_hours
                totals["worked"] += row.worked_hours
                for _label, column in OIL_REPORT_COLUMNS:
                    value = getattr(row, column)
                    subtotal[column] += value
                    totals[column] += value
        return {
            "start": start,
            "end": end,
            "start_day": start_date.day,
            "end_day": end_date.day,
            "days": days,
            "daily_hours": daily_hours,
            "rows": rows,
            "groups": groups,
            "group_totals": group_totals,
            "totals": totals,
        }

    def _equipment_in_kpi_group(self, equipment: sqlite3.Row, group_key: str) -> bool:
        text = f"{equipment['code']} {equipment['description']} {equipment['family']}".upper()
        if not is_real_equipment_code(equipment["code"]):
            return False
        if "todos" in group_key:
            return True
        if "barrenacion" in group_key:
            return (
                equipment["code"].upper().startswith(("JL", "JA"))
                or "JUMBO" in text
                or "BARREN" in text
                or "ANCLADOR" in text
            )
        if "rezagado" in group_key:
            return (
                equipment["code"].upper().startswith("ST")
                or "SCOOP" in text
                or "CATERPILLAR" in text
                or "EPROC" in text
                or "R1300" in text
                or "R1600" in text
                or "REZAG" in text
            )
        return True

    def service_rows(
        self,
        meter_type: str | list[str] | tuple[str, ...] | set[str] | None = None,
        families: str | list[str] | tuple[str, ...] | set[str] | None = None,
        equipment_id: int | None = None,
    ) -> list[ServiceRow]:
        rows = self.conn.execute(
            """
            SELECT e.id AS equipment_id, c.id AS component_id, e.code, e.description, e.family,
                   c.name, c.meter_type, c.current_meter,
                   c.last_service_meter, c.service_interval, c.daily_average,
                   COALESCE((
                       SELECT ps.completed_date
                       FROM preventive_service ps
                       WHERE ps.component_id=c.id
                         AND COALESCE(ps.completed_date, '') <> ''
                       ORDER BY ps.completed_date DESC, ps.id DESC
                       LIMIT 1
                   ), '') AS last_service_date
            FROM component c
            JOIN equipment e ON e.id=c.equipment_id
            WHERE e.active=1 AND c.active=1
            ORDER BY (c.last_service_meter + c.service_interval - c.current_meter), e.code
            """
        ).fetchall()
        family_filters = meter_type_filter_values(families)
        result = []
        for row in rows:
            if equipment_id and int(row["equipment_id"]) != equipment_id:
                continue
            if family_filters:
                family_value = service_family_label(row["code"], row["description"], row["family"])
                if normalize_meter_type(family_value) not in family_filters:
                    continue
            meter_type_value = meter_type_label(row["meter_type"], row["name"])
            if not meter_type_matches(meter_type_value, meter_type):
                continue
            interval = row["service_interval"] or 250
            next_meter = row["last_service_meter"] + interval
            remaining = next_meter - row["current_meter"]
            avg = row["daily_average"] or 8
            due = (date.today() + timedelta(days=remaining / avg)).isoformat() if avg else None
            if remaining <= 0:
                status = "VENCIDO"
            elif remaining <= 25:
                status = "URGENTE"
            elif remaining <= 75:
                status = "PROXIMO"
            else:
                status = "PROGRAMADO"
            result.append(
                ServiceRow(
                    row["equipment_id"],
                    row["component_id"],
                    row["code"],
                    row["name"],
                    meter_type_value,
                    row["current_meter"],
                    row["last_service_meter"],
                    interval,
                    next_meter,
                    remaining,
                    due,
                    status,
                    row["description"],
                    row["family"],
                    avg,
                    row["last_service_date"],
                )
            )
        return result

    def capture_rows(self, start: str, end: str):
        return self.conn.execute(
            """
            SELECT c.id, c.work_date, COALESCE(c.shift, 'General') AS shift,
                   e.code, e.description, COALESCE(comp.name, '') AS component,
                   c.hi, c.hf, c.worked_hours, c.mp_hours, c.mc_hours, c.standby_hours,
                   c.stops, c.oil_liters,
                   c.oil_motor_15w40, c.oil_hco_iso68, c.oil_trans_sae30, c.oil_sae50,
                   c.oil_85w140, c.almo_liters, c.coolant_liters,
                   c.fault, c.wear, c.status, c.observations,
                   (SELECT COUNT(*) FROM capture_evidence ev WHERE ev.capture_id=c.id) AS evidence_count
            FROM capture c
            JOIN equipment e ON e.id=c.equipment_id
            LEFT JOIN component comp ON comp.id=c.component_id
            WHERE c.work_date BETWEEN ? AND ?
            ORDER BY c.work_date DESC,
                     CASE COALESCE(c.shift, '')
                        WHEN 'Turno 1' THEN 1
                        WHEN 'Turno 2' THEN 2
                        WHEN 'General' THEN 0
                        ELSE 0
                     END,
                     e.code
            """,
            (start, end),
        ).fetchall()

    def equipment_log(self, equipment_id: int | None, start: str, end: str):
        params: list = [start, end]
        where = "c.work_date BETWEEN ? AND ?"
        if equipment_id:
            where += " AND c.equipment_id=?"
            params.append(equipment_id)
        return self.conn.execute(
            f"""
            SELECT c.id, c.work_date, COALESCE(c.shift, 'General') AS shift, c.captured_at, e.code, e.description, e.family,
                   COALESCE(comp.name, '') AS component, c.hi, c.hf, c.worked_hours,
                   c.mp_hours, c.mc_hours, c.standby_hours, c.stops, c.oil_liters,
                   c.oil_motor_15w40, c.oil_hco_iso68, c.oil_trans_sae30, c.oil_sae50,
                   c.oil_85w140, c.almo_liters, c.coolant_liters,
                   c.fault, c.wear, c.status, c.observations,
                   (SELECT COUNT(*) FROM capture_evidence ev WHERE ev.capture_id=c.id) AS evidence_count
            FROM capture c
            JOIN equipment e ON e.id=c.equipment_id
            LEFT JOIN component comp ON comp.id=c.component_id
            WHERE {where}
            ORDER BY c.work_date DESC,
                     CASE COALESCE(c.shift, '')
                        WHEN 'Turno 1' THEN 1
                        WHEN 'Turno 2' THEN 2
                        WHEN 'General' THEN 0
                        ELSE 0
                     END,
                     c.captured_at DESC, e.code, component
            """,
            params,
        ).fetchall()

    def equipment_history(self, equipment_id: int, start: str, end: str) -> dict:
        equipment = self.equipment_by_id(equipment_id)
        if not equipment:
            return {}
        code = canonical_equipment_code(equipment["code"])
        captures = self.equipment_log(equipment_id, start, end)
        services = self.service_rows(equipment_id=equipment_id)
        orders = self.conn.execute(
            """
            SELECT wo.*, COALESCE(e.code, wo.equipment_number) AS equipment_code,
                   COALESCE(e.description, wo.equipment_model) AS equipment_description
            FROM work_order wo
            LEFT JOIN equipment e ON e.id=wo.equipment_id
            WHERE wo.work_date BETWEEN ? AND ?
              AND (wo.equipment_id=? OR UPPER(wo.equipment_number)=?)
            ORDER BY wo.work_date DESC, wo.id DESC
            """,
            (start, end, equipment_id, code),
        ).fetchall()
        requisitions = self.conn.execute(
            """
            SELECT r.*,
                   COALESCE(SUM(CASE WHEN ri.active=1 THEN 1 ELSE 0 END), 0) AS items
            FROM requisition r
            LEFT JOIN requisition_item ri ON ri.requisition_id=r.id
            WHERE r.request_date BETWEEN ? AND ?
              AND UPPER(r.equipment)=?
            GROUP BY r.id
            ORDER BY r.request_date DESC, r.id DESC
            """,
            (start, end, code),
        ).fetchall()
        totals = {
            "captures": len(captures),
            "worked": sum(row["worked_hours"] or 0 for row in captures),
            "mp": sum(row["mp_hours"] or 0 for row in captures),
            "mc": sum(row["mc_hours"] or 0 for row in captures),
            "standby": sum(row["standby_hours"] or 0 for row in captures),
            "stops": sum(row["stops"] or 0 for row in captures),
            "oil": sum(row["oil_liters"] or 0 for row in captures),
            "open_orders": sum(1 for row in orders if normalize_meter_type(row["status"]) not in {"TERMINADA", "CANCELADA"}),
            "open_requisitions": sum(1 for row in requisitions if normalize_meter_type(row["status"]) not in {"SURTIDA", "CANCELADA"}),
        }
        return {
            "equipment": equipment,
            "start": start,
            "end": end,
            "captures": captures,
            "services": services,
            "orders": orders,
            "requisitions": requisitions,
            "totals": totals,
        }

    def weekly_plan(self, start: str, end: str) -> dict:
        start_date = datetime.strptime(parse_date(start) or today_iso(), "%Y-%m-%d").date()
        end_date = datetime.strptime(parse_date(end) or today_iso(), "%Y-%m-%d").date()
        if end_date < start_date:
            start_date, end_date = end_date, start_date
        start, end = start_date.isoformat(), end_date.isoformat()
        services: list[tuple[ServiceRow, date]] = []
        severity_order = {"VENCIDO": 0, "URGENTE": 1, "PROXIMO": 2, "PROGRAMADO": 3}
        for row in self.service_rows():
            projected = parse_date(row.projected_date)
            projected_day = datetime.strptime(projected, "%Y-%m-%d").date() if projected else start_date
            in_period = start_date <= projected_day <= end_date
            if row.status in ("VENCIDO", "URGENTE") or in_period:
                services.append((row, projected_day))
        services.sort(key=lambda item: (severity_order.get(item[0].status, 9), item[1], item[0].equipment_code, item[0].component))

        parts: list[dict] = []
        seen_parts: set[tuple] = set()
        for row, projected_day in services:
            interval_value = float(row.service_interval or 0)
            interval_label = f"{int(interval_value)}H" if interval_value.is_integer() else f"{interval_value:g}H"
            filter_rows = self.filter_parts(row.equipment_id, interval_label)
            if not filter_rows:
                filter_rows = self.filter_parts(row.equipment_id)
            for item in filter_rows:
                key = (row.equipment_code, interval_label, item["part_number"], item["donaldson_part"], item["description"])
                if key in seen_parts:
                    continue
                seen_parts.add(key)
                parts.append(
                    {
                        "equipment_code": row.equipment_code,
                        "equipment_description": item["equipment_description"],
                        "service_interval": interval_label,
                        "projected_date": projected_day.isoformat(),
                        "status": row.status,
                        "item_type": item["item_type"],
                        "part_number": item["part_number"],
                        "donaldson_part": item["donaldson_part"],
                        "donaldson_url": item["donaldson_url"],
                        "description": item["description"],
                        "quantity": item["quantity"],
                        "unit": item["unit"],
                        "notes": item["notes"],
                    }
                )
        open_orders = self.conn.execute(
            """
            SELECT COUNT(*) AS total
            FROM work_order
            WHERE work_date BETWEEN ? AND ?
              AND UPPER(status) NOT IN ('TERMINADA', 'CANCELADA')
            """,
            (start, end),
        ).fetchone()["total"]
        open_requisitions = self.conn.execute(
            """
            SELECT COUNT(*) AS total
            FROM requisition
            WHERE request_date BETWEEN ? AND ?
              AND UPPER(status) NOT IN ('SURTIDA', 'CANCELADA')
            """,
            (start, end),
        ).fetchone()["total"]
        compliance = self.maintenance_compliance(start, end)
        return {
            "start": start,
            "end": end,
            "unit": self.setting("UNIDAD", "Providencia"),
            "services": services,
            "parts": parts,
            "totals": {
                "services": len(services),
                "vencidos": sum(1 for row, _day in services if row.status == "VENCIDO"),
                "urgentes": sum(1 for row, _day in services if row.status == "URGENTE"),
                "proximos": sum(1 for row, _day in services if row.status == "PROXIMO"),
                "parts": len(parts),
                "open_orders": open_orders,
                "open_requisitions": open_requisitions,
                "pm_compliance": compliance["pm_compliance"],
                "schedule_compliance": compliance["schedule_compliance"],
                "planned_pm": compliance["planned_pm"],
                "completed_pm": compliance["completed_pm"],
            },
        }

    def create_requisition_from_weekly_plan(self, start: str, end: str) -> dict:
        plan = self.weekly_plan(start, end)
        parts = plan["parts"]
        if not parts:
            return {"id": None, "folio": "", "items": 0, "parts": 0}

        grouped: dict[tuple[str, str, str], dict] = {}
        for item in parts:
            item_part_number = (item["part_number"] or item.get("donaldson_part") or "").strip().upper()
            item_description = (item["description"] or "").strip().upper()
            if item.get("donaldson_part") and item.get("donaldson_part") != item.get("part_number"):
                item_description = f"{item_description} | DONALDSON {item['donaldson_part']}".strip()
            key = (
                item_part_number,
                item_description,
                (item["unit"] or "PZA").strip().upper(),
            )
            bucket = grouped.setdefault(
                key,
                {
                    "quantity": 0.0,
                    "unit": key[2],
                    "part_number": key[0],
                    "description": key[1],
                    "sources": set(),
                },
            )
            bucket["quantity"] += parse_float(item["quantity"], 0) or 0
            bucket["sources"].add(f"{item['equipment_code']} {item['service_interval']}")

        has_urgent = any(item["status"] in ("VENCIDO", "URGENTE") for item in parts)
        equipment_codes = sorted({item["equipment_code"] for item in parts if item["equipment_code"]})
        unit_name = self.setting("UNIDAD", "Providencia").strip() or "Providencia"
        requisition_data = {
            "folio": self.next_requisition_folio(),
            "request_date": today_iso(),
            "authorization_date": today_iso(),
            "equipment": "PARA STOCK",
            "cost_center": "",
            "request_area": "MTTO",
            "location": unit_name.upper(),
            "requesting_unit": "TALLER CENTRAL",
            "operating_unit": unit_name.upper(),
            "priority": "URGENTE" if has_urgent else "ORDINARIA",
            "recommendation": "ORIGINAL",
            "status": "Abierta",
            "notes": (
                f"Generada desde plan semanal {plan['start']} a {plan['end']}. "
                f"Equipos: {', '.join(equipment_codes[:12])}"
            ),
        }
        requisition_id = self.save_requisition(requisition_data)
        for item in grouped.values():
            sources = ", ".join(sorted(item["sources"])[:6])
            description = item["description"]
            if sources:
                description = f"{description} ({sources})"
            self.save_requisition_item(
                requisition_id,
                {
                    "quantity": item["quantity"] or 1,
                    "unit": item["unit"] or "PZA",
                    "part_number": item["part_number"],
                    "description": description,
                },
            )
        row = self.requisition_by_id(requisition_id)
        return {"id": requisition_id, "folio": row["folio"] if row else "", "items": len(grouped), "parts": len(parts)}

    def open_requisition_for_work_order(self, work_order_id: int, order_number: str, include_closed: bool = False):
        marker = f"OT {order_number}".strip()
        status_clause = "" if include_closed else "AND UPPER(r.status) NOT IN ('SURTIDA', 'CANCELADA')"
        return self.conn.execute(
            f"""
            SELECT r.*,
                   COALESCE(wo.order_number, '') AS work_order_number,
                   COALESCE(SUM(CASE WHEN ri.active=1 THEN 1 ELSE 0 END), 0) AS items
            FROM requisition r
            LEFT JOIN work_order wo ON wo.id=r.work_order_id
            LEFT JOIN requisition_item ri ON ri.requisition_id=r.id
            WHERE (r.work_order_id=? OR r.notes LIKE ?)
              {status_clause}
            GROUP BY r.id
            ORDER BY r.id DESC
            LIMIT 1
            """,
            (work_order_id, f"%{marker}%"),
        ).fetchone()

    def link_requisition_to_work_order(self, requisition_id: int, work_order_id: int) -> None:
        self.conn.execute(
            "UPDATE requisition SET work_order_id=? WHERE id=?",
            (work_order_id, requisition_id),
        )
        self.conn.commit()

    def create_requisition_from_work_order(self, work_order_id: int) -> dict:
        row = self.work_order_by_id(work_order_id)
        if not row:
            raise ValueError("No se encontro la orden de trabajo.")
        order_number = row["order_number"]
        existing = self.open_requisition_for_work_order(work_order_id, order_number)
        if existing:
            if not existing["work_order_id"]:
                self.link_requisition_to_work_order(existing["id"], work_order_id)
            return {
                "id": existing["id"],
                "folio": existing["folio"],
                "items": int(existing["items"] or 0),
                "parts": 0,
                "existing": True,
                "interval": "",
                "exact": True,
            }
        equipment_id = row["equipment_id"] if "equipment_id" in row.keys() else None
        if not equipment_id:
            return {"id": None, "folio": "", "items": 0, "parts": 0, "existing": False, "reason": "no_equipment"}

        component = self.component_for_work_order(row)
        interval_label = service_interval_from_work_order(row, component)
        filter_rows = self.filter_parts(int(equipment_id), interval_label) if interval_label else []
        exact_match = bool(filter_rows)
        if not filter_rows:
            filter_rows = self.filter_parts(int(equipment_id))
        if not filter_rows:
            return {
                "id": None,
                "folio": "",
                "items": 0,
                "parts": 0,
                "existing": False,
                "reason": "no_parts",
                "interval": interval_label,
                "exact": exact_match,
            }

        grouped: dict[tuple[str, str, str], dict] = {}
        for item in filter_rows:
            item_part_number = (item["part_number"] or item["donaldson_part"] or "").strip().upper()
            item_description = (item["description"] or "").strip().upper()
            if item["donaldson_part"] and item["donaldson_part"] != item["part_number"]:
                item_description = f"{item_description} | DONALDSON {item['donaldson_part']}".strip()
            key = (
                item_part_number,
                item_description,
                (item["unit"] or "PZA").strip().upper(),
            )
            bucket = grouped.setdefault(
                key,
                {
                    "quantity": 0.0,
                    "unit": key[2],
                    "part_number": key[0],
                    "description": key[1],
                },
            )
            bucket["quantity"] += parse_float(item["quantity"], 0) or 0

        unit_name = self.setting("UNIDAD", "Providencia").strip() or "Providencia"
        priority_text = normalize_meter_type(row["priority"] if "priority" in row.keys() else "")
        priority = "URGENTE" if priority_text in {"INMEDIATO", "24 HRS", "36 HRS", "URGENTE"} else "ORDINARIA"
        equipment_code = (row["equipment_number"] or row["equipment_code"] or "").strip().upper()
        service_text = interval_label or row["service_machinery"] or row["service_tractos"] or "Preventivo"
        component_name = component["name"] if component else (row["component_name"] if "component_name" in row.keys() else "")
        requisition_id = self.save_requisition(
            {
                "folio": self.next_requisition_folio(),
                "request_date": today_iso(),
                "authorization_date": today_iso(),
                "equipment": equipment_code or "PARA STOCK",
                "cost_center": "",
                "request_area": "MTTO",
                "location": (row["location"] or unit_name).upper(),
                "requesting_unit": "TALLER CENTRAL",
                "operating_unit": unit_name.upper(),
                "work_order_id": work_order_id,
                "priority": priority,
                "recommendation": "ORIGINAL",
                "status": "Abierta",
                "notes": (
                    f"Generada desde OT {order_number}. "
                    f"Servicio: {service_text}. Equipo: {equipment_code}. "
                    f"Componente: {component_name}. Fecha OT: {row['work_date']}."
                ),
            }
        )
        for item in grouped.values():
            self.save_requisition_item(
                requisition_id,
                {
                    "quantity": item["quantity"] or 1,
                    "unit": item["unit"] or "PZA",
                    "part_number": item["part_number"],
                    "description": item["description"],
                },
            )
        saved = self.requisition_by_id(requisition_id)
        return {
            "id": requisition_id,
            "folio": saved["folio"] if saved else "",
            "items": len(grouped),
            "parts": len(filter_rows),
            "existing": False,
            "interval": interval_label,
            "exact": exact_match,
        }

    def equipment_components_summary(self, equipment_id: int | None):
        params: list = []
        where = "e.active=1"
        if equipment_id:
            where += " AND e.id=?"
            params.append(equipment_id)
        rows = self.conn.execute(
            f"""
            SELECT e.id AS equipment_id, c.id AS component_id, e.code, e.description, e.family, e.status,
                   c.name, c.current_meter, c.last_service_meter,
                   c.service_interval, c.daily_average
            FROM equipment e
            LEFT JOIN component c ON c.equipment_id=e.id AND c.active=1
            WHERE {where}
            ORDER BY e.code, c.name
            """,
            params,
        ).fetchall()
        result = []
        for row in rows:
            if not row["name"]:
                result.append({**dict(row), "next_service_meter": 0, "hours_remaining": 0, "projected_date": ""})
                continue
            interval = row["service_interval"] or 250
            next_meter = row["last_service_meter"] + interval
            while next_meter <= row["current_meter"] and interval > 0:
                next_meter += interval
            remaining = next_meter - row["current_meter"]
            avg = row["daily_average"] or 8
            projected = (date.today() + timedelta(days=max(remaining / avg, 0))).isoformat() if avg else ""
            item = dict(row)
            item["next_service_meter"] = next_meter
            item["hours_remaining"] = remaining
            item["projected_date"] = projected
            result.append(item)
        return result

    def tire_rows(self, status_filter: str = "Todas", equipment_id: int | None = None) -> list[TireRow]:
        params: list = []
        where = "1=1"
        if status_filter and status_filter != "Todas":
            where += " AND t.status=?"
            params.append(status_filter)
        if equipment_id:
            where += " AND t.equipment_id=?"
            params.append(equipment_id)
        rows = self.conn.execute(
            f"""
            SELECT t.*, COALESCE(e.code, '') AS equipment_code
            FROM tire t
            LEFT JOIN equipment e ON e.id=t.equipment_id
            WHERE {where}
            ORDER BY
                CASE t.status
                    WHEN 'Montada' THEN 1
                    WHEN 'Reparacion' THEN 2
                    WHEN 'Almacen' THEN 3
                    ELSE 4
                END,
                e.code,
                t.position,
                t.tire_code
            """,
            params,
        ).fetchall()
        result = []
        for row in rows:
            hours_used = max((row["current_meter"] or 0) - (row["install_meter"] or 0), 0)
            target = row["target_life_hours"] or 1
            life_percent = min(hours_used / target * 100, 999)
            life_remaining = max(target - hours_used, 0)
            tread_remaining = tire_tread_remaining_percent(row["tread_initial"] or 0, row["tread_current"] or 0)
            control_status, recommendation = tire_control_status(
                row["status"],
                life_percent,
                life_remaining,
                row["tread_initial"] or 0,
                row["tread_current"] or 0,
            )
            result.append(
                TireRow(
                    row["id"],
                    row["tire_code"],
                    row["equipment_code"],
                    row["position"],
                    row["brand"],
                    row["model"],
                    row["size"],
                    row["install_date"],
                    row["install_meter"],
                    row["current_meter"],
                    hours_used,
                    row["target_life_hours"],
                    life_percent,
                    row["tread_initial"],
                    row["tread_current"],
                    row["pressure_current"],
                    row["status"],
                    row["notes"],
                    life_remaining,
                    tread_remaining,
                    control_status,
                    recommendation,
                )
            )
        return result

    def tire_events(self, tire_id: int | None = None):
        params: list = []
        where = "1=1"
        if tire_id:
            where += " AND te.tire_id=?"
            params.append(tire_id)
        return self.conn.execute(
            f"""
            SELECT te.*, t.tire_code, COALESCE(e.code, '') AS equipment_code
            FROM tire_event te
            JOIN tire t ON t.id=te.tire_id
            LEFT JOIN equipment e ON e.id=te.equipment_id
            WHERE {where}
            ORDER BY te.event_date DESC, te.created_at DESC
            """,
            params,
        ).fetchall()

    def tire_by_id(self, tire_id: int):
        return self.conn.execute(
            """
            SELECT t.*, COALESCE(e.code, '') AS equipment_code, COALESCE(e.description, '') AS equipment_description
            FROM tire t
            LEFT JOIN equipment e ON e.id=t.equipment_id
            WHERE t.id=?
            """,
            (tire_id,),
        ).fetchone()

    def tire_event_by_id(self, event_id: int):
        return self.conn.execute(
            """
            SELECT te.*, t.tire_code, COALESCE(e.code, '') AS equipment_code, COALESCE(e.description, '') AS equipment_description
            FROM tire_event te
            JOIN tire t ON t.id=te.tire_id
            LEFT JOIN equipment e ON e.id=te.equipment_id
            WHERE te.id=?
            """,
            (event_id,),
        ).fetchone()

    def update_tire(self, tire_id: int, data: dict) -> None:
        tire_code = data["tire_code"].strip().upper()
        if not tire_code:
            raise ValueError("El numero/serie de llanta es obligatorio.")
        equipment_id = int(data["equipment_id"]) if data.get("equipment_id") else None
        self.conn.execute(
            """
            UPDATE tire
            SET tire_code=?, equipment_id=?, position=?, brand=?, model=?, size=?,
                install_date=?, install_meter=?, current_meter=?, target_life_hours=?,
                tread_initial=?, tread_current=?, pressure_current=?, status=?, notes=?
            WHERE id=?
            """,
            (
                tire_code,
                equipment_id,
                data.get("position", "").strip().upper(),
                data.get("brand", "").strip().upper(),
                data.get("model", "").strip().upper(),
                data.get("size", "").strip().upper(),
                data.get("install_date", "") or today_iso(),
                parse_float(data.get("install_meter"), 0) or 0,
                parse_float(data.get("current_meter"), 0) or 0,
                parse_float(data.get("target_life_hours"), 3000) or 3000,
                parse_float(data.get("tread_initial"), 0) or 0,
                parse_float(data.get("tread_current"), 0) or 0,
                parse_float(data.get("pressure_current"), 0) or 0,
                data.get("status", "Montada").strip() or "Montada",
                data.get("notes", "").strip(),
                tire_id,
            ),
        )
        self.conn.commit()

    def update_tire_event(self, event_id: int, data: dict) -> None:
        equipment_id = int(data["equipment_id"]) if data.get("equipment_id") else None
        tire_id = int(data["tire_id"])
        self.conn.execute(
            """
            UPDATE tire_event
            SET tire_id=?, event_date=?, event_type=?, equipment_id=?, position=?,
                meter=?, tread_mm=?, pressure_psi=?, cost=?, notes=?
            WHERE id=?
            """,
            (
                tire_id,
                data.get("event_date", "") or today_iso(),
                data.get("event_type", "Inspeccion").strip() or "Inspeccion",
                equipment_id,
                data.get("position", "").strip().upper(),
                parse_float(data.get("meter"), 0) or 0,
                parse_float(data.get("tread_mm"), 0) or 0,
                parse_float(data.get("pressure_psi"), 0) or 0,
                parse_float(data.get("cost"), 0) or 0,
                data.get("notes", "").strip(),
                event_id,
            ),
        )
        self.conn.commit()

    def delete_tire(self, tire_id: int) -> None:
        self.conn.execute("DELETE FROM tire_event WHERE tire_id=?", (tire_id,))
        self.conn.execute("DELETE FROM tire WHERE id=?", (tire_id,))
        self.conn.commit()

    def delete_tire_event(self, event_id: int) -> None:
        row = self.tire_event_by_id(event_id)
        if not row:
            return
        tire_id = int(row["tire_id"])
        self.conn.execute("DELETE FROM tire_event WHERE id=?", (event_id,))
        latest = self.conn.execute(
            """
            SELECT *
            FROM tire_event
            WHERE tire_id=?
            ORDER BY event_date DESC, created_at DESC, id DESC
            LIMIT 1
            """,
            (tire_id,),
        ).fetchone()
        if latest:
            status = {
                "Montaje": "Montada",
                "Inspeccion": "Montada",
                "Rotacion": "Montada",
                "Reparacion": "Reparacion",
                "Desmontaje": "Almacen",
                "Baja": "Baja",
            }.get(latest["event_type"], "Montada")
            self.conn.execute(
                """
                UPDATE tire
                SET status=?, equipment_id=?, position=?, current_meter=?, tread_current=?, pressure_current=?
                WHERE id=?
                """,
                (
                    status,
                    latest["equipment_id"],
                    latest["position"],
                    latest["meter"],
                    latest["tread_mm"],
                    latest["pressure_psi"],
                    tire_id,
                ),
            )
        self.conn.commit()

    def generated_tire_code(self, equipment_id: int | None, position: str) -> str:
        equipment = self.equipment_by_id(equipment_id) if equipment_id else None
        equipment_code = canonical_equipment_code(equipment["code"]) if equipment else "SIN-EQUIPO"
        base = f"{equipment_code}-{compact_tire_position(position)}"
        candidate = base
        counter = 2
        while self.conn.execute("SELECT 1 FROM tire WHERE tire_code=? LIMIT 1", (candidate,)).fetchone():
            candidate = f"{base}-{counter:02d}"
            counter += 1
        return candidate

    def save_tire(self, data: dict) -> int:
        equipment_id = int(data["equipment_id"]) if data.get("equipment_id") else None
        position = data.get("position", "").strip().upper()
        tire_code = data.get("tire_code", "").strip().upper()
        if is_generic_tire_code(tire_code):
            tire_code = self.generated_tire_code(equipment_id, position)
        if not tire_code:
            raise ValueError("El numero/serie de llanta es obligatorio.")
        install_meter = parse_float(data.get("install_meter"), 0) or 0
        current_meter = parse_float(data.get("current_meter"), install_meter) or install_meter
        self.conn.execute(
            """
            INSERT INTO tire(
                tire_code, equipment_id, position, brand, model, size, install_date,
                install_meter, current_meter, target_life_hours, tread_initial,
                tread_current, pressure_current, status, notes
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(tire_code) DO UPDATE SET
                equipment_id=excluded.equipment_id,
                position=excluded.position,
                brand=excluded.brand,
                model=excluded.model,
                size=excluded.size,
                install_date=excluded.install_date,
                install_meter=excluded.install_meter,
                current_meter=excluded.current_meter,
                target_life_hours=excluded.target_life_hours,
                tread_initial=excluded.tread_initial,
                tread_current=excluded.tread_current,
                pressure_current=excluded.pressure_current,
                status=excluded.status,
                notes=excluded.notes
            """,
            (
                tire_code,
                equipment_id,
                position,
                data.get("brand", "").strip().upper(),
                data.get("model", "").strip().upper(),
                data.get("size", "").strip().upper(),
                data.get("install_date", "") or today_iso(),
                install_meter,
                current_meter,
                parse_float(data.get("target_life_hours"), 3000) or 3000,
                parse_float(data.get("tread_initial"), 0) or 0,
                parse_float(data.get("tread_current"), 0) or 0,
                parse_float(data.get("pressure_current"), 0) or 0,
                data.get("status", "Montada").strip() or "Montada",
                data.get("notes", "").strip(),
            ),
        )
        tire_id = self.conn.execute("SELECT id FROM tire WHERE tire_code=?", (tire_code,)).fetchone()["id"]
        self.conn.commit()
        return tire_id

    def save_tire_event(self, data: dict) -> None:
        tire_id = int(data["tire_id"])
        equipment_id = int(data["equipment_id"]) if data.get("equipment_id") else None
        event_type = data.get("event_type", "Inspeccion").strip() or "Inspeccion"
        status = {
            "Montaje": "Montada",
            "Inspeccion": "Montada",
            "Rotacion": "Montada",
            "Reparacion": "Reparacion",
            "Desmontaje": "Almacen",
            "Baja": "Baja",
        }.get(event_type, "Montada")
        meter = parse_float(data.get("meter"), 0) or 0
        tread = parse_float(data.get("tread_mm"), 0) or 0
        pressure = parse_float(data.get("pressure_psi"), 0) or 0
        position = data.get("position", "").strip().upper()
        self.conn.execute(
            """
            INSERT INTO tire_event(
                tire_id, event_date, event_type, equipment_id, position, meter,
                tread_mm, pressure_psi, cost, notes, created_at
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                tire_id,
                data.get("event_date", "") or today_iso(),
                event_type,
                equipment_id,
                position,
                meter,
                tread,
                pressure,
                parse_float(data.get("cost"), 0) or 0,
                data.get("notes", "").strip(),
                datetime.now().isoformat(timespec="seconds"),
            ),
        )
        updates = ["status=?"]
        values: list = [status]
        if equipment_id:
            updates.append("equipment_id=?")
            values.append(equipment_id)
        if position:
            updates.append("position=?")
            values.append(position)
        if meter:
            updates.append("current_meter=?")
            values.append(meter)
        if tread:
            updates.append("tread_current=?")
            values.append(tread)
        if pressure:
            updates.append("pressure_current=?")
            values.append(pressure)
        values.append(tire_id)
        self.conn.execute(f"UPDATE tire SET {', '.join(updates)} WHERE id=?", values)
        self.conn.commit()

    def _capture_exists_for_import(self, work_date: str, equipment_id: int) -> bool:
        row = self.conn.execute(
            """
            SELECT 1
            FROM capture
            WHERE work_date=? AND equipment_id=?
            LIMIT 1
            """,
            (work_date, equipment_id),
        ).fetchone()
        return row is not None

    def import_excel(self, path: Path, duplicate_mode: str = "replace_imported") -> dict:
        wb = load_workbook(path, read_only=True, data_only=True)
        imported_equipment = 0
        imported_components = 0
        imported_captures = 0
        skipped_captures = 0
        replaced_captures = 0

        if duplicate_mode == "replace_imported":
            result = self.conn.execute(
                """
                DELETE FROM capture
                WHERE observations='Importado de HOROMETROS'
                   OR observations LIKE 'Importado de ACEITES%'
                   OR observations LIKE 'Importado de EXCEL DIARIO%'
                """
            )
            replaced_captures = result.rowcount if result.rowcount and result.rowcount > 0 else 0

        if "CONFIG" in wb.sheetnames:
            ws = wb["CONFIG"]
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] and row[1] is not None:
                    self.set_setting(str(row[0]), str(row[1]))

        if "CALENDARIO SERVICIOS" in wb.sheetnames:
            ws = wb["CALENDARIO SERVICIOS"]
            current_family = ""
            current_equipment_id = None
            for r in range(11, ws.max_row + 1):
                family = ws.cell(r, 1).value
                if family:
                    current_family = str(family)
                desc = ws.cell(r, 3).value
                component = ws.cell(r, 4).value
                code = ws.cell(r, 5).value
                current_meter = parse_float(ws.cell(r, 6).value, 0) or 0
                last_service = parse_float(ws.cell(r, 7).value, 0) or 0
                next_service = parse_float(ws.cell(r, 9).value, 0) or 0
                status = ws.cell(r, 14).value or "DISPONIBLE"
                if code:
                    current_code = str(code).strip().upper()
                    current_desc = str(desc or "").strip()
                    current_equipment_id = self.add_equipment(current_code, current_desc, current_family, str(status))
                    imported_equipment += 1
                if current_equipment_id and component:
                    interval = max(next_service - last_service, 0) or 250
                    self.add_component(current_equipment_id, str(component), current_meter, last_service, interval)
                    imported_components += 1

        dates_by_day = {}
        if "HOROMETROS" in wb.sheetnames:
            ws = wb["HOROMETROS"]
            dates = [parse_date(ws.cell(3, c).value) for c in range(4, ws.max_column + 1)]
            current_equipment_id = None
            for r in range(4, ws.max_row + 1):
                marker = ws.cell(r, 2).value
                if marker and "HORAS DE OPER" in str(marker).upper():
                    break
                code = ws.cell(r, 2).value
                component = ws.cell(r, 3).value
                if code:
                    current_code = str(code).strip().upper()
                    current_equipment_id = self.add_equipment(current_code, "", "", "DISPONIBLE")
                    imported_equipment += 1
                if current_equipment_id and component:
                    last_value = 0
                    imported_any = False
                    for c in range(4, ws.max_column + 1):
                        value = parse_float(ws.cell(r, c).value)
                        if value is not None and value > 0:
                            last_value = value
                            imported_any = True
                    if imported_any:
                        self.add_component(current_equipment_id, str(component), last_value)
                        imported_components += 1

            for day in dates:
                if day:
                    parsed = datetime.strptime(day, "%Y-%m-%d").date()
                    dates_by_day[parsed.day] = day

        if dates_by_day:
            equipment_cache = {row["code"]: row["id"] for row in self.equipment()}
            imported_codes_seen = set()
            current_family = ""
            for sheet_name in wb.sheetnames:
                if not sheet_name.isdigit():
                    continue
                day_number = int(sheet_name)
                if day_number < 1 or day_number > 31:
                    continue
                work_date = dates_by_day.get(day_number)
                if not work_date:
                    continue
                ws_day = wb[sheet_name]
                for row in ws_day.iter_rows(min_row=1, max_col=25, values_only=True):
                    section_text = " ".join(str(value or "") for value in row[:3]).upper()
                    if "BARREN" in section_text and "ACUM" not in section_text:
                        current_family = "Equipos de Barrenacion"
                    elif "REZAG" in section_text and "ACUM" not in section_text:
                        current_family = "Equipos de Rezagado"
                    elif "ACARREO" in section_text:
                        current_family = "Equipos de Acarreo"

                    code = row[1]
                    desc = row[2]
                    if not code:
                        continue
                    code_text = str(code).strip().upper()
                    if not code_text or code_text.startswith("="):
                        continue
                    hi = parse_float(row[3])
                    hf = parse_float(row[4])
                    period_hours = parse_float(row[5], 0) or 0
                    mp_hours = parse_float(row[7], 0) or 0
                    mc_hours = parse_float(row[8], 0) or 0
                    standby_hours = parse_float(row[9], 0) or 0
                    stops = int(parse_float(row[10], 0) or 0)
                    oil_values = [parse_float(value, 0) or 0 for value in row[16:23]]
                    observations = str(row[24] or "").strip()
                    has_daily_capture = (
                        (hf is not None and hf > 0)
                        or any(oil_values)
                        or mp_hours > 0
                        or mc_hours > 0
                        or stops > 0
                        or bool(observations)
                    )
                    if not has_daily_capture:
                        continue
                    if code_text in {"# ECONOMICO", "# ECONÓMICO", "UNIDAD:", "EQUIPO", "EQUIPOS"}:
                        continue

                    if code_text not in equipment_cache or code_text not in imported_codes_seen:
                        equipment_cache[code_text] = self.add_equipment(
                            code_text,
                            str(desc or "").strip(),
                            current_family,
                            str(row[23] or "DISPONIBLE"),
                        )
                        imported_codes_seen.add(code_text)
                        imported_equipment += 1
                    equipment_id = equipment_cache[code_text]

                    if duplicate_mode != "allow" and self._capture_exists_for_import(work_date, equipment_id):
                        skipped_captures += 1
                        continue

                    worked = parse_float(row[6])
                    if worked is None:
                        worked = max((hf or 0) - (hi or 0), 0) if hf is not None and hi is not None else 0
                    worked = max(worked, 0)
                    if period_hours and standby_hours > period_hours:
                        standby_hours = max(period_hours - (mp_hours + mc_hours + worked), 0)
                    oil_total = sum(oil_values)
                    status = str(row[23] or "Disponible").strip()
                    import_note = f"Importado de EXCEL DIARIO hoja {sheet_name}"
                    if observations:
                        import_note = f"{import_note}: {observations}"

                    self.conn.execute(
                        """
                        INSERT INTO capture(
                            captured_at, work_date, shift, equipment_id, component_id, hi, hf, worked_hours,
                            mp_hours, mc_hours, standby_hours, stops, oil_liters,
                            oil_motor_15w40, oil_hco_iso68, oil_trans_sae30, oil_sae50,
                            oil_85w140, almo_liters, coolant_liters,
                            fault, wear, status, observations
                        ) VALUES(?, ?, ?, ?, NULL, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', '', ?, ?)
                        """,
                        (
                            datetime.now().isoformat(timespec="seconds"),
                            work_date,
                            "General",
                            equipment_id,
                            hi or 0,
                            hf or 0,
                            worked,
                            mp_hours,
                            mc_hours,
                            standby_hours,
                            stops,
                            oil_total,
                            *oil_values,
                            status,
                            import_note,
                        ),
                    )
                    if hf:
                        self.conn.execute(
                            "UPDATE component SET current_meter=MAX(current_meter, ?) WHERE equipment_id=?",
                            (hf, equipment_id),
                        )
                    imported_captures += 1

        self.conn.commit()
        return {
            "equipment": imported_equipment,
            "components": imported_components,
            "captures": imported_captures,
            "skipped": skipped_captures,
            "replaced": replaced_captures,
        }


def month_bounds() -> tuple[str, str]:
    start = date.today().replace(day=1)
    if start.month == 12:
        end = start.replace(year=start.year + 1, month=1) - timedelta(days=1)
    else:
        end = start.replace(month=start.month + 1) - timedelta(days=1)
    return start.isoformat(), end.isoformat()


def month_bounds_for(year: int, month: int) -> tuple[str, str]:
    start = date(year, month, 1)
    if month == 12:
        end = date(year + 1, 1, 1) - timedelta(days=1)
    else:
        end = date(year, month + 1, 1) - timedelta(days=1)
    return start.isoformat(), end.isoformat()


def week_bounds(anchor: str | None = None) -> tuple[str, str]:
    anchor_date = datetime.strptime(parse_date(anchor) or today_iso(), "%Y-%m-%d").date()
    start = anchor_date - timedelta(days=anchor_date.weekday())
    end = start + timedelta(days=6)
    return start.isoformat(), end.isoformat()


def period_bounds(period: str, anchor: str) -> tuple[str, str]:
    anchor_date = datetime.strptime(parse_date(anchor) or today_iso(), "%Y-%m-%d").date()
    key = period.lower()
    if key.startswith("sem"):
        start = anchor_date - timedelta(days=anchor_date.weekday())
        end = start + timedelta(days=6)
    elif key.startswith("anu"):
        start = date(anchor_date.year, 1, 1)
        end = date(anchor_date.year, 12, 31)
    else:
        start = anchor_date.replace(day=1)
        if start.month == 12:
            end = start.replace(year=start.year + 1, month=1) - timedelta(days=1)
        else:
            end = start.replace(month=start.month + 1) - timedelta(days=1)
    return start.isoformat(), end.isoformat()


def period_dates(start: str, end: str) -> tuple[date, date]:
    start_date = datetime.strptime(start, "%Y-%m-%d").date()
    end_date = datetime.strptime(end, "%Y-%m-%d").date()
    if end_date < start_date:
        return end_date, start_date
    return start_date, end_date


def date_span(start: str, end: str, max_days: int | None = None) -> list[date]:
    start_date, end_date = period_dates(start, end)
    days = (end_date - start_date).days + 1
    if max_days:
        days = min(days, max_days)
    return [start_date + timedelta(days=idx) for idx in range(days)]


MONTH_ABBR = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
WEEKDAY_ABBR = ["Lun", "Mar", "Mie", "Jue", "Vie", "Sab", "Dom"]


def next_month(value: date) -> date:
    if value.month == 12:
        return value.replace(year=value.year + 1, month=1)
    return value.replace(month=value.month + 1)


def schedule_slots(start: str, end: str) -> tuple[str, list[tuple[date, str, bool]]]:
    start_date, end_date = period_dates(start, end)
    total_days = (end_date - start_date).days + 1
    if total_days > 45:
        slots = []
        cursor = start_date.replace(day=1)
        last_month = end_date.replace(day=1)
        while cursor <= last_month:
            slots.append((cursor, f"{MONTH_ABBR[cursor.month - 1]}\n{cursor.year}", False))
            cursor = next_month(cursor)
        return "month", slots
    return (
        "day",
        [
            (day, f"{day.day:02d}\n{MONTH_ABBR[day.month - 1]}\n{WEEKDAY_ABBR[day.weekday()]}", day.weekday() >= 5)
            for day in date_span(start, end)
        ],
    )


def planned_service_rows(rows: list[ServiceRow], start: str, end: str) -> list[tuple[ServiceRow, date]]:
    start_date, end_date = period_dates(start, end)
    planned = []
    for row in rows:
        projected = parse_date(row.projected_date)
        if not projected:
            continue
        projected_day = datetime.strptime(projected, "%Y-%m-%d").date()
        if start_date <= projected_day <= end_date:
            planned.append((row, projected_day))
    planned.sort(key=lambda item: (item[1], item[0].equipment_code, item[0].component))
    return planned


def slot_matches(mode: str, projected_day: date, slot_day: date) -> bool:
    if mode == "month":
        return projected_day.year == slot_day.year and projected_day.month == slot_day.month
    return projected_day == slot_day


def schedule_period_label(start: str, end: str) -> str:
    start_date, end_date = period_dates(start, end)
    total_days = (end_date - start_date).days + 1
    if total_days <= 7:
        return "Semana"
    if total_days > 45:
        return f"Anual {start_date.year}" if start_date.year == end_date.year else "Anual"
    return f"{MONTH_ABBR[start_date.month - 1]} {start_date.year}"


def service_activity(row: ServiceRow) -> str:
    return f"Servicio preventivo {row.component}"


def service_frequency(row: ServiceRow) -> str:
    return f"Cada {row.service_interval:.0f} h"


def work_order_service_label(interval: float) -> str:
    value = int(interval or 0)
    if value == 250:
        return "PM1=250"
    if value == 500:
        return "PM2=500"
    if value == 750:
        return "PM3=750"
    if value == 1000:
        return "PM4=1000"
    return f"PM={value}" if value else ""


def service_interval_from_work_order(row, component=None) -> str:
    for value in (row["service_machinery"] if "service_machinery" in row.keys() else "", row["service_tractos"] if "service_tractos" in row.keys() else ""):
        raw_text = str(value or "")
        text = normalize_meter_type(raw_text)
        if not text:
            continue
        number_text = raw_text.split("=")[-1] if "=" in raw_text else raw_text
        digits = "".join(ch for ch in number_text if ch.isdigit())
        if digits:
            suffix = "KM" if "KM" in text else "H"
            return f"{int(digits)}{suffix}"
    if component:
        interval = parse_float(component["service_interval"], 0) or 0
        if interval:
            return f"{int(interval)}H" if float(interval).is_integer() else f"{interval:g}H"
    return ""


def work_order_attribute_for_meter(meter_type: str) -> str:
    text = normalize_meter_type(meter_type)
    if "ELECT" in text:
        return "Electrico"
    if "MOTOR" in text or "DIESEL" in text:
        return "Motor"
    if "HID" in text:
        return "Hidraulico"
    if "TRANS" in text:
        return "Transmision"
    return "Otro"


def build_mobile_catalog(repo: "Repository") -> dict:
    equipment = []
    for row in repo.equipment():
        if not is_real_equipment_code(row["code"]):
            continue
        filter_rows = repo.filter_parts(row["id"])
        inventory_status = repo.filter_inventory_status_for_rows(filter_rows)
        filters = []
        for item in filter_rows:
            required = parse_float(item["quantity"], 0) or 0
            status = inventory_status.get(int(item["id"]), {})
            available = status.get("available")
            shortage = status.get("shortage", 0) or 0
            if available is None:
                stock_status = "Sin inventario"
            elif shortage > 0:
                stock_status = "Faltante"
            else:
                stock_status = "Disponible"
            filters.append(
                {
                    "id": item["id"],
                    "service_interval": item["service_interval"],
                    "item_type": item["item_type"],
                    "part_number": item["part_number"],
                    "donaldson_part": item["donaldson_part"],
                    "description": item["description"],
                    "quantity": required,
                    "unit": item["unit"],
                    "notes": item["notes"],
                    "available": available,
                    "shortage": shortage,
                    "matched_part": status.get("matched_part", ""),
                    "inventory_status": stock_status,
                }
            )
        components = [
            {
                "id": item["id"],
                "name": item["name"],
                "meter_type": item["meter_type"],
                "current_meter": item["current_meter"],
            }
            for item in repo.components(row["id"])
        ]
        equipment.append(
            {
                "id": row["id"],
                "code": row["code"],
                "description": row["description"],
                "family": row["family"],
                "status": row["status"],
                "components": components,
                "filters": filters,
            }
        )
    return {
        "ok": True,
        "source": "desktop",
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "equipment": equipment,
    }


def mobile_catalog_stats(catalog: dict) -> dict:
    equipment = catalog.get("equipment") if isinstance(catalog, dict) else []
    if not isinstance(equipment, list):
        equipment = []
    filters = []
    for item in equipment:
        if isinstance(item, dict) and isinstance(item.get("filters"), list):
            filters.extend(item["filters"])
    shortages = sum(1 for item in filters if (parse_float(item.get("shortage"), 0) or 0) > 0)
    unknown = sum(1 for item in filters if item.get("available") in (None, ""))
    return {
        "equipment": len(equipment),
        "filters": len(filters),
        "shortages": shortages,
        "unknown_inventory": unknown,
    }


class MobileSyncHandler(SimpleHTTPRequestHandler):
    server_version = "MGAOfflineMobile/1.1"

    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(mobile_app_dir()), **kwargs)

    def end_headers(self) -> None:
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Cache-Control", "no-store" if self.path.startswith("/api/") or self.path == "/health" else "public, max-age=60")
        super().end_headers()

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self.end_headers()

    def send_json(self, status: int, payload: dict) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def read_json_body(self) -> dict:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length <= 0:
            return {}
        return json.loads(self.rfile.read(length).decode("utf-8"))

    def log_message(self, _format: str, *args) -> None:
        return

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/health":
            self.send_json(
                200,
                {
                    "ok": True,
                    "app": APP_NAME,
                    "service": "mga-mobile-sync",
                    "version": APP_VERSION,
                    "generated_at": datetime.now().isoformat(timespec="seconds"),
                },
            )
            return
        if parsed.path == "/api/catalog":
            self.handle_catalog()
            return
        super().do_GET()

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/sync":
            self.handle_sync()
            return
        self.send_json(404, {"ok": False, "error": "Ruta no encontrada."})

    def handle_catalog(self) -> None:
        repo = None
        try:
            repo = Repository(db_path())
            self.send_json(200, build_mobile_catalog(repo))
        except Exception as exc:
            self.send_json(500, {"ok": False, "error": str(exc)})
        finally:
            if repo is not None:
                repo.conn.close()

    def handle_sync(self) -> None:
        repo = None
        try:
            payload = self.read_json_body()
            records = payload.get("records") or []
            if not isinstance(records, list):
                raise ValueError("El paquete no contiene lista de capturas.")
            source_device = str(payload.get("device") or "")
            user_name = str(payload.get("user") or "")
            repo = Repository(db_path())
            results = []
            created = 0
            skipped = 0
            errors = 0
            for record in records:
                try:
                    mobile_id = str(record.get("mobile_id") or "")
                    capture_id, was_created = repo.save_mobile_capture(record, source_device=source_device, user_name=user_name)
                    if was_created:
                        created += 1
                    else:
                        skipped += 1
                    evidence_count = 0
                    if was_created:
                        for photo in record.get("photos") or []:
                            path, captured_at, mime_type = save_mobile_evidence_file(capture_id, mobile_id, photo)
                            repo.add_capture_evidence(
                                capture_id,
                                path,
                                file_name=path.name,
                                mime_type=mime_type,
                                captured_at=captured_at,
                            )
                            evidence_count += 1
                    results.append({"mobile_id": mobile_id, "capture_id": capture_id, "created": was_created, "evidence": evidence_count})
                except Exception as exc:
                    errors += 1
                    results.append({"mobile_id": str(record.get("mobile_id") or ""), "created": False, "error": str(exc)})
            self.send_json(200, {"ok": errors == 0, "created": created, "skipped": skipped, "errors": errors, "results": results})
        except Exception as exc:
            self.send_json(400, {"ok": False, "error": str(exc)})
        finally:
            if repo is not None:
                repo.conn.close()


class App(tk.Tk):
    def __init__(self, repo: Repository):
        super().__init__()
        self.repo = repo
        self.title(f"{APP_NAME} v{APP_VERSION}")
        self.geometry("1200x760")
        self.minsize(980, 640)
        self.configure(bg=MGA_BG)
        self.window_icon_image = None
        self.apply_window_icon()
        self.equipment_map: dict[str, int] = {}
        self.history_equipment_map: dict[str, int] = {}
        self.component_map: dict[str, int] = {}
        self.bitacora_equipment_map: dict[str, int | None] = {}
        self.tire_equipment_map: dict[str, int] = {}
        self.tire_map: dict[str, int] = {}
        self.tire_report_photo_paths: list[Path] = []
        self.work_order_equipment_map: dict[str, int | None] = {}
        self.selected_work_order_id: int | None = None
        self.selected_work_order_component_id: int | None = None
        self.loading_work_order = False
        self.suppress_work_order_select = False
        self.filter_equipment_map: dict[str, int] = {}
        self.selected_filter_part_id: int | None = None
        self.selected_requisition_id: int | None = None
        self.selected_requisition_item_id: int | None = None
        self.selected_availability_id: int | None = None
        self.selected_catalog_equipment_id: int | None = None
        self.selected_catalog_component_id: int | None = None
        self.service_row_map: dict[str, ServiceRow] = {}
        self.weekly_service_map: dict[str, tuple[ServiceRow, date]] = {}
        self.alert_action_map: dict[str, tuple[str, str]] = {}
        self.home_alert_action_map: dict[str, tuple[str, str]] = {}
        self.nav_buttons: dict[tk.Widget, tk.Button] = {}
        self.global_search_var = tk.StringVar()
        self.role_var = tk.StringVar(value="Administrador")
        self.home_metric_vars: dict[str, tk.StringVar] = {}
        self.backup_status_var = tk.StringVar(value="Respaldos: revision pendiente.")
        self.mobile_status_var = tk.StringVar(value="Movil: iniciando.")
        self.cloud_status_var = tk.StringVar(value="Nube: sin configurar.")
        self.assistant_preview_rows: list[dict] = []
        self.cloud_sync_running = False
        self.update_check_running = False
        self.mobile_server: ThreadingHTTPServer | None = None
        self.mobile_server_thread: threading.Thread | None = None
        self.mobile_server_port: int | None = None
        self.config_vars: dict[str, tk.StringVar] = {}
        self.availability_left_title = tk.StringVar(
            value=self.repo.setting("DISPONIBILIDAD_LEFT_TITLE", AVAILABILITY_REPORT_LEFT_TITLE)
        )
        self.availability_project = tk.StringVar(
            value=self.repo.setting("DISPONIBILIDAD_PROJECT", AVAILABILITY_REPORT_PROJECT)
        )
        default_monthly_template = monthly_report_template_path()
        self.monthly_template_path = tk.StringVar(value=str(default_monthly_template or ""))
        self.monthly_month = tk.StringVar(value=MONTH_NAMES[date.today().month - 1])
        self.monthly_year = tk.StringVar(value=str(date.today().year))
        self.logo_image = None
        self.last_backup_path: Path | None = None
        try:
            self.last_backup_path = create_database_backup(self.repo, "auto", once_per_day=True)
        except Exception:
            self.last_backup_path = None
        self.build()
        self.refresh_all()
        self.after(500, lambda: self.start_mobile_sync_server(silent=True))
        self.after(3000, self.auto_check_for_updates)
        self.after(6500, self.auto_cloud_sync)

    def build(self) -> None:
        self.configure_styles()
        top = tk.Frame(self, bg=MGA_BLUE_DARK, padx=14, pady=10)
        top.pack(side=TOP, fill=X)
        self.logo_image = self.load_logo()
        if self.logo_image:
            tk.Label(top, image=self.logo_image, bg=MGA_SURFACE, bd=0, padx=4, pady=3).pack(side=LEFT, padx=(0, 14))
        title_block = tk.Frame(top, bg=MGA_BLUE_DARK)
        title_block.pack(side=LEFT)
        tk.Label(title_block, text=APP_NAME, font=("Segoe UI", 18, "bold"), bg=MGA_BLUE_DARK, fg="white").pack(anchor=W)
        tk.Label(
            title_block,
            text=f"Control operativo de mantenimiento | v{APP_VERSION} | {date.today().isoformat()}",
            font=("Segoe UI", 8),
            bg=MGA_BLUE_DARK,
            fg="#bfdbfe",
        ).pack(anchor=W)
        tk.Button(
            top,
            text="Salir",
            command=self.quit_program,
            bg=MGA_RED,
            fg="white",
            activebackground=MGA_RED_DARK,
            activeforeground="white",
            relief="flat",
            bd=0,
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=8,
        ).pack(side=RIGHT, padx=(10, 0))
        ttk.Button(top, text="Importar Excel", style="Header.TButton", command=self.import_excel_dialog).pack(side=RIGHT, padx=4)
        ttk.Button(top, text="Exportar Excel", style="Header.TButton", command=self.export_excel_dialog).pack(side=RIGHT, padx=4)
        ttk.Button(top, text="Exportar PDF", style="Header.TButton", command=self.export_pdf_dialog).pack(side=RIGHT, padx=4)
        ttk.Button(top, text="Actualizar", style="Header.TButton", command=self.check_for_updates_dialog).pack(side=RIGHT, padx=4)
        ttk.Button(top, text="Nube", style="Header.TButton", command=self.open_cloud_sync_dialog).pack(side=RIGHT, padx=4)
        ttk.Button(top, text="Movil", style="Header.TButton", command=self.open_mobile_sync_dialog).pack(side=RIGHT, padx=4)
        ttk.Button(top, text="Red", style="Header.TButton", command=self.open_network_settings).pack(side=RIGHT, padx=4)

        role_frame = tk.Frame(top, bg=MGA_BLUE_DARK)
        role_frame.pack(side=RIGHT, padx=(8, 0))
        tk.Label(role_frame, text="Rol", bg=MGA_BLUE_DARK, fg="#bfdbfe", font=("Segoe UI", 8, "bold")).pack(side=LEFT, padx=(0, 4))
        role_combo = ttk.Combobox(
            role_frame,
            textvariable=self.role_var,
            state="readonly",
            width=13,
            values=["Administrador", "Supervisor", "Capturista"],
        )
        role_combo.pack(side=LEFT)
        role_combo.bind("<<ComboboxSelected>>", lambda _e: self.apply_role_permissions())

        search_frame = tk.Frame(top, bg=MGA_BLUE_DARK)
        search_frame.pack(side=RIGHT, padx=(8, 12))
        search_entry = ttk.Entry(search_frame, textvariable=self.global_search_var, width=24)
        search_entry.pack(side=LEFT)
        search_entry.bind("<Return>", lambda _e: self.global_search())
        ttk.Button(search_frame, text="Buscar", style="Header.TButton", command=self.global_search).pack(side=LEFT, padx=(5, 0))

        shell = ttk.Frame(self, style="Shell.TFrame")
        shell.pack(fill=BOTH, expand=True, padx=12, pady=(0, 12))
        self.sidebar = tk.Frame(shell, bg=MGA_BLUE_DARK, width=230, bd=0, highlightthickness=0)
        self.sidebar.pack(side=LEFT, fill=Y, padx=(0, 10))
        self.sidebar.pack_propagate(False)
        content = ttk.Frame(shell, style="Shell.TFrame")
        content.pack(side=LEFT, fill=BOTH, expand=True)

        self.tabs = ttk.Notebook(content, style="Main.TNotebook")
        self.tabs.pack(fill=BOTH, expand=True)
        self.home_tab_container, self.home_tab = self.create_scrollable_tab(padding=16)
        self.dashboard_tab_container, self.dashboard_tab = self.create_scrollable_tab(padding=12)
        self.kpi_format_tab = ttk.Frame(self.tabs, padding=8)
        self.capture_tab_container, self.capture_tab = self.create_scrollable_tab(padding=12)
        self.assistant_tab_container, self.assistant_tab = self.create_scrollable_tab(padding=12)
        self.bitacora_tab_container, self.bitacora_tab = self.create_scrollable_tab(padding=12)
        self.history_tab_container, self.history_tab = self.create_scrollable_tab(padding=12)
        self.tires_tab_container, self.tires_tab = self.create_scrollable_tab(padding=12)
        self.work_orders_tab_container, self.work_orders_tab = self.create_scrollable_tab(padding=12)
        self.service_tab_container, self.service_tab = self.create_scrollable_tab(padding=12)
        self.weekly_plan_tab_container, self.weekly_plan_tab = self.create_scrollable_tab(padding=12)
        self.filters_tab_container, self.filters_tab = self.create_scrollable_tab(padding=12)
        self.lubricants_tab_container, self.lubricants_tab = self.create_scrollable_tab(padding=12)
        self.requisitions_tab_container, self.requisitions_tab = self.create_scrollable_tab(padding=12)
        self.monthly_report_tab_container, self.monthly_report_tab = self.create_scrollable_tab(padding=12)
        self.availability_tab_container, self.availability_tab = self.create_scrollable_tab(padding=12)
        self.config_tab_container, self.config_tab = self.create_scrollable_tab(padding=12)
        self.equipment_tab_container, self.equipment_tab = self.create_scrollable_tab(padding=12)
        self.tabs.add(self.home_tab_container, text="Inicio")
        self.tabs.add(self.dashboard_tab_container, text="KPI")
        self.tabs.add(self.kpi_format_tab, text="Formato KPI")
        self.tabs.add(self.capture_tab_container, text="Captura diaria")
        self.tabs.add(self.assistant_tab_container, text="Asistente IA")
        self.tabs.add(self.bitacora_tab_container, text="Bitacora equipos")
        self.tabs.add(self.history_tab_container, text="Historial equipo")
        self.tabs.add(self.tires_tab_container, text="Llantas")
        self.tabs.add(self.work_orders_tab_container, text="Ordenes de trabajo")
        self.tabs.add(self.service_tab_container, text="Preventivos")
        self.tabs.add(self.weekly_plan_tab_container, text="Plan semanal")
        self.tabs.add(self.filters_tab_container, text="Filtros servicio")
        self.tabs.add(self.lubricants_tab_container, text="Lubricantes")
        self.tabs.add(self.requisitions_tab_container, text="Requisiciones")
        self.tabs.add(self.monthly_report_tab_container, text="Reporte mensual")
        self.tabs.add(self.availability_tab_container, text="Disponibilidad")
        self.tabs.add(self.config_tab_container, text="Configuracion")
        self.tabs.add(self.equipment_tab_container, text="Equipos")
        self.build_home()
        self.build_dashboard()
        self.build_kpi_format()
        self.build_capture()
        self.build_assistant()
        self.build_bitacora()
        self.build_history()
        self.build_tires()
        self.build_work_orders()
        self.build_services()
        self.build_weekly_plan()
        self.build_filter_parts()
        self.build_lubricants()
        self.build_requisitions()
        self.build_monthly_report()
        self.build_availability_report()
        self.build_config()
        self.build_equipment()
        self.build_sidebar()
        self.tabs.bind("<<NotebookTabChanged>>", lambda _e: self.update_sidebar_active())
        self.tabs.select(self.home_tab_container)
        self.update_sidebar_active()
        self.apply_role_permissions(show_notice=False)
        self.polish_plain_widgets()

    def build_sidebar(self) -> None:
        for child in self.sidebar.winfo_children():
            child.destroy()
        self.nav_buttons = {}
        tk.Label(
            self.sidebar,
            text="MODULOS",
            bg=MGA_BLUE_DARK,
            fg="#93c5fd",
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            padx=16,
            pady=10,
        ).pack(fill=X)
        status = tk.Label(
            self.sidebar,
            textvariable=self.backup_status_var,
            bg=MGA_BLUE_DARK,
            fg="#bfdbfe",
            font=("Segoe UI", 7),
            anchor="w",
            justify=LEFT,
            wraplength=190,
            padx=14,
            pady=10,
        )
        status.pack(side="bottom", fill=X)

        nav_area = tk.Frame(self.sidebar, bg=MGA_BLUE_DARK)
        nav_area.pack(fill=BOTH, expand=True)
        nav_canvas = tk.Canvas(nav_area, bg=MGA_BLUE_DARK, bd=0, highlightthickness=0)
        nav_scroll = ttk.Scrollbar(nav_area, orient="vertical", command=nav_canvas.yview)
        nav_body = tk.Frame(nav_canvas, bg=MGA_BLUE_DARK)
        nav_window = nav_canvas.create_window((0, 0), window=nav_body, anchor="nw")
        nav_canvas.configure(yscrollcommand=nav_scroll.set)
        nav_canvas.pack(side=LEFT, fill=BOTH, expand=True)
        nav_scroll.pack(side=RIGHT, fill=Y)

        def update_nav_scroll(_event=None) -> None:
            nav_canvas.configure(scrollregion=nav_canvas.bbox("all"))

        def resize_nav(event) -> None:
            nav_canvas.itemconfigure(nav_window, width=event.width)
            update_nav_scroll()

        def on_nav_wheel(event) -> None:
            nav_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        nav_body.bind("<Configure>", update_nav_scroll)
        nav_canvas.bind("<Configure>", resize_nav)
        nav_canvas.bind("<Enter>", lambda _e: nav_canvas.bind_all("<MouseWheel>", on_nav_wheel))
        nav_canvas.bind("<Leave>", lambda _e: nav_canvas.unbind_all("<MouseWheel>"))

        sections = [
            ("Inicio", [("IN  Panel principal", self.home_tab_container)]),
            (
                "Captura",
                [
                    ("CA  Captura diaria", self.capture_tab_container),
                    ("AI  Asistente IA", self.assistant_tab_container),
                    ("BI  Bitacora equipos", self.bitacora_tab_container),
                    ("HI  Historial equipo", self.history_tab_container),
                ],
            ),
            (
                "Mantenimiento",
                [
                    ("PR  Preventivos", self.service_tab_container),
                    ("PL  Plan semanal", self.weekly_plan_tab_container),
                    ("OT  Ordenes de trabajo", self.work_orders_tab_container),
                ],
            ),
            (
                "Almacen",
                [
                    ("FS  Filtros servicio", self.filters_tab_container),
                    ("LB  Lubricantes", self.lubricants_tab_container),
                    ("RQ  Requisiciones", self.requisitions_tab_container),
                ],
            ),
            (
                "Reportes",
                [
                    ("KP  KPI", self.dashboard_tab_container),
                    ("FK  Formato KPI", self.kpi_format_tab),
                    ("RM  Reporte mensual", self.monthly_report_tab_container),
                    ("DI  Disponibilidad", self.availability_tab_container),
                    ("LL  Llantas", self.tires_tab_container),
                ],
            ),
            ("Catalogos", [("EQ  Equipos", self.equipment_tab_container), ("CF  Configuracion", self.config_tab_container)]),
        ]
        for title, items in sections:
            tk.Label(
                nav_body,
                text=title.upper(),
                bg=MGA_BLUE_DARK,
                fg="#7dd3fc",
                font=("Segoe UI", 7, "bold"),
                anchor="w",
                padx=16,
                pady=4,
            ).pack(fill=X, pady=(8, 0))
            for label, target in items:
                button = tk.Button(
                    nav_body,
                    text=label,
                    command=lambda tab=target: self.select_module(tab),
                    bg=MGA_BLUE_DARK,
                    fg="#e5eefc",
                    activebackground=MGA_BLUE,
                    activeforeground="white",
                    disabledforeground="#64748b",
                    relief="flat",
                    bd=0,
                    cursor="hand2",
                    anchor="w",
                    padx=16,
                    pady=7,
                    font=("Segoe UI", 9, "bold"),
                )
                button.pack(fill=X, padx=8, pady=1)
                self.nav_buttons[target] = button

    def select_module(self, target: tk.Widget) -> bool:
        if not self.is_module_allowed(target):
            messagebox.showwarning(APP_NAME, f"El rol {self.role_var.get()} no tiene acceso a este modulo.")
            return False
        self.tabs.select(target)
        self.update_sidebar_active()
        return True

    def allowed_module_targets(self) -> set[tk.Widget]:
        role = self.role_var.get()
        targets = set(getattr(self, "nav_buttons", {}).keys())
        if role == "Administrador":
            return targets
        common = {
            getattr(self, "home_tab_container", None),
            getattr(self, "dashboard_tab_container", None),
            getattr(self, "bitacora_tab_container", None),
            getattr(self, "history_tab_container", None),
        }
        if role == "Capturista":
            return {target for target in common | {getattr(self, "capture_tab_container", None)} if target is not None}
        if role == "Supervisor":
            blocked = {
                getattr(self, "config_tab_container", None),
                getattr(self, "equipment_tab_container", None),
            }
            return {target for target in targets if target not in blocked}
        return targets

    def is_module_allowed(self, target: tk.Widget) -> bool:
        if not getattr(self, "nav_buttons", None):
            return True
        return target in self.allowed_module_targets()

    def apply_role_permissions(self, show_notice: bool = True) -> None:
        allowed = self.allowed_module_targets()
        try:
            selected = self.nametowidget(self.tabs.select())
        except (KeyError, tk.TclError):
            selected = None
        if selected is not None and selected not in allowed:
            self.tabs.select(self.home_tab_container)
        self.update_sidebar_active()
        self.apply_action_button_permissions()
        if show_notice:
            messagebox.showinfo(APP_NAME, f"Rol activo: {self.role_var.get()}")

    def apply_action_button_permissions(self, widget: tk.Widget | None = None) -> None:
        parent = widget or self
        destructive_words = ("ELIMINAR", "RESTAURAR RESPALDO")
        for child in parent.winfo_children():
            text = ""
            try:
                text = str(child.cget("text") or "").upper()
            except tk.TclError:
                text = ""
            if isinstance(child, ttk.Button) and any(word in text for word in destructive_words):
                if self.role_var.get() == "Administrador":
                    child.state(["!disabled"])
                else:
                    child.state(["disabled"])
            elif isinstance(child, tk.Button) and any(word in text for word in destructive_words):
                child.configure(state=(tk.NORMAL if self.role_var.get() == "Administrador" else tk.DISABLED))
            self.apply_action_button_permissions(child)

    def require_role(self, *roles: str, message: str | None = None) -> bool:
        if self.role_var.get() in roles:
            return True
        allowed = ", ".join(roles)
        messagebox.showwarning(
            APP_NAME,
            message or f"Esta accion requiere rol: {allowed}. Rol actual: {self.role_var.get()}.",
        )
        return False

    def update_sidebar_active(self) -> None:
        if not hasattr(self, "tabs"):
            return
        try:
            selected = self.nametowidget(self.tabs.select())
        except (KeyError, tk.TclError):
            selected = None
        allowed = self.allowed_module_targets()
        for target, button in getattr(self, "nav_buttons", {}).items():
            if target not in allowed:
                button.configure(state=tk.DISABLED, bg="#061733", fg="#64748b", activebackground="#061733")
            elif target == selected:
                button.configure(state=tk.NORMAL)
                button.configure(bg=MGA_TEAL_DARK, fg="white", activebackground=MGA_TEAL_DARK)
            else:
                button.configure(state=tk.NORMAL)
                button.configure(bg=MGA_BLUE_DARK, fg="#e5eefc", activebackground=MGA_BLUE)

    def build_home(self) -> None:
        hero = ttk.Frame(self.home_tab, style="HomeHero.TFrame", padding=18)
        hero.pack(fill=X, pady=(0, 14))
        ttk.Label(
            hero,
            text="Panel principal de mantenimiento",
            style="HomeHero.TLabel",
            font=("Segoe UI", 20, "bold"),
        ).pack(anchor=W)
        ttk.Label(
            hero,
            text=f"Resumen operativo | {date.today().isoformat()}",
            style="HomeHero.TLabel",
            font=("Segoe UI", 10),
        ).pack(anchor=W, pady=(4, 0))

        quick = ttk.Frame(self.home_tab)
        quick.pack(fill=X, pady=(0, 14))
        actions = [
            ("Nueva captura", lambda: self.select_module(self.capture_tab_container)),
            ("Plan semanal", lambda: self.select_module(self.weekly_plan_tab_container)),
            ("Nueva OT", self.open_new_work_order_from_home),
            ("Requisiciones", lambda: self.select_module(self.requisitions_tab_container)),
            ("Reporte mensual", lambda: self.select_module(self.monthly_report_tab_container)),
            ("Disponibilidad", lambda: self.select_module(self.availability_tab_container)),
        ]
        for label, command in actions:
            ttk.Button(quick, text=label, style="Compact.TButton", command=command).pack(side=LEFT, padx=(0, 8))

        metrics = ttk.Frame(self.home_tab)
        metrics.pack(fill=X, pady=(0, 14))
        self.home_metric_vars = {}
        metric_labels = [
            "Disponibilidad",
            "Utilizacion",
            "Cumplimiento PM",
            "Cumpl. plan",
            "Preventivos semana",
            "Urgentes",
            "OT abiertas",
            "Req abiertas",
            "Refacciones",
            "Capturas mes",
        ]
        for idx, label in enumerate(metric_labels):
            card = ttk.Frame(metrics, style="Card.TFrame", padding=11)
            card.grid(row=idx // 4, column=idx % 4, sticky="ew", padx=5, pady=5)
            tk.Frame(card, bg=MGA_TEAL if idx < 4 else MGA_BLUE, height=3, bd=0).pack(fill=X, pady=(0, 7))
            ttk.Label(card, text=label, style="MetricTitle.TLabel").pack(anchor=W)
            var = tk.StringVar(value="0")
            ttk.Label(card, textvariable=var, style="MetricValue.TLabel").pack(anchor=W, pady=(3, 0))
            self.home_metric_vars[label] = var
        for col in range(4):
            metrics.columnconfigure(col, weight=1)

        body = ttk.Frame(self.home_tab)
        body.pack(fill=BOTH, expand=True)
        left = ttk.LabelFrame(body, text="Alertas principales", padding=8)
        left.pack(side=LEFT, fill=BOTH, expand=True, padx=(0, 8))
        right = ttk.LabelFrame(body, text="Acceso por modulo", padding=8)
        right.pack(side=LEFT, fill=Y)

        alert_top = ttk.Frame(left)
        alert_top.pack(fill=X, pady=(0, 6))
        self.home_alert_summary_var = tk.StringVar(value="Sin revisar")
        ttk.Label(alert_top, textvariable=self.home_alert_summary_var, font=("Segoe UI", 9, "bold")).pack(side=LEFT)
        ttk.Button(alert_top, text="Atender", style="Compact.TButton", command=self.open_selected_home_alert_target).pack(side=RIGHT)

        columns = ("nivel", "modulo", "detalle", "accion")
        self.home_alert_tree = ttk.Treeview(left, columns=columns, show="headings", height=10)
        headings = ["Nivel", "Modulo", "Detalle", "Accion"]
        widths = [70, 125, 390, 300]
        for col, head, width in zip(columns, headings, widths):
            self.home_alert_tree.heading(col, text=head)
            self.home_alert_tree.column(col, width=width, anchor=W)
        self.home_alert_tree.tag_configure("ALTA", background="#ffe4e6", foreground="#8f1230")
        self.home_alert_tree.tag_configure("MEDIA", background="#fff7d6", foreground="#7a4a00")
        self.home_alert_tree.tag_configure("BAJA", background="#e8f0ff", foreground=MGA_BLUE)
        self.home_alert_tree.tag_configure("OK", background="#dcfce7", foreground="#166534")
        self.home_alert_tree.pack(fill=BOTH, expand=True)
        self.home_alert_tree.bind("<Double-1>", lambda _e: self.open_selected_home_alert_target())

        module_buttons = [
            ("KPI", self.dashboard_tab_container),
            ("Preventivos", self.service_tab_container),
            ("Ordenes de trabajo", self.work_orders_tab_container),
            ("Filtros servicio", self.filters_tab_container),
            ("Requisiciones", self.requisitions_tab_container),
            ("Disponibilidad", self.availability_tab_container),
            ("Equipos", self.equipment_tab_container),
            ("Configuracion", self.config_tab_container),
        ]
        for label, target in module_buttons:
            ttk.Button(right, text=label, style="Secondary.TButton", command=lambda tab=target: self.select_module(tab)).pack(fill=X, pady=3)
        ttk.Separator(right, orient=HORIZONTAL).pack(fill=X, pady=10)
        ttk.Label(right, text="Centro de reportes", style="SectionTitle.TLabel").pack(anchor=W, pady=(0, 4))
        report_actions = [
            ("KPI formato", lambda: self.select_module(self.kpi_format_tab)),
            ("Plan semanal", lambda: self.select_module(self.weekly_plan_tab_container)),
            ("Reporte mensual", lambda: self.select_module(self.monthly_report_tab_container)),
            ("Expediente equipo", lambda: self.select_module(self.history_tab_container)),
        ]
        for label, command in report_actions:
            ttk.Button(right, text=label, style="Secondary.TButton", command=command).pack(fill=X, pady=3)

    def open_new_work_order_from_home(self) -> None:
        self.select_module(self.work_orders_tab_container)
        self.new_work_order()

    def refresh_home(self) -> None:
        if not getattr(self, "home_metric_vars", None):
            return
        month_start, month_end = month_bounds()
        week_start, week_end = week_bounds()
        try:
            data = self.repo.dashboard(month_start, month_end)
            plan = self.repo.weekly_plan(week_start, week_end)
        except Exception as exc:
            self.home_alert_summary_var.set(f"No se pudo actualizar inicio: {exc}")
            return
        totals = plan["totals"]
        values = {
            "Disponibilidad": f"{data['availability']:.1f}%",
            "Utilizacion": f"{data['utilization']:.1f}%",
            "Cumplimiento PM": f"{data['pm_compliance']:.1f}%",
            "Cumpl. plan": f"{data['schedule_compliance']:.1f}%",
            "Preventivos semana": str(totals["services"]),
            "Urgentes": str(totals["vencidos"] + totals["urgentes"]),
            "OT abiertas": str(totals["open_orders"]),
            "Req abiertas": str(totals["open_requisitions"]),
            "Refacciones": str(totals["parts"]),
            "Capturas mes": str(data["captures"]),
        }
        for label, value in values.items():
            if label in self.home_metric_vars:
                self.home_metric_vars[label].set(value)
        self.refresh_home_alerts(month_start, month_end)
        self.backup_status_var.set(self.backup_status_text())

    def refresh_home_alerts(self, start: str, end: str) -> None:
        if not hasattr(self, "home_alert_tree"):
            return
        for item in self.home_alert_tree.get_children():
            self.home_alert_tree.delete(item)
        self.home_alert_action_map = {}
        try:
            alerts = self.repo.system_alerts(start, end)
        except Exception as exc:
            alerts = [("ALTA", "Sistema", f"No se pudo revisar alertas: {exc}", "Revisar datos del periodo.")]
        counts: dict[str, int] = {}
        for idx, alert in enumerate(alerts):
            level, module, detail, action = alert[:4]
            target_type = alert[4] if len(alert) > 4 else ""
            target_id = alert[5] if len(alert) > 5 else ""
            counts[level] = counts.get(level, 0) + 1
            iid = f"home-alert-{idx}"
            self.home_alert_action_map[iid] = (target_type, target_id)
            self.home_alert_tree.insert("", END, iid=iid, values=(level, module, detail, action), tags=(level,))
        if counts.get("ALTA"):
            summary = f"{counts['ALTA']} alerta(s) alta(s)"
        elif counts.get("MEDIA"):
            summary = f"{counts['MEDIA']} alerta(s) media(s)"
        elif counts.get("BAJA"):
            summary = f"{counts['BAJA']} aviso(s) bajo(s)"
        else:
            summary = "Sin alertas criticas"
        self.home_alert_summary_var.set(summary)

    def open_selected_home_alert_target(self) -> None:
        if not hasattr(self, "home_alert_tree"):
            return
        selected = self.home_alert_tree.selection()
        if not selected:
            messagebox.showwarning(APP_NAME, "Selecciona una alerta para atender.")
            return
        target_type, target_id = self.home_alert_action_map.get(selected[0], ("", ""))
        if not target_type:
            messagebox.showinfo(APP_NAME, "Esta alerta no requiere abrir otro modulo.")
            return
        self.open_alert_target(target_type, target_id)

    def global_search(self) -> None:
        query = self.global_search_var.get().strip()
        if not query:
            messagebox.showinfo(APP_NAME, "Escribe un equipo, OT o requisicion para buscar.")
            return
        query_upper = query.upper()
        for row in self.repo.equipment():
            haystack = " ".join([str(row["code"] or ""), str(row["description"] or ""), str(row["family"] or "")]).upper()
            if query_upper in haystack:
                self.select_module(self.equipment_tab_container)
                self.selected_catalog_equipment_id = row["id"]
                self.refresh_equipment()
                self.select_tree_item(self.equipment_tree, f"eq-{row['id']}")
                return
        work_orders = self.repo.work_order_rows(query=query)
        if work_orders:
            self.select_module(self.work_orders_tab_container)
            self.load_work_order(work_orders[0]["id"])
            return
        requisitions = self.repo.requisition_rows(query=query)
        if requisitions:
            self.open_requisition_by_id(requisitions[0]["id"], clear_filters=True)
            return
        messagebox.showinfo(APP_NAME, f"No se encontraron resultados para: {query}")

    def configure_styles(self) -> None:
        self.option_add("*Font", "{Segoe UI} 9")
        self.option_add("*Text.Font", "{Segoe UI} 9")
        self.option_add("*Listbox.Font", "{Segoe UI} 9")
        self.option_add("*Entry.Font", "{Segoe UI} 9")
        self.option_add("*selectBackground", MGA_BLUE)
        self.option_add("*selectForeground", "white")
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame", background=MGA_SURFACE)
        style.configure("Toolbar.TFrame", background=MGA_SURFACE)
        style.configure("Card.TFrame", background=MGA_SURFACE, relief="solid", borderwidth=1)
        style.configure("TLabelframe", background=MGA_SURFACE, bordercolor=MGA_BORDER, lightcolor=MGA_BORDER, darkcolor=MGA_BORDER, relief="solid")
        style.configure("TLabelframe.Label", background=MGA_SURFACE, foreground=MGA_BLUE, font=("Segoe UI", 9, "bold"))
        style.configure("TLabel", background=MGA_SURFACE, foreground=MGA_TEXT)
        style.configure("Panel.TLabel", background=MGA_SURFACE, foreground=MGA_TEXT)
        style.configure("Muted.TLabel", background=MGA_SURFACE, foreground=MGA_MUTED)
        style.configure("MetricTitle.TLabel", background=MGA_SURFACE, foreground=MGA_MUTED, font=("Segoe UI", 8, "bold"))
        style.configure("MetricValue.TLabel", background=MGA_SURFACE, foreground=MGA_TEXT, font=("Segoe UI", 18, "bold"))
        style.configure("SectionTitle.TLabel", background=MGA_SURFACE, foreground=MGA_BLUE, font=("Segoe UI", 10, "bold"))
        style.configure("FormHint.TLabel", background=MGA_SURFACE, foreground=MGA_MUTED, font=("Segoe UI", 8))
        style.configure("TEntry", fieldbackground=MGA_SURFACE, foreground=MGA_TEXT, bordercolor=MGA_BORDER, lightcolor=MGA_BORDER, darkcolor=MGA_BORDER, padding=(6, 4))
        style.map("TEntry", bordercolor=[("focus", MGA_TEAL), ("disabled", "#d8dee8")])
        style.configure("TCombobox", fieldbackground=MGA_SURFACE, background=MGA_SURFACE, foreground=MGA_TEXT, bordercolor=MGA_BORDER, arrowcolor=MGA_BLUE, padding=(6, 4))
        style.map("TCombobox", fieldbackground=[("readonly", MGA_SURFACE)], bordercolor=[("focus", MGA_TEAL)], arrowcolor=[("active", MGA_TEAL), ("!active", MGA_BLUE)])
        style.configure("TCheckbutton", background=MGA_SURFACE, foreground=MGA_TEXT, focuscolor=MGA_SURFACE)
        style.map("TCheckbutton", foreground=[("active", MGA_BLUE), ("!active", MGA_TEXT)])
        style.configure("TButton", padding=(12, 6), background=MGA_BLUE, foreground="white", borderwidth=0, focusthickness=0, relief="flat", font=("Segoe UI", 9, "bold"))
        style.map(
            "TButton",
            background=[("disabled", "#b7c1d0"), ("pressed", MGA_BLUE_DARK), ("active", MGA_TEAL_DARK), ("!disabled", MGA_BLUE)],
            foreground=[("disabled", "#eef2f7"), ("!disabled", "white")],
            relief=[("pressed", "flat"), ("!pressed", "flat")],
        )
        style.configure("Compact.TButton", padding=(9, 5), background=MGA_BLUE, foreground="white", borderwidth=0, focusthickness=0, relief="flat", font=("Segoe UI", 8, "bold"))
        style.configure("Secondary.TButton", padding=(10, 5), background="#e2e8f0", foreground=MGA_BLUE, borderwidth=0, focusthickness=0, relief="flat", font=("Segoe UI", 8, "bold"))
        style.map("Secondary.TButton", background=[("pressed", "#cbd5e1"), ("active", MGA_BLUE_LIGHT), ("!disabled", "#e2e8f0")], foreground=[("!disabled", MGA_BLUE)])
        style.configure("Danger.TButton", padding=(10, 5), background=MGA_RED, foreground="white", borderwidth=0, focusthickness=0, relief="flat", font=("Segoe UI", 8, "bold"))
        style.map("Danger.TButton", background=[("pressed", MGA_RED_DARK), ("active", MGA_RED_DARK), ("!disabled", MGA_RED)], foreground=[("!disabled", "white")])
        style.configure("Header.TButton", padding=(13, 7), background=MGA_SURFACE, foreground=MGA_BLUE, borderwidth=0, focusthickness=0, relief="flat", font=("Segoe UI", 9, "bold"))
        style.map(
            "Header.TButton",
            background=[("pressed", MGA_BLUE_LIGHT), ("active", MGA_BLUE_LIGHT), ("!disabled", MGA_SURFACE)],
            foreground=[("pressed", MGA_BLUE_DARK), ("active", MGA_BLUE_DARK), ("!disabled", MGA_BLUE)],
        )
        style.configure("Shell.TFrame", background=MGA_BG)
        style.configure("HomeHero.TFrame", background=MGA_BLUE_DARK, relief="flat", borderwidth=0)
        style.configure("HomeHero.TLabel", background=MGA_BLUE_DARK, foreground="white")
        style.configure("TNotebook", background=MGA_BG, borderwidth=0, tabmargins=(0, 8, 0, 0))
        style.configure("TNotebook.Tab", padding=(10, 7), background="#dfe7f1", foreground=MGA_BLUE, borderwidth=0, font=("Segoe UI", 8, "bold"))
        style.map(
            "TNotebook.Tab",
            background=[("selected", MGA_SURFACE), ("active", MGA_BLUE_LIGHT), ("!selected", "#dfe7f1")],
            foreground=[("selected", MGA_RED), ("active", MGA_BLUE_DARK), ("!selected", MGA_BLUE)],
        )
        style.configure("Main.TNotebook", background=MGA_BG, borderwidth=0, tabmargins=(0, 0, 0, 0))
        try:
            style.layout("Main.TNotebook.Tab", [])
        except tk.TclError:
            pass
        style.configure(
            "Treeview",
            background=MGA_SURFACE,
            fieldbackground=MGA_SURFACE,
            foreground=MGA_TEXT,
            bordercolor=MGA_BORDER,
            lightcolor=MGA_BORDER,
            darkcolor=MGA_BORDER,
            rowheight=28,
            font=("Segoe UI", 9),
        )
        style.configure("Executive.Treeview", rowheight=30, font=("Segoe UI", 9))
        style.map("Treeview", background=[("selected", MGA_BLUE)], foreground=[("selected", "white")])
        style.configure("Treeview.Heading", background=MGA_BLUE, foreground="white", relief="flat", padding=(6, 6), font=("Segoe UI", 9, "bold"))
        style.map("Treeview.Heading", background=[("active", MGA_TEAL_DARK), ("!active", MGA_BLUE)])
        style.configure("Vertical.TScrollbar", background="#d6dee8", troughcolor=MGA_BG, arrowcolor=MGA_BLUE, bordercolor=MGA_BG)
        style.configure("Horizontal.TScrollbar", background="#d6dee8", troughcolor=MGA_BG, arrowcolor=MGA_BLUE, bordercolor=MGA_BG)

    def create_scrollable_tab(self, padding: int = 12) -> tuple[ttk.Frame, ttk.Frame]:
        container = ttk.Frame(self.tabs)
        canvas = tk.Canvas(container, bg=MGA_BG, bd=0, highlightthickness=0)
        v_scroll = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        h_scroll = ttk.Scrollbar(container, orient=HORIZONTAL, command=canvas.xview)
        body = ttk.Frame(canvas, padding=padding)
        window_id = canvas.create_window((0, 0), window=body, anchor="nw")
        canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        canvas.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        def update_scrollbars() -> None:
            bbox = canvas.bbox("all")
            if not bbox:
                return
            content_width = bbox[2] - bbox[0]
            content_height = bbox[3] - bbox[1]
            if content_height > canvas.winfo_height() + 2:
                v_scroll.grid(row=0, column=1, sticky="ns")
            else:
                v_scroll.grid_remove()
            if content_width > canvas.winfo_width() + 2:
                h_scroll.grid(row=1, column=0, sticky="ew")
            else:
                h_scroll.grid_remove()

        def update_scrollregion(_event=None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))
            required_width = max(body.winfo_reqwidth(), canvas.winfo_width())
            canvas.itemconfigure(window_id, width=required_width)
            update_scrollbars()

        def resize_body(event) -> None:
            required_width = max(body.winfo_reqwidth(), event.width)
            canvas.itemconfigure(window_id, width=required_width)
            canvas.configure(scrollregion=canvas.bbox("all"))
            update_scrollbars()

        def on_mousewheel(event) -> None:
            if event.state & 0x0001:
                canvas.xview_scroll(int(-1 * (event.delta / 120)), "units")
            else:
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def bind_wheel(_event=None) -> None:
            canvas.bind_all("<MouseWheel>", on_mousewheel)

        def unbind_wheel(_event=None) -> None:
            canvas.unbind_all("<MouseWheel>")

        body.bind("<Configure>", update_scrollregion)
        canvas.bind("<Configure>", resize_body)
        container.bind("<Enter>", bind_wheel)
        container.bind("<Leave>", unbind_wheel)
        return container, body

    def load_logo(self):
        logo = resource_path(LOGO_PATH)
        if not logo.exists():
            return None
        image = Image.open(logo)
        image.thumbnail((135, 54), Image.LANCZOS)
        return ImageTk.PhotoImage(image)

    def apply_window_icon(self) -> None:
        icon = resource_path(ICON_PATH)
        if icon.exists():
            try:
                self.iconbitmap(default=str(icon))
            except tk.TclError:
                pass
        logo = resource_path(LOGO_PATH)
        if logo.exists():
            try:
                image = Image.open(logo).resize((64, 64), Image.LANCZOS)
                self.window_icon_image = ImageTk.PhotoImage(image)
                self.iconphoto(True, self.window_icon_image)
            except Exception:
                self.window_icon_image = None

    def polish_plain_widgets(self, widget: tk.Widget | None = None) -> None:
        parent = widget or self
        for child in parent.winfo_children():
            if isinstance(child, tk.Text):
                child.configure(
                    bg=MGA_SURFACE,
                    fg=MGA_TEXT,
                    insertbackground=MGA_BLUE,
                    relief="solid",
                    bd=1,
                    highlightthickness=1,
                    highlightbackground=MGA_BORDER,
                    highlightcolor=MGA_TEAL,
                    padx=6,
                    pady=5,
                )
            elif isinstance(child, tk.Listbox):
                child.configure(
                    bg=MGA_SURFACE,
                    fg=MGA_TEXT,
                    selectbackground=MGA_BLUE,
                    selectforeground="white",
                    relief="solid",
                    bd=1,
                    highlightthickness=1,
                    highlightbackground=MGA_BORDER,
                    highlightcolor=MGA_TEAL,
                    activestyle="none",
                )
            elif isinstance(child, tk.Canvas):
                child.configure(highlightthickness=0)
            self.polish_plain_widgets(child)

    def configure_status_tags(self, tree: ttk.Treeview) -> None:
        tree.tag_configure("row-alt", background=MGA_SURFACE_ALT)
        tree.tag_configure("status-danger", background="#ffe4e6", foreground="#8f1230")
        tree.tag_configure("status-warning", background="#fff7d6", foreground="#7a4a00")
        tree.tag_configure("status-success", background="#dcfce7", foreground="#166534")
        tree.tag_configure("status-info", background="#e8f0ff", foreground=MGA_BLUE)
        tree.tag_configure("status-muted", background="#f1f5f9", foreground=MGA_MUTED)

    def status_tag(self, status: str) -> str:
        text = normalize_meter_type(status)
        if text in {"VENCIDO", "URGENTE", "NO DISPONIBLE", "CANCELADA", "CRITICA"}:
            return "status-danger"
        if text in {"PROXIMO", "PROXIMA", "ABIERTA", "EN PROCESO", "MEDIA", "REVISION"}:
            return "status-warning"
        if text in {"DISPONIBLE", "TERMINADA", "SURTIDA", "AUTORIZADA", "OK"}:
            return "status-success"
        if text in {"PROGRAMADO", "BAJA", "ALMACEN", "REPARACION"}:
            return "status-info"
        return "status-muted"

    def tree_row_tags(self, index: int, status: str | None = None) -> tuple[str, ...]:
        tags = ["row-alt"] if index % 2 else []
        if status is not None:
            tags.append(self.status_tag(status))
        return tuple(tags)

    def mobile_sync_url(self) -> str:
        port = self.mobile_server_port or 8765
        return f"http://{local_ip()}:{port}"

    def start_mobile_sync_server(self, silent: bool = False) -> None:
        if self.mobile_server:
            self.mobile_status_var.set(f"Movil: activo {self.mobile_sync_url()}")
            return
        last_error = ""
        for port in range(8765, 8776):
            try:
                server = ThreadingHTTPServer(("0.0.0.0", port), MobileSyncHandler)
                thread = threading.Thread(target=server.serve_forever, name="MGA-Mobile-Sync", daemon=True)
                thread.start()
                self.mobile_server = server
                self.mobile_server_thread = thread
                self.mobile_server_port = port
                self.mobile_status_var.set(f"Movil: activo {self.mobile_sync_url()}")
                return
            except OSError as exc:
                last_error = str(exc)
        self.mobile_status_var.set("Movil: no disponible")
        if not silent:
            messagebox.showerror(APP_NAME, f"No se pudo iniciar conexion movil:\n{last_error}")

    def stop_mobile_sync_server(self) -> None:
        if not self.mobile_server:
            return
        try:
            self.mobile_server.shutdown()
            self.mobile_server.server_close()
        except Exception:
            pass
        self.mobile_server = None
        self.mobile_server_thread = None
        self.mobile_server_port = None
        self.mobile_status_var.set("Movil: detenido")

    def open_mobile_sync_dialog(self) -> None:
        self.start_mobile_sync_server(silent=True)
        win = tk.Toplevel(self)
        win.title("Conexion movil offline")
        win.geometry("680x320")
        win.configure(bg=MGA_BG)
        win.transient(self)

        body = ttk.Frame(win, padding=16)
        body.pack(fill=BOTH, expand=True)
        ttk.Label(body, text="App movil offline", font=("Segoe UI", 12, "bold")).pack(anchor=W, pady=(0, 8))
        ttk.Label(body, textvariable=self.mobile_status_var, foreground=MGA_BLUE).pack(anchor=W, pady=(0, 8))
        ttk.Label(
            body,
            text=(
                "Abre el APK en el celular conectado al mismo WiFi. La app buscara este programa automaticamente. "
                "Si la red bloquea la busqueda, usa esta URL como respaldo:"
            ),
            wraplength=620,
        ).pack(anchor=W, pady=(0, 8))
        url_var = tk.StringVar(value=self.mobile_sync_url())
        ttk.Entry(body, textvariable=url_var, width=80).pack(fill=X, pady=(0, 12))
        ttk.Label(
            body,
            text=f"Evidencias fotograficas: {mobile_evidence_dir()}",
            foreground=MGA_MUTED,
            wraplength=620,
        ).pack(anchor=W, pady=(0, 12))
        buttons = ttk.Frame(body)
        buttons.pack(fill=X, side="bottom")
        ttk.Button(buttons, text="Reiniciar conexion", command=lambda: restart()).pack(side=LEFT, padx=(0, 8))
        ttk.Button(buttons, text="Abrir evidencias", command=lambda: os.startfile(str(mobile_evidence_dir()))).pack(side=LEFT, padx=(0, 8))
        ttk.Button(buttons, text="Cerrar", command=win.destroy).pack(side=RIGHT)

        def restart() -> None:
            self.stop_mobile_sync_server()
            self.start_mobile_sync_server(silent=False)
            url_var.set(self.mobile_sync_url())

    def cloud_base_url(self) -> str:
        return load_app_config().get("cloud_url", "").strip().rstrip("/")

    def cloud_headers(self) -> dict[str, str]:
        headers = {"Accept": "application/json"}
        api_key = load_app_config().get("cloud_api_key", "").strip()
        if api_key:
            headers["X-MGA-API-Key"] = api_key
        return headers

    def cloud_request_json_for(
        self,
        base_url: str,
        path: str,
        headers: dict[str, str],
        method: str = "GET",
        payload: dict | None = None,
        timeout: int = 25,
    ) -> dict:
        data = None
        request_headers = dict(headers)
        if payload is not None:
            data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            request_headers["Content-Type"] = "application/json; charset=utf-8"
        request = Request(f"{base_url}{path}", data=data, headers=request_headers, method=method)
        with urlopen(request, timeout=timeout) as response:
            return json.loads(response.read().decode("utf-8"))

    def cloud_request_json(self, path: str, method: str = "GET", payload: dict | None = None, timeout: int = 45) -> dict:
        base_url = self.cloud_base_url()
        if not base_url:
            raise ValueError("Configura primero la URL de Render en Red.")
        return self.cloud_request_json_for(base_url, path, self.cloud_headers(), method=method, payload=payload, timeout=timeout)

    def publish_cloud_catalog(self, silent: bool = False) -> bool:
        try:
            catalog = build_mobile_catalog(self.repo)
            stats = mobile_catalog_stats(catalog)
            result = self.cloud_request_json("/api/catalog", method="POST", payload=catalog)
            count = int(result.get("equipment") or stats["equipment"])
            self.cloud_status_var.set(
                f"Nube: catalogo publicado ({count} equipos, {stats['filters']} filtros, {stats['shortages']} faltantes)"
            )
            if not silent:
                messagebox.showinfo(
                    APP_NAME,
                    "Catalogo publicado en la nube.\n"
                    f"Equipos: {count}\n"
                    f"Filtros/refacciones: {stats['filters']}\n"
                    f"Faltantes: {stats['shortages']}\n"
                    f"Sin inventario: {stats['unknown_inventory']}",
                )
            return True
        except Exception as exc:
            self.cloud_status_var.set("Nube: error al publicar")
            if not silent:
                messagebox.showerror(APP_NAME, f"No se pudo publicar el catalogo en la nube:\n{exc}")
            return False

    def publish_cloud_catalog_async(self) -> None:
        self.cloud_sync_async(sync_catalog=True, sync_captures=False, silent=True)

    def sync_cloud_captures(self, silent: bool = False) -> bool:
        try:
            result = self.cloud_request_json("/api/desktop/pending?limit=200")
            rows = result.get("records") or []
            if not isinstance(rows, list):
                raise ValueError("La nube no regreso una lista valida de capturas.")
            imported = 0
            skipped = 0
            errors = 0
            ack_ids = []
            for row in rows:
                try:
                    payload = row.get("payload") or {}
                    if not isinstance(payload, dict):
                        raise ValueError("Captura cloud invalida.")
                    payload["photos"] = []
                    source_device = str(row.get("source_device") or "")
                    user_name = str(row.get("user_name") or payload.get("user_name") or "")
                    capture_id, was_created = self.repo.save_mobile_capture(payload, source_device=source_device, user_name=user_name)
                    if was_created:
                        imported += 1
                        mobile_id = str(payload.get("mobile_id") or row.get("mobile_id") or "")
                        for photo in row.get("photos") or []:
                            path, captured_at, mime_type = save_mobile_evidence_file(capture_id, mobile_id, photo)
                            self.repo.add_capture_evidence(
                                capture_id,
                                path,
                                file_name=path.name,
                                mime_type=mime_type,
                                captured_at=captured_at,
                            )
                    else:
                        skipped += 1
                    cloud_id = row.get("id")
                    if cloud_id is not None:
                        ack_ids.append(cloud_id)
                except Exception:
                    errors += 1
            if ack_ids:
                self.cloud_request_json("/api/desktop/ack", method="POST", payload={"ids": ack_ids}, timeout=30)
            self.cloud_status_var.set(f"Nube: {imported} importadas, {skipped} repetidas, {errors} errores")
            if imported:
                self.refresh_all()
            if not silent:
                messagebox.showinfo(
                    APP_NAME,
                    f"Sincronizacion cloud terminada.\n\nImportadas: {imported}\nRepetidas: {skipped}\nErrores: {errors}",
                )
            return errors == 0
        except Exception as exc:
            self.cloud_status_var.set("Nube: sin conexion")
            if not silent:
                messagebox.showerror(APP_NAME, f"No se pudo sincronizar con la nube:\n{exc}")
            return False

    def auto_cloud_sync(self) -> None:
        if not self.cloud_base_url():
            return
        self.cloud_sync_async(sync_catalog=True, sync_captures=True, silent=True)

    def cloud_sync_async(self, sync_catalog: bool = True, sync_captures: bool = True, silent: bool = False) -> None:
        base_url = self.cloud_base_url()
        if not base_url:
            if not silent:
                messagebox.showwarning(APP_NAME, "Configura primero la URL de Render en Red.")
            return
        if self.cloud_sync_running:
            if not silent:
                messagebox.showinfo(APP_NAME, "Ya hay una sincronizacion de nube en proceso.")
            return
        headers = self.cloud_headers()
        repo_path = self.repo.path
        self.cloud_sync_running = True
        if sync_catalog and sync_captures:
            self.cloud_status_var.set("Nube: sincronizando...")
        elif sync_catalog:
            self.cloud_status_var.set("Nube: publicando catalogo...")
        else:
            self.cloud_status_var.set("Nube: importando capturas...")

        def worker() -> None:
            repo = None
            result = {
                "ok": True,
                "status": "",
                "message": "",
                "error": "",
                "refresh": False,
            }
            try:
                repo = Repository(repo_path)
                catalog_status = ""
                if sync_catalog:
                    catalog = build_mobile_catalog(repo)
                    stats = mobile_catalog_stats(catalog)
                    response = self.cloud_request_json_for(base_url, "/api/catalog", headers, method="POST", payload=catalog, timeout=25)
                    count = int(response.get("equipment") or stats["equipment"])
                    catalog_status = f"catalogo publicado ({count} equipos, {stats['filters']} filtros, {stats['shortages']} faltantes)"

                imported = skipped = errors = 0
                if sync_captures:
                    pending = self.cloud_request_json_for(base_url, "/api/desktop/pending?limit=200", headers, timeout=25)
                    rows = pending.get("records") or []
                    if not isinstance(rows, list):
                        raise ValueError("La nube no regreso una lista valida de capturas.")
                    ack_ids = []
                    for row in rows:
                        try:
                            payload = row.get("payload") or {}
                            if not isinstance(payload, dict):
                                raise ValueError("Captura cloud invalida.")
                            payload["photos"] = []
                            source_device = str(row.get("source_device") or "")
                            user_name = str(row.get("user_name") or payload.get("user_name") or "")
                            capture_id, was_created = repo.save_mobile_capture(payload, source_device=source_device, user_name=user_name)
                            if was_created:
                                imported += 1
                                mobile_id = str(payload.get("mobile_id") or row.get("mobile_id") or "")
                                for photo in row.get("photos") or []:
                                    path, captured_at, mime_type = save_mobile_evidence_file(capture_id, mobile_id, photo)
                                    repo.add_capture_evidence(
                                        capture_id,
                                        path,
                                        file_name=path.name,
                                        mime_type=mime_type,
                                        captured_at=captured_at,
                                    )
                            else:
                                skipped += 1
                            cloud_id = row.get("id")
                            if cloud_id is not None:
                                ack_ids.append(cloud_id)
                        except Exception:
                            errors += 1
                    if ack_ids:
                        self.cloud_request_json_for(base_url, "/api/desktop/ack", headers, method="POST", payload={"ids": ack_ids}, timeout=20)
                    result["refresh"] = imported > 0

                if sync_catalog and sync_captures:
                    result["status"] = f"Nube: {catalog_status}; {imported} importadas, {skipped} repetidas, {errors} errores"
                    result["message"] = (
                        "Sincronizacion cloud terminada.\n\n"
                        f"Catalogo: {catalog_status}\n"
                        f"Importadas: {imported}\nRepetidas: {skipped}\nErrores: {errors}\n\n"
                        "Las capturas quedan alojadas en Render y se marcan como importadas."
                    )
                elif sync_catalog:
                    result["status"] = f"Nube: {catalog_status}"
                    result["message"] = f"Catalogo publicado en la nube.\n\n{catalog_status}"
                else:
                    result["status"] = f"Nube: {imported} importadas, {skipped} repetidas, {errors} errores"
                    result["message"] = (
                        "Sincronizacion cloud terminada.\n\n"
                        f"Importadas: {imported}\nRepetidas: {skipped}\nErrores: {errors}\n\n"
                        "Las capturas quedan alojadas en Render y se marcan como importadas."
                    )
            except Exception as exc:
                result["ok"] = False
                result["status"] = "Nube: sin conexion"
                result["error"] = str(exc)
            finally:
                if repo is not None:
                    repo.close()

            def finish() -> None:
                self.cloud_sync_running = False
                self.cloud_status_var.set(str(result["status"]))
                if result["refresh"]:
                    self.refresh_all()
                if not silent:
                    if result["ok"]:
                        messagebox.showinfo(APP_NAME, str(result["message"]))
                    else:
                        messagebox.showerror(APP_NAME, f"No se pudo sincronizar con la nube:\n{result['error']}")

            self.after(0, finish)

        threading.Thread(target=worker, name="MGA-Cloud-Sync", daemon=True).start()

    def cloud_stats_async(self) -> None:
        base_url = self.cloud_base_url()
        if not base_url:
            messagebox.showwarning(APP_NAME, "Configura primero la URL de Render en Red.")
            return
        headers = self.cloud_headers()
        self.cloud_status_var.set("Nube: consultando Render...")

        def worker() -> None:
            result = {"ok": True, "payload": None, "error": ""}
            try:
                result["payload"] = self.cloud_request_json_for(base_url, "/api/stats", headers, timeout=20)
            except Exception as exc:
                result["ok"] = False
                result["error"] = str(exc)

            def finish() -> None:
                if not result["ok"]:
                    self.cloud_status_var.set("Nube: no se pudo consultar")
                    messagebox.showerror(APP_NAME, f"No se pudo consultar Render:\n{result['error']}")
                    return
                payload = result["payload"] if isinstance(result["payload"], dict) else {}
                captures = payload.get("captures") if isinstance(payload.get("captures"), dict) else {}
                database = payload.get("database") if isinstance(payload.get("database"), dict) else {}
                total = int(captures.get("total") or 0)
                pending = int(captures.get("pending") or 0)
                imported = int(captures.get("imported") or 0)
                photos = int(captures.get("photos") or 0)
                engine = str(database.get("engine") or "desconocida")
                persistent = "SI" if database.get("persistent") else "NO"
                self.cloud_status_var.set(f"Nube: {pending} pendiente(s), {imported} importada(s), {total} alojada(s)")
                messagebox.showinfo(
                    APP_NAME,
                    "Estado de Render:\n\n"
                    f"Capturas alojadas: {total}\n"
                    f"Pendientes por importar: {pending}\n"
                    f"Ya importadas a PC: {imported}\n"
                    f"Evidencias/fotos: {photos}\n"
                    f"Base de datos: {engine}\n"
                    f"Persistente: {persistent}",
                )

            self.after(0, finish)

        threading.Thread(target=worker, name="MGA-Cloud-Stats", daemon=True).start()

    def open_cloud_sync_dialog(self) -> None:
        win = tk.Toplevel(self)
        win.title("Sincronizacion cloud")
        win.geometry("680x300")
        win.configure(bg=MGA_BG)
        win.transient(self)

        body = ttk.Frame(win, padding=16)
        body.pack(fill=BOTH, expand=True)
        ttk.Label(body, text="Nube MGA", font=("Segoe UI", 12, "bold")).pack(anchor=W, pady=(0, 8))
        ttk.Label(body, textvariable=self.cloud_status_var, foreground=MGA_BLUE).pack(anchor=W, pady=(0, 8))
        ttk.Label(
            body,
            text=(
                "La nube recibe capturas del APK aunque no este abierta la PC. "
                "Cuando este programa tenga internet, importa esas capturas a la bitacora local. "
                "Tambien publica equipos, filtros, existencias y faltantes para consulta offline en el APK."
            ),
            wraplength=620,
        ).pack(anchor=W, pady=(0, 10))
        ttk.Label(body, text=f"URL configurada: {self.cloud_base_url() or 'sin configurar'}", foreground=MGA_MUTED).pack(anchor=W, pady=(0, 10))
        buttons = ttk.Frame(body)
        buttons.pack(fill=X, side="bottom")
        ttk.Button(buttons, text="Publicar catalogo", command=lambda: self.cloud_sync_async(sync_catalog=True, sync_captures=False, silent=False)).pack(side=LEFT, padx=(0, 8))
        ttk.Button(buttons, text="Importar capturas", command=lambda: self.cloud_sync_async(sync_catalog=False, sync_captures=True, silent=False)).pack(side=LEFT, padx=(0, 8))
        ttk.Button(buttons, text="Ver Render", command=self.cloud_stats_async).pack(side=LEFT, padx=(0, 8))
        ttk.Button(buttons, text="Configurar", command=lambda: (win.destroy(), self.open_network_settings())).pack(side=LEFT, padx=(0, 8))
        ttk.Button(buttons, text="Cerrar", command=win.destroy).pack(side=RIGHT)

    def quit_program(self) -> None:
        if messagebox.askyesno(APP_NAME, "Deseas salir del programa?"):
            try:
                create_database_backup(self.repo, "cierre")
            except Exception:
                pass
            self.stop_mobile_sync_server()
            self.destroy()

    def open_network_settings(self) -> None:
        config = load_app_config()
        win = tk.Toplevel(self)
        win.title("Configuracion de red y actualizaciones")
        win.geometry("780x500")
        win.configure(bg=MGA_BG)
        win.transient(self)
        win.grab_set()

        db_var = tk.StringVar(value=config.get("db_path", str(db_path())))
        update_var = tk.StringVar(value=config.get("update_manifest", ""))
        cloud_url_var = tk.StringVar(value=config.get("cloud_url", ""))
        cloud_api_key_var = tk.StringVar(value=config.get("cloud_api_key", ""))

        body = ttk.Frame(win, padding=16)
        body.pack(fill=BOTH, expand=True)
        ttk.Label(body, text=f"Version instalada: {APP_VERSION}", font=("Segoe UI", 11, "bold")).grid(row=0, column=0, columnspan=3, sticky=W, pady=(0, 12))
        ttk.Label(body, text="Base de datos").grid(row=1, column=0, sticky=W, pady=5)
        ttk.Entry(body, textvariable=db_var, width=82).grid(row=1, column=1, sticky="ew", padx=(8, 6), pady=5)
        ttk.Button(body, text="Buscar", command=lambda: choose_db()).grid(row=1, column=2, sticky=W, pady=5)
        ttk.Label(
            body,
            text="Para compartir en red usa una ruta UNC, por ejemplo: \\\\SERVIDOR\\MGA_Mantenimiento\\mga_mantenimiento.db",
            foreground=MGA_MUTED,
        ).grid(row=2, column=1, columnspan=2, sticky=W, pady=(0, 10))

        ttk.Label(body, text="Manifiesto de actualizacion").grid(row=3, column=0, sticky=W, pady=5)
        ttk.Entry(body, textvariable=update_var, width=82).grid(row=3, column=1, sticky="ew", padx=(8, 6), pady=5)
        ttk.Button(body, text="Buscar", command=lambda: choose_manifest()).grid(row=3, column=2, sticky=W, pady=5)
        ttk.Label(
            body,
            text="Puede ser una URL o un archivo compartido version.json en la red.",
            foreground=MGA_MUTED,
        ).grid(row=4, column=1, columnspan=2, sticky=W, pady=(0, 10))

        ttk.Label(body, text="URL cloud Render").grid(row=5, column=0, sticky=W, pady=5)
        ttk.Entry(body, textvariable=cloud_url_var, width=82).grid(row=5, column=1, sticky="ew", padx=(8, 6), pady=5)
        ttk.Button(body, text="Probar", command=lambda: test_cloud()).grid(row=5, column=2, sticky=W, pady=5)
        ttk.Label(
            body,
            text="Ejemplo: https://mga-cloud-sync.onrender.com. El APK usara esta nube sin mostrar servidor.",
            foreground=MGA_MUTED,
        ).grid(row=6, column=1, columnspan=2, sticky=W, pady=(0, 10))

        ttk.Label(body, text="API key cloud").grid(row=7, column=0, sticky=W, pady=5)
        ttk.Entry(body, textvariable=cloud_api_key_var, width=82, show="*").grid(row=7, column=1, sticky="ew", padx=(8, 6), pady=5)
        ttk.Label(
            body,
            text="Debe coincidir con MGA_API_KEY en Render. Puedes dejarlo vacio si no configuras llave.",
            foreground=MGA_MUTED,
        ).grid(row=8, column=1, columnspan=2, sticky=W, pady=(0, 10))

        ttk.Label(body, text=f"Archivo de configuracion: {app_config_path()}", foreground=MGA_MUTED).grid(row=9, column=0, columnspan=3, sticky=W, pady=(8, 16))
        buttons = ttk.Frame(body)
        buttons.grid(row=10, column=0, columnspan=3, sticky="e")
        ttk.Button(buttons, text="Probar actualizacion", command=lambda: self.check_for_updates_dialog(update_var.get())).pack(side=LEFT, padx=(0, 8))
        ttk.Button(buttons, text="Guardar", command=lambda: save_settings()).pack(side=LEFT, padx=(0, 8))
        ttk.Button(buttons, text="Cerrar", command=win.destroy).pack(side=LEFT)
        body.columnconfigure(1, weight=1)

        def choose_db() -> None:
            selected = filedialog.asksaveasfilename(
                parent=win,
                title="Selecciona o crea la base compartida",
                defaultextension=".db",
                filetypes=[("SQLite", "*.db"), ("Todos", "*.*")],
                initialfile=DB_NAME,
            )
            if selected:
                db_var.set(selected)

        def choose_manifest() -> None:
            selected = filedialog.askopenfilename(
                parent=win,
                title="Selecciona version.json",
                filetypes=[("JSON", "*.json"), ("Todos", "*.*")],
            )
            if selected:
                update_var.set(selected)

        def test_cloud() -> None:
            base_url = cloud_url_var.get().strip().rstrip("/")
            api_key = cloud_api_key_var.get().strip()
            if not base_url:
                messagebox.showwarning(APP_NAME, "Captura primero la URL cloud Render.", parent=win)
                return
            headers = {"Accept": "application/json"}
            if api_key:
                headers["X-MGA-API-Key"] = api_key

            def worker() -> None:
                result = {"ok": True, "payload": None, "error": ""}
                try:
                    result["payload"] = self.cloud_request_json_for(base_url, "/health", headers, timeout=15)
                except Exception as exc:
                    result["ok"] = False
                    result["error"] = str(exc)

                def finish() -> None:
                    if result["ok"] and isinstance(result["payload"], dict) and result["payload"].get("ok"):
                        messagebox.showinfo(APP_NAME, "Conexion cloud correcta.", parent=win)
                    elif result["ok"]:
                        messagebox.showwarning(APP_NAME, f"Respuesta cloud inesperada:\n{result['payload']}", parent=win)
                    else:
                        messagebox.showerror(APP_NAME, f"No se pudo conectar a la nube:\n{result['error']}", parent=win)

                self.after(0, finish)

            threading.Thread(target=worker, name="MGA-Cloud-Test", daemon=True).start()

        def save_settings() -> None:
            new_db = Path(db_var.get().strip())
            current_db = self.repo.path
            if new_db and not new_db.exists():
                try:
                    new_db.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(current_db, new_db)
                except Exception as exc:
                    messagebox.showerror(APP_NAME, f"No se pudo crear/copiar la base compartida:\n{exc}", parent=win)
                    return
            save_app_config(
                {
                    "db_path": str(new_db),
                    "update_manifest": update_var.get().strip(),
                    "cloud_url": cloud_url_var.get().strip().rstrip("/"),
                    "cloud_api_key": cloud_api_key_var.get().strip(),
                }
            )
            messagebox.showinfo(
                APP_NAME,
                "Configuracion guardada.\n\nCierra y vuelve a abrir el programa para usar una nueva base de datos. "
                "Para actualizar el APK con URL cloud, genera nuevamente el APK.",
                parent=win,
            )

    def auto_check_for_updates(self) -> None:
        location = load_app_config().get("update_manifest", "").strip()
        if location:
            self.check_for_updates_dialog(location, silent=True)

    def check_for_updates_dialog(self, manifest_location: str | None = None, silent: bool = False) -> None:
        config = load_app_config()
        location = (manifest_location if manifest_location is not None else config.get("update_manifest", "")).strip()
        if not location:
            if not silent:
                messagebox.showerror(APP_NAME, "Configura primero la ruta o URL del manifiesto de actualizacion.")
            return
        if self.update_check_running:
            if not silent:
                messagebox.showinfo(APP_NAME, "Ya hay una revision de actualizacion en proceso.")
            return
        self.update_check_running = True

        def worker() -> None:
            result = {"ok": True, "manifest": None, "base": "", "error": ""}
            try:
                manifest, base = load_update_manifest(location)
                result["manifest"] = manifest
                result["base"] = base
            except Exception as exc:
                result["ok"] = False
                result["error"] = str(exc)

            self.after(0, lambda value=result: self.finish_update_check(value, silent))

        threading.Thread(target=worker, name="MGA-Update-Check", daemon=True).start()

    def finish_update_check(self, result: dict, silent: bool = False) -> None:
        self.update_check_running = False
        if not result.get("ok"):
            if not silent:
                messagebox.showerror(APP_NAME, f"No se pudo revisar o aplicar la actualizacion:\n{result.get('error', '')}")
            return
        try:
            manifest = result.get("manifest") or {}
            base = str(result.get("base") or "")
            new_version = str(manifest.get("version", "")).strip()
            if not new_version:
                raise ValueError("El manifiesto no contiene la clave 'version'.")
            if version_tuple(new_version) <= version_tuple(APP_VERSION):
                if not silent:
                    messagebox.showinfo(APP_NAME, f"El programa ya esta actualizado.\nVersion instalada: {APP_VERSION}")
                return
            notes = str(manifest.get("notes", "")).strip()
            installer_ref = str(manifest.get("installer_url") or manifest.get("url") or "").strip()
            if not installer_ref:
                raise ValueError("El manifiesto no contiene 'installer_url'.")
            prompt = f"Hay una actualizacion disponible.\n\nActual: {APP_VERSION}\nNueva: {new_version}"
            if notes:
                prompt += f"\n\nNotas:\n{notes}"
            prompt += "\n\nDeseas descargar y ejecutar el instalador?"
            if silent:
                prompt = "Actualizacion automatica disponible.\n\n" + prompt
            if not messagebox.askyesno(APP_NAME, prompt):
                return
            installer_source = resolve_update_source(installer_ref, base)
            self.download_update_installer_async(installer_source)
        except Exception as exc:
            if not silent:
                messagebox.showerror(APP_NAME, f"No se pudo revisar o aplicar la actualizacion:\n{exc}")

    def download_update_installer_async(self, installer_source: str) -> None:
        def worker() -> None:
            result = {"ok": True, "path": None, "error": ""}
            try:
                result["path"] = download_update_installer(installer_source)
            except Exception as exc:
                result["ok"] = False
                result["error"] = str(exc)

            self.after(0, lambda value=result: self.finish_update_download(value))

        threading.Thread(target=worker, name="MGA-Update-Download", daemon=True).start()

    def finish_update_download(self, result: dict) -> None:
        if not result.get("ok"):
            messagebox.showerror(APP_NAME, f"No se pudo descargar la actualizacion:\n{result.get('error', '')}")
            return
        installer_path = Path(result["path"])
        messagebox.showinfo(APP_NAME, f"Instalador descargado:\n{installer_path}\n\nEl programa se cerrara para ejecutar la actualizacion.")
        subprocess.Popen([str(installer_path)], shell=False)
        self.destroy()

    def build_dashboard(self) -> None:
        filters = ttk.Frame(self.dashboard_tab)
        filters.pack(fill=X)
        start, end = month_bounds()
        self.start_var = tk.StringVar(value=start)
        self.end_var = tk.StringVar(value=end)
        ttk.Label(filters, text="Desde").pack(side=LEFT)
        ttk.Entry(filters, textvariable=self.start_var, width=12).pack(side=LEFT, padx=(4, 12))
        ttk.Label(filters, text="Hasta").pack(side=LEFT)
        ttk.Entry(filters, textvariable=self.end_var, width=12).pack(side=LEFT, padx=(4, 12))
        ttk.Button(filters, text="Actualizar", style="Compact.TButton", command=self.refresh_dashboard).pack(side=LEFT)
        ttk.Button(filters, text="Editar captura", style="Secondary.TButton", command=self.edit_selected_dashboard_capture).pack(side=LEFT, padx=(8, 0))
        ttk.Button(filters, text="Eliminar captura", style="Danger.TButton", command=self.delete_selected_dashboard_capture).pack(side=LEFT, padx=(8, 0))

        self.kpi_frame = ttk.Frame(self.dashboard_tab)
        self.kpi_frame.pack(fill=X, pady=12)
        self.kpi_vars = {}
        metric_labels = [
            "Disponibilidad",
            "Utilizacion",
            "TMEF / MTBF",
            "TMPR / MTTR",
            "Cumplimiento PM",
            "Cumpl. plan",
            "Horas trabajadas",
            "Horas MP",
            "Horas MC",
            "Aceite L",
        ]
        for idx, label in enumerate(metric_labels):
            box = ttk.Frame(self.kpi_frame, style="Card.TFrame", padding=10)
            box.grid(row=idx // 4, column=idx % 4, padx=6, pady=6, sticky="ew")
            tk.Frame(box, bg=MGA_TEAL if idx < 4 else MGA_BLUE, height=3, bd=0).pack(fill=X, pady=(0, 7))
            ttk.Label(box, text=label, style="MetricTitle.TLabel").pack(anchor=W)
            var = tk.StringVar(value="0")
            ttk.Label(box, textvariable=var, style="MetricValue.TLabel").pack(anchor=W, pady=(4, 0))
            self.kpi_vars[label] = var
        for c in range(4):
            self.kpi_frame.columnconfigure(c, weight=1)

        alert_box = ttk.LabelFrame(self.dashboard_tab, text="Alertas y revision rapida", padding=8)
        alert_box.pack(fill=X, pady=(0, 10))
        alert_actions = ttk.Frame(alert_box)
        alert_actions.pack(fill=X, pady=(0, 6))
        self.alert_summary_var = tk.StringVar(value="Sin revisar")
        ttk.Label(alert_actions, textvariable=self.alert_summary_var, font=("Segoe UI", 9, "bold")).pack(side=LEFT)
        ttk.Button(alert_actions, text="Atender alerta", style="Compact.TButton", command=self.open_selected_alert_target).pack(side=RIGHT, padx=(8, 0))
        ttk.Button(alert_actions, text="Revisar inconsistencias", style="Secondary.TButton", command=self.review_inconsistencies).pack(side=RIGHT, padx=(8, 0))
        ttk.Button(alert_actions, text="Crear respaldo", style="Secondary.TButton", command=self.create_manual_backup).pack(side=RIGHT)
        backup_actions = ttk.Frame(alert_box)
        backup_actions.pack(fill=X, pady=(0, 6))
        self.inconsistency_status_var = tk.StringVar(value="Revision pendiente.")
        self.backup_status_var.set(self.backup_status_text())
        ttk.Label(backup_actions, textvariable=self.inconsistency_status_var, foreground=MGA_MUTED).pack(side=LEFT)
        ttk.Button(backup_actions, text="Exportar revision Excel", style="Secondary.TButton", command=self.export_inconsistency_report_excel_to_folder).pack(side=RIGHT, padx=(8, 0))
        ttk.Button(backup_actions, text="Abrir respaldos", style="Secondary.TButton", command=self.open_backup_folder).pack(side=RIGHT)
        ttk.Button(backup_actions, text="Restaurar respaldo", style="Danger.TButton", command=self.restore_backup_dialog).pack(side=RIGHT, padx=(8, 0))
        ttk.Label(alert_box, textvariable=self.backup_status_var, foreground=MGA_MUTED).pack(anchor=W, pady=(0, 6))
        alert_columns = ("nivel", "modulo", "detalle", "accion")
        self.alert_tree = ttk.Treeview(alert_box, columns=alert_columns, show="headings", height=5)
        alert_heads = ["Nivel", "Modulo", "Detalle", "Accion sugerida"]
        alert_widths = [80, 130, 430, 360]
        for col, head, width in zip(alert_columns, alert_heads, alert_widths):
            self.alert_tree.heading(col, text=head)
            self.alert_tree.column(col, width=width, anchor=W)
        self.alert_tree.tag_configure("ALTA", background="#ffe4e6", foreground="#8f1230")
        self.alert_tree.tag_configure("MEDIA", background="#fff7d6", foreground="#7a4a00")
        self.alert_tree.tag_configure("BAJA", background="#e8f0ff", foreground=MGA_BLUE)
        self.alert_tree.tag_configure("OK", background="#dcfce7", foreground="#166534")
        self.alert_tree.pack(fill=X)
        self.alert_tree.bind("<Double-1>", lambda _e: self.open_selected_alert_target())

        columns = ("fecha", "turno", "equipo", "desc", "comp", "hf", "trab", "mp", "mc", "fallas", "obs")
        self.capture_tree = ttk.Treeview(self.dashboard_tab, columns=columns, show="headings", height=15)
        headings = ["Fecha", "Turno", "Equipo", "Descripcion", "Componente", "HF", "Hrs Trab", "MP", "MC", "Falla", "Observaciones"]
        widths = [90, 80, 90, 170, 120, 80, 80, 70, 70, 180, 280]
        for col, head, width in zip(columns, headings, widths):
            self.capture_tree.heading(col, text=head)
            self.capture_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.capture_tree)
        self.capture_tree.pack(fill=BOTH, expand=True)
        self.capture_tree.bind("<Double-1>", lambda _e: self.edit_selected_dashboard_capture())

    def build_kpi_format(self) -> None:
        controls = ttk.Frame(self.kpi_format_tab)
        controls.pack(fill=X, pady=(0, 8))
        start, end = month_bounds()
        self.kpi_format_group = tk.StringVar(value="Equipos de Barrenacion")
        self.kpi_format_start = tk.StringVar(value=start)
        self.kpi_format_end = tk.StringVar(value=end)
        ttk.Label(controls, text="Grupo").pack(side=LEFT)
        ttk.Combobox(
            controls,
            textvariable=self.kpi_format_group,
            state="readonly",
            width=26,
            values=KPI_FORMAT_GROUPS,
        ).pack(side=LEFT, padx=(4, 12))
        ttk.Label(controls, text="Desde").pack(side=LEFT)
        ttk.Entry(controls, textvariable=self.kpi_format_start, width=12).pack(side=LEFT, padx=(4, 12))
        ttk.Label(controls, text="Hasta").pack(side=LEFT)
        ttk.Entry(controls, textvariable=self.kpi_format_end, width=12).pack(side=LEFT, padx=(4, 12))
        ttk.Button(controls, text="Actualizar formato", command=self.refresh_kpi_format).pack(side=LEFT)
        ttk.Button(controls, text="Exportar KPI PDF", command=self.export_kpi_format_pdf_dialog).pack(side=LEFT, padx=(8, 0))

        frame = ttk.Frame(self.kpi_format_tab)
        frame.pack(fill=BOTH, expand=True)
        self.kpi_canvas = tk.Canvas(frame, bg="#efefef", width=1360, height=760, highlightthickness=0)
        h_scroll = ttk.Scrollbar(frame, orient=HORIZONTAL, command=self.kpi_canvas.xview)
        v_scroll = ttk.Scrollbar(frame, orient="vertical", command=self.kpi_canvas.yview)
        self.kpi_canvas.configure(xscrollcommand=h_scroll.set, yscrollcommand=v_scroll.set)
        self.kpi_canvas.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

    def build_capture(self) -> None:
        form = ttk.Frame(self.capture_tab)
        form.pack(fill=X)
        self.capture_vars = {
            "work_date": tk.StringVar(value=today_iso()),
            "shift": tk.StringVar(value="Turno 1"),
            "equipment": tk.StringVar(),
            "component": tk.StringVar(),
            "hi": tk.StringVar(),
            "hf": tk.StringVar(),
            "worked_hours": tk.StringVar(),
            "mp_hours": tk.StringVar(value="0"),
            "mc_hours": tk.StringVar(value="0"),
            "standby_hours": tk.StringVar(value="0"),
            "stops": tk.StringVar(value="0"),
            "oil_liters": tk.StringVar(value="0"),
            **{column: tk.StringVar(value="0") for column in OIL_DB_COLUMNS},
            "status": tk.StringVar(value="Disponible"),
            "fault": tk.StringVar(),
            "wear": tk.StringVar(),
        }
        self.capture_last_auto_worked = ""
        self.capture_updating_worked = False
        self.capture_vars["hi"].trace_add("write", lambda *_args: self.update_capture_worked_hours())
        self.capture_vars["hf"].trace_add("write", lambda *_args: self.update_capture_worked_hours())
        self.equipment_combo = None
        self.component_combo = None
        self.capture_date_combo = None
        self.capture_last_auto_hi = ""

        general = ttk.LabelFrame(form, text="Datos generales", padding=10)
        general.pack(fill=X, pady=(0, 8))
        meters = ttk.LabelFrame(form, text="Horometros, tiempos y estado", padding=10)
        meters.pack(fill=X, pady=(0, 8))

        def add_field(parent, label: str, key: str, row: int, col: int, width: int = 24) -> None:
            ttk.Label(parent, text=label, style="SectionTitle.TLabel").grid(row=row, column=col, sticky=W, padx=(0, 6), pady=5)
            if key == "work_date":
                widget = ttk.Combobox(
                    parent,
                    textvariable=self.capture_vars[key],
                    state="readonly",
                    values=self.capture_date_values(),
                    width=width,
                )
                widget.bind("<<ComboboxSelected>>", lambda _e: self.autofill_capture_hi())
                widget.bind("<Button-1>", lambda _e: self.refresh_capture_date_combo())
                self.capture_date_combo = widget
            elif key == "equipment":
                widget = ttk.Combobox(parent, textvariable=self.capture_vars[key], state="readonly", width=width)
                widget.bind("<<ComboboxSelected>>", lambda _e: self.refresh_component_combo())
                self.equipment_combo = widget
            elif key == "component":
                widget = ttk.Combobox(parent, textvariable=self.capture_vars[key], state="readonly", width=width)
                self.component_combo = widget
            elif key == "shift":
                widget = ttk.Combobox(parent, textvariable=self.capture_vars[key], state="readonly", values=CAPTURE_SHIFTS, width=width)
                widget.bind("<<ComboboxSelected>>", lambda _e: self.autofill_capture_hi())
            elif key == "status":
                widget = ttk.Combobox(parent, textvariable=self.capture_vars[key], values=["Disponible", "No Disponible", "Stand By"], width=width)
            else:
                widget = ttk.Entry(parent, textvariable=self.capture_vars[key], width=width + 2)
            widget.grid(row=row, column=col + 1, sticky="ew", padx=(0, 16), pady=5)
            if key == "component":
                widget.bind("<<ComboboxSelected>>", lambda _e: self.autofill_capture_hi())

        add_field(general, "Fecha", "work_date", 0, 0)
        add_field(general, "Turno", "shift", 0, 2, width=16)
        add_field(general, "Equipo", "equipment", 0, 4, width=30)
        add_field(general, "Componente", "component", 1, 0, width=30)
        for c in range(6):
            general.columnconfigure(c, weight=1 if c in (1, 3, 5) else 0)

        add_field(meters, "HI", "hi", 0, 0)
        add_field(meters, "HF", "hf", 0, 2)
        add_field(meters, "Hrs trabajadas", "worked_hours", 0, 4)
        add_field(meters, "Hrs MP", "mp_hours", 1, 0)
        add_field(meters, "Hrs MC", "mc_hours", 1, 2)
        add_field(meters, "Stand By", "standby_hours", 1, 4)
        add_field(meters, "Paradas", "stops", 2, 0)
        add_field(meters, "Aceite L", "oil_liters", 2, 2)
        add_field(meters, "Estatus", "status", 2, 4)
        add_field(meters, "Falla", "fault", 3, 0)
        add_field(meters, "Desgaste", "wear", 3, 2)
        ttk.Label(meters, text="HF - HI calcula automaticamente las horas trabajadas.", style="FormHint.TLabel").grid(row=3, column=4, columnspan=2, sticky=W, pady=5)
        for c in range(6):
            meters.columnconfigure(c, weight=1 if c in (1, 3, 5) else 0)

        oils_frame = ttk.LabelFrame(form, text="Aceites y fluidos (L)", padding=10)
        oils_frame.pack(fill=X, pady=(0, 8))
        for idx, (label, key) in enumerate(OIL_FIELDS):
            row = idx // 4
            col = (idx % 4) * 2
            ttk.Label(oils_frame, text=label).grid(row=row, column=col, sticky=W, padx=(0, 6), pady=4)
            ttk.Entry(oils_frame, textvariable=self.capture_vars[key], width=13).grid(row=row, column=col + 1, sticky=W, padx=(0, 14), pady=4)
        for c in range(8):
            oils_frame.columnconfigure(c, weight=1 if c % 2 else 0)

        notes = ttk.LabelFrame(form, text="Observaciones", padding=10)
        notes.pack(fill=X, pady=(0, 8))
        self.observations = tk.Text(notes, width=90, height=5)
        self.observations.pack(fill=X, expand=True)

        actions = ttk.Frame(form)
        actions.pack(fill=X)
        ttk.Button(actions, text="Guardar captura", command=self.save_capture).pack(side=LEFT)
        ttk.Button(actions, text="Ir a bitacora", style="Secondary.TButton", command=lambda: self.select_module(self.bitacora_tab_container)).pack(side=LEFT, padx=(8, 0))

    def build_assistant(self) -> None:
        self.assistant_file_var = tk.StringVar()
        self.assistant_status_var = tk.StringVar(value="Sin archivo analizado.")

        source = ttk.LabelFrame(self.assistant_tab, text="Archivo de actualizacion", padding=10)
        source.pack(fill=X, pady=(0, 8))
        ttk.Label(source, text="Archivo").grid(row=0, column=0, sticky=W, padx=(0, 6), pady=4)
        ttk.Entry(source, textvariable=self.assistant_file_var, width=90).grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=4)
        ttk.Button(source, text="Buscar", style="Compact.TButton", command=self.choose_assistant_file).grid(row=0, column=2, sticky=W, padx=(0, 6), pady=4)
        ttk.Button(source, text="Plantilla Excel", style="Secondary.TButton", command=self.create_capture_assistant_template_dialog).grid(row=0, column=3, sticky=W, padx=(0, 6), pady=4)
        ttk.Button(source, text="Analizar", style="Compact.TButton", command=self.analyze_assistant_file).grid(row=0, column=4, sticky=W, pady=4)
        source.columnconfigure(1, weight=1)

        summary = ttk.Frame(self.assistant_tab, style="Card.TFrame", padding=10)
        summary.pack(fill=X, pady=(0, 8))
        ttk.Label(summary, textvariable=self.assistant_status_var, font=("Segoe UI", 10, "bold")).pack(side=LEFT)
        ttk.Button(summary, text="Aplicar seleccionadas", style="Danger.TButton", command=self.apply_assistant_changes).pack(side=RIGHT)

        preview = ttk.LabelFrame(self.assistant_tab, text="Vista previa", padding=6)
        preview.pack(fill=BOTH, expand=True)
        columns = ("estado", "accion", "fila", "fecha", "turno", "equipo", "componente", "campos", "avisos")
        headings = {
            "estado": ("Estado", 90),
            "accion": ("Accion", 100),
            "fila": ("Fila", 55),
            "fecha": ("Fecha", 95),
            "turno": ("Turno", 80),
            "equipo": ("Equipo", 105),
            "componente": ("Componente", 130),
            "campos": ("Campos", 250),
            "avisos": ("Avisos", 360),
        }
        self.assistant_tree = ttk.Treeview(preview, columns=columns, show="headings", height=18, selectmode="extended")
        for col in columns:
            text, width = headings[col]
            self.assistant_tree.heading(col, text=text)
            self.assistant_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.assistant_tree)
        self.assistant_tree.tag_configure("status-applied", background="#dbeafe", foreground=MGA_BLUE)
        y_scroll = ttk.Scrollbar(preview, orient="vertical", command=self.assistant_tree.yview)
        x_scroll = ttk.Scrollbar(preview, orient=HORIZONTAL, command=self.assistant_tree.xview)
        self.assistant_tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.assistant_tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        preview.rowconfigure(0, weight=1)
        preview.columnconfigure(0, weight=1)

    def choose_assistant_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecciona Excel o CSV",
            filetypes=[("Excel o CSV", "*.xlsx *.xlsm *.xls *.csv"), ("Excel", "*.xlsx *.xlsm *.xls"), ("CSV", "*.csv"), ("Todos", "*.*")],
        )
        if path:
            self.assistant_file_var.set(path)

    def create_capture_assistant_template_dialog(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Guardar plantilla de capturas",
            defaultextension=".xlsx",
            initialfile=f"Plantilla_Asistente_Capturas_{today_iso()}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        try:
            create_capture_assistant_template(Path(path))
            messagebox.showinfo(APP_NAME, f"Plantilla creada:\n{path}")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo crear la plantilla:\n{exc}")

    def analyze_assistant_file(self, show_message: bool = True) -> None:
        path = Path(self.assistant_file_var.get().strip())
        if not path.exists():
            messagebox.showwarning(APP_NAME, "Selecciona un archivo Excel o CSV valido.")
            return
        try:
            rows = read_capture_assistant_rows(path)
            self.assistant_preview_rows = [self.assistant_preview_item(row, path) for row in rows]
            self.refresh_assistant_preview()
            if show_message:
                messagebox.showinfo(APP_NAME, "Analisis terminado. Revisa la vista previa antes de aplicar.")
        except Exception as exc:
            self.assistant_preview_rows = []
            self.refresh_assistant_preview()
            messagebox.showerror(APP_NAME, f"No se pudo analizar el archivo:\n{exc}")

    def refresh_assistant_preview(self) -> None:
        if not hasattr(self, "assistant_tree"):
            return
        for item in self.assistant_tree.get_children():
            self.assistant_tree.delete(item)
        counts = {"OK": 0, "REVISION": 0, "ERROR": 0, "SIN CAMBIOS": 0, "APLICADO": 0}
        for idx, item in enumerate(self.assistant_preview_rows):
            status = item.get("status", "")
            counts[status] = counts.get(status, 0) + 1
            if status == "ERROR":
                tags = ("status-danger",)
            elif status == "REVISION":
                tags = ("status-warning",)
            elif status == "SIN CAMBIOS":
                tags = ("status-muted",)
            elif status == "APLICADO":
                tags = ("status-applied",)
            else:
                tags = ("status-success",)
            if idx % 2:
                tags = (*tags, "row-alt")
            self.assistant_tree.insert(
                "",
                END,
                iid=f"assistant-{idx}",
                tags=tags,
                values=(
                    status,
                    item.get("action", ""),
                    item.get("source_row", ""),
                    item.get("work_date", ""),
                    item.get("shift", ""),
                    item.get("equipment_code", ""),
                    item.get("component_name", ""),
                    ", ".join(item.get("changed_labels") or item.get("source_labels") or []),
                    item.get("message", ""),
                ),
            )
        total = len(self.assistant_preview_rows)
        self.assistant_status_var.set(
            f"{total} fila(s) | OK: {counts.get('OK', 0)} | Revision: {counts.get('REVISION', 0)} | "
            f"Errores: {counts.get('ERROR', 0)} | Sin cambios: {counts.get('SIN CAMBIOS', 0)} | Aplicadas: {counts.get('APLICADO', 0)}"
        )

    def assistant_field_label(self, field: str) -> str:
        labels = {
            "work_date": "Fecha",
            "shift": "Turno",
            "equipment_id": "Equipo",
            "component_id": "Componente",
            "equipment_code": "Equipo",
            "component_name": "Componente",
            "hi": "HI",
            "hf": "HF",
            "worked_hours": "Hrs trabajadas",
            "mp_hours": "Hrs MP",
            "mc_hours": "Hrs MC",
            "standby_hours": "Stand By",
            "stops": "Paradas",
            "oil_liters": "Aceite total",
            "status": "Estatus",
            "fault": "Falla",
            "wear": "Desgaste",
            "observations": "Observaciones",
        }
        labels.update({key: label for label, key in OIL_FIELDS})
        return labels.get(field, field)

    def assistant_numeric_value(self, field: str, value, errors: list[str]):
        number = parse_float(value, None)
        if number is None:
            errors.append(f"{self.assistant_field_label(field)} no es numerico")
            return None
        if number < 0:
            errors.append(f"{self.assistant_field_label(field)} no puede ser negativo")
            return None
        if field == "stops":
            return int(number)
        return number

    def assistant_component_id(self, equipment_id: int, component_name: str, errors: list[str]) -> int | None:
        name = component_name.strip().upper()
        if not name:
            return None
        row = self.repo.conn.execute(
            """
            SELECT id
            FROM component
            WHERE equipment_id=? AND UPPER(name)=? AND active=1
            LIMIT 1
            """,
            (equipment_id, name),
        ).fetchone()
        if not row:
            errors.append(f"Componente no encontrado: {component_name}")
            return None
        return int(row["id"])

    def assistant_values_equal(self, field: str, current, incoming) -> bool:
        if field in CAPTURE_ASSISTANT_NUMERIC_FIELDS:
            return abs((parse_float(current, 0) or 0) - (parse_float(incoming, 0) or 0)) < 0.0001
        return str(current or "").strip() == str(incoming or "").strip()

    def assistant_preview_item(self, row: dict, path: Path) -> dict:
        errors: list[str] = []
        warnings: list[str] = []
        source_fields = [field for field in row if not field.startswith("_")]
        work_date = parse_date(row.get("work_date"))
        if not work_date:
            errors.append("Fecha invalida")
        equipment_code = canonical_equipment_code(str(row.get("equipment_code") or ""))
        equipment = self.repo.equipment_by_code(equipment_code) if equipment_code else None
        if not equipment_code:
            errors.append("Equipo vacio")
        elif not equipment:
            errors.append(f"Equipo no encontrado: {equipment_code}")
        shift = normalize_capture_shift(row.get("shift") or "General")
        component_name = str(row.get("component_name") or "").strip().upper()
        component_id = None
        if equipment:
            component_id = self.assistant_component_id(int(equipment["id"]), component_name, errors)

        numeric_values = {}
        for field in CAPTURE_ASSISTANT_NUMERIC_FIELDS:
            if field in row:
                numeric_values[field] = self.assistant_numeric_value(field, row.get(field), errors)

        hi = numeric_values.get("hi")
        hf = numeric_values.get("hf")
        if hi is not None and hf is not None and hf < hi:
            errors.append("HF no puede ser menor que HI")

        existing = None
        if work_date and equipment:
            existing = self.repo.capture_by_unique(work_date, shift, int(equipment["id"]), component_id)
            if existing is None and not component_name:
                matches = self.repo.capture_rows_for_key(work_date, shift, int(equipment["id"]))
                if len(matches) == 1:
                    existing = matches[0]
                    component_id = existing["component_id"]
                    component_name = str(existing["component"] or "")
                    warnings.append("Se usara la unica captura existente del equipo en esa fecha y turno")
                elif len(matches) > 1:
                    errors.append("Hay varias capturas para ese equipo/fecha/turno; indica Componente")

        base = {
            "work_date": work_date or today_iso(),
            "shift": shift,
            "equipment_id": int(equipment["id"]) if equipment else 0,
            "component_id": component_id,
            "hi": 0,
            "hf": 0,
            "worked_hours": "",
            "mp_hours": 0,
            "mc_hours": 0,
            "standby_hours": 0,
            "stops": 0,
            "oil_liters": 0,
            **{column: 0 for column in OIL_DB_COLUMNS},
            "fault": "",
            "wear": "",
            "status": "Disponible",
            "observations": "",
        }
        if existing:
            for field in CAPTURE_ASSISTANT_UPDATE_FIELDS:
                if field in existing.keys():
                    base[field] = existing[field]
            base["equipment_id"] = existing["equipment_id"]
            base["component_id"] = existing["component_id"]
            base["work_date"] = work_date or existing["work_date"]
            base["shift"] = shift
        else:
            base["work_date"] = work_date or today_iso()
            base["shift"] = shift
            base["equipment_id"] = int(equipment["id"]) if equipment else 0
            base["component_id"] = component_id

        for field, value in numeric_values.items():
            if value is not None:
                base[field] = value
        for field in ("fault", "wear", "status", "observations"):
            if field in row:
                base[field] = str(row.get(field) or "").strip()

        if "worked_hours" not in row and base.get("hi") not in (None, "") and base.get("hf") not in (None, ""):
            base["worked_hours"] = worked_hours_from_meters(base.get("hi"), base.get("hf"), base.get("worked_hours"))

        if equipment and work_date and not errors:
            meter_error = self.repo.meter_progression_error(
                int(equipment["id"]),
                int(component_id) if component_id else None,
                work_date,
                base.get("hi"),
                base.get("hf"),
                shift,
            )
            if meter_error:
                errors.append(meter_error)
            worked = worked_hours_from_meters(base.get("hi"), base.get("hf"), base.get("worked_hours"))
            if worked > 24:
                warnings.append(f"Horas trabajadas altas: {worked:g} h")

        source_update_fields = [
            field
            for field in source_fields
            if field not in {"equipment_code", "component_name"} and field in CAPTURE_ASSISTANT_UPDATE_FIELDS
        ]
        changed_fields = []
        if existing:
            for field in source_update_fields:
                if field in {"work_date", "shift"}:
                    continue
                if not self.assistant_values_equal(field, existing[field] if field in existing.keys() else "", base.get(field)):
                    changed_fields.append(field)
        else:
            changed_fields = [field for field in source_update_fields if field not in {"work_date", "shift"}]

        if errors:
            status = "ERROR"
            action = "REVISAR"
        elif existing and not changed_fields:
            status = "SIN CAMBIOS"
            action = "SIN CAMBIOS"
        else:
            status = "REVISION" if warnings else "OK"
            action = "ACTUALIZAR" if existing else "CREAR"

        message_parts = [*errors, *warnings]
        return {
            "source_row": row.get("_row", ""),
            "source_file": str(path),
            "status": status,
            "action": action,
            "capture_id": int(existing["id"]) if existing else None,
            "work_date": work_date or "",
            "shift": shift,
            "equipment_code": equipment_code,
            "component_name": component_name,
            "data": base,
            "source": row,
            "source_labels": [self.assistant_field_label(field) for field in source_fields],
            "changed_fields": changed_fields,
            "changed_labels": [self.assistant_field_label(field) for field in changed_fields],
            "message": " | ".join(message_parts),
        }

    def assistant_selected_preview_items(self) -> list[dict]:
        selected = list(self.assistant_tree.selection()) if hasattr(self, "assistant_tree") else []
        indexes = []
        for iid in selected:
            if iid.startswith("assistant-"):
                try:
                    indexes.append(int(iid.removeprefix("assistant-")))
                except ValueError:
                    pass
        if indexes:
            return [self.assistant_preview_rows[idx] for idx in indexes if 0 <= idx < len(self.assistant_preview_rows)]
        return [
            item
            for item in self.assistant_preview_rows
            if item.get("status") in {"OK", "REVISION"} and item.get("action") in {"CREAR", "ACTUALIZAR"}
        ]

    def apply_assistant_changes(self) -> None:
        if not self.require_role("Administrador", message="Esta accion requiere rol Administrador."):
            return
        items = self.assistant_selected_preview_items()
        items = [
            item
            for item in items
            if item.get("status") in {"OK", "REVISION"} and item.get("action") in {"CREAR", "ACTUALIZAR"}
        ]
        if not items:
            messagebox.showinfo(APP_NAME, "No hay cambios listos para aplicar.")
            return
        confirmed = messagebox.askyesno(
            APP_NAME,
            f"Se aplicaran {len(items)} cambio(s) a la base de datos.\n\nSe creara un respaldo antes de continuar.\n\nDeseas continuar?",
        )
        if not confirmed:
            return
        try:
            backup = create_database_backup(self.repo, "asistente")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo crear respaldo:\n{exc}")
            return

        applied = 0
        errors = 0
        for item in items:
            try:
                data = dict(item["data"])
                if item.get("capture_id"):
                    self.repo.update_capture(int(item["capture_id"]), data)
                    capture_id = int(item["capture_id"])
                else:
                    capture_id = self.repo.save_capture(data)
                    item["capture_id"] = capture_id
                item["status"] = "APLICADO"
                self.repo.save_assistant_change_log(
                    {
                        "source_file": item.get("source_file", ""),
                        "action": item.get("action", ""),
                        "capture_id": capture_id,
                        "equipment_code": item.get("equipment_code", ""),
                        "work_date": item.get("work_date", ""),
                        "shift": item.get("shift", ""),
                        "summary": ", ".join(item.get("changed_labels") or item.get("source_labels") or []),
                        "payload": item.get("source", {}),
                    }
                )
                applied += 1
            except Exception as exc:
                item["status"] = "ERROR"
                item["message"] = str(exc)
                errors += 1
        self.refresh_all()
        self.refresh_assistant_preview()
        messagebox.showinfo(
            APP_NAME,
            f"Cambios aplicados: {applied}\nErrores: {errors}\n\nRespaldo:\n{backup}",
        )

    def build_bitacora(self) -> None:
        controls = ttk.Frame(self.bitacora_tab)
        controls.pack(fill=X, pady=(0, 8))
        start, end = month_bounds()
        self.bitacora_equipment = tk.StringVar(value="Todos los equipos")
        self.bitacora_start = tk.StringVar(value=start)
        self.bitacora_end = tk.StringVar(value=end)
        ttk.Label(controls, text="Equipo").pack(side=LEFT)
        self.bitacora_equipment_combo = ttk.Combobox(
            controls,
            textvariable=self.bitacora_equipment,
            state="readonly",
            width=34,
        )
        self.bitacora_equipment_combo.pack(side=LEFT, padx=(4, 12))
        self.bitacora_equipment_combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh_bitacora())
        ttk.Label(controls, text="Desde").pack(side=LEFT)
        ttk.Entry(controls, textvariable=self.bitacora_start, width=12).pack(side=LEFT, padx=(4, 12))
        ttk.Label(controls, text="Hasta").pack(side=LEFT)
        ttk.Entry(controls, textvariable=self.bitacora_end, width=12).pack(side=LEFT, padx=(4, 12))
        ttk.Button(controls, text="Actualizar", style="Compact.TButton", command=self.refresh_bitacora).pack(side=LEFT)
        ttk.Button(controls, text="Editar captura", style="Secondary.TButton", command=self.edit_selected_bitacora_capture).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Ver fotos", style="Secondary.TButton", command=self.show_selected_bitacora_evidence).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Eliminar captura", style="Danger.TButton", command=self.delete_selected_bitacora_capture).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Editar componente", style="Secondary.TButton", command=self.edit_selected_summary_component).pack(side=LEFT, padx=(8, 0))

        summary_frame = ttk.LabelFrame(self.bitacora_tab, text="Horometros y preventivos por componente", padding=8)
        summary_frame.pack(fill=X, pady=(0, 8))
        summary_cols = ("equipo", "desc", "familia", "comp", "actual", "ultimo", "prox", "restan", "fecha", "estatus")
        self.bitacora_summary_tree = ttk.Treeview(summary_frame, columns=summary_cols, show="headings", height=5)
        summary_heads = ["Equipo", "Descripcion", "Familia", "Componente", "Horometro", "Ultimo PM", "Prox. PM", "Hrs rest.", "Fecha est.", "Estatus"]
        summary_widths = [80, 190, 150, 120, 85, 85, 85, 80, 95, 95]
        for col, head, width in zip(summary_cols, summary_heads, summary_widths):
            self.bitacora_summary_tree.heading(col, text=head)
            self.bitacora_summary_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.bitacora_summary_tree)
        self.bitacora_summary_tree.pack(fill=X)
        self.bitacora_summary_tree.bind("<Double-1>", lambda _e: self.edit_selected_summary_component())

        detail_frame = ttk.LabelFrame(self.bitacora_tab, text="Bitacora detallada de capturas", padding=8)
        detail_frame.pack(fill=BOTH, expand=True)
        detail_cols = (
            "fecha", "turno", "captura", "equipo", "comp", "hi", "hf", "trab", "mp", "mc",
            "standby", "paradas", "aceite", "motor", "hco", "sae30", "sae50", "w85",
            "almo", "refrig", "fotos", "estatus", "falla", "desgaste", "obs",
        )
        self.bitacora_tree = ttk.Treeview(detail_frame, columns=detail_cols, show="headings", height=14)
        detail_heads = ["Fecha", "Turno", "Capturado", "Equipo", "Componente", "HI", "HF", "Hrs Trab", "MP", "MC", "Stand By", "Paradas", "Aceite L", "15W40", "HCO 68", "SAE 30", "SAE 50", "85W140", "ALMO", "Refrig.", "Fotos", "Estatus", "Falla", "Desgaste", "Observaciones"]
        detail_widths = [86, 80, 135, 82, 110, 72, 72, 78, 55, 55, 70, 65, 70, 62, 62, 62, 62, 62, 62, 68, 55, 95, 160, 140, 280]
        for col, head, width in zip(detail_cols, detail_heads, detail_widths):
            self.bitacora_tree.heading(col, text=head)
            self.bitacora_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.bitacora_tree)
        y_scroll = ttk.Scrollbar(detail_frame, orient="vertical", command=self.bitacora_tree.yview)
        x_scroll = ttk.Scrollbar(detail_frame, orient=HORIZONTAL, command=self.bitacora_tree.xview)
        self.bitacora_tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.bitacora_tree.grid(row=0, column=0, sticky="nsew")
        self.bitacora_tree.bind("<Double-1>", lambda _e: self.edit_selected_bitacora_capture())
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        detail_frame.columnconfigure(0, weight=1)
        detail_frame.rowconfigure(0, weight=1)

    def build_history(self) -> None:
        start, end = month_bounds()
        controls = ttk.LabelFrame(self.history_tab, text="Consulta de historial", padding=10)
        controls.pack(fill=X, pady=(0, 10))
        self.history_equipment = tk.StringVar()
        self.history_start = tk.StringVar(value=start)
        self.history_end = tk.StringVar(value=end)
        ttk.Label(controls, text="Equipo").pack(side=LEFT)
        self.history_equipment_combo = ttk.Combobox(controls, textvariable=self.history_equipment, state="readonly", width=36)
        self.history_equipment_combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh_history())
        self.history_equipment_combo.pack(side=LEFT, padx=(5, 14))
        ttk.Label(controls, text="Desde").pack(side=LEFT)
        ttk.Entry(controls, textvariable=self.history_start, width=12).pack(side=LEFT, padx=(5, 14))
        ttk.Label(controls, text="Hasta").pack(side=LEFT)
        ttk.Entry(controls, textvariable=self.history_end, width=12).pack(side=LEFT, padx=(5, 14))
        ttk.Button(controls, text="Actualizar historial", command=self.refresh_history).pack(side=LEFT)
        ttk.Button(controls, text="Ver fotos", command=self.show_selected_history_evidence).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Exportar Excel", command=self.export_history_excel_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Exportar PDF expediente", command=self.export_history_pdf_to_folder).pack(side=LEFT, padx=(8, 0))

        self.history_summary_frame = ttk.Frame(self.history_tab)
        self.history_summary_frame.pack(fill=X, pady=(0, 10))
        self.history_summary_vars = {}
        summary_labels = ["Capturas", "Hrs trabajadas", "MP", "MC", "Stand by", "Aceite L", "OT abiertas", "Req abiertas"]
        for idx, label in enumerate(summary_labels):
            box = ttk.LabelFrame(self.history_summary_frame, text=label, padding=8)
            box.grid(row=0, column=idx, padx=4, sticky="ew")
            var = tk.StringVar(value="0")
            ttk.Label(box, textvariable=var, font=("Segoe UI", 13, "bold")).pack(anchor=W)
            self.history_summary_vars[label] = var
            self.history_summary_frame.columnconfigure(idx, weight=1)

        book = ttk.Notebook(self.history_tab)
        book.pack(fill=BOTH, expand=True)
        self.history_capture_tab = ttk.Frame(book, padding=6)
        self.history_service_tab = ttk.Frame(book, padding=6)
        self.history_order_tab = ttk.Frame(book, padding=6)
        self.history_req_tab = ttk.Frame(book, padding=6)
        book.add(self.history_capture_tab, text="Capturas")
        book.add(self.history_service_tab, text="Preventivos")
        book.add(self.history_order_tab, text="Ordenes")
        book.add(self.history_req_tab, text="Requisiciones")

        capture_cols = ("fecha", "turno", "comp", "hi", "hf", "trab", "mp", "mc", "standby", "aceite", "fotos", "estatus", "obs")
        self.history_capture_tree = ttk.Treeview(self.history_capture_tab, columns=capture_cols, show="headings", height=14)
        capture_heads = ["Fecha", "Turno", "Componente", "HI", "HF", "Trab", "MP", "MC", "Stand by", "Aceite L", "Fotos", "Estatus", "Observaciones"]
        capture_widths = [90, 80, 140, 80, 80, 75, 65, 65, 80, 80, 55, 110, 300]
        for col, head, width in zip(capture_cols, capture_heads, capture_widths):
            self.history_capture_tree.heading(col, text=head)
            self.history_capture_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.history_capture_tree)
        self.history_capture_tree.pack(fill=BOTH, expand=True)
        self.history_capture_tree.bind("<Double-1>", lambda _e: self.show_selected_history_evidence())

        service_cols = ("comp", "tipo", "actual", "ultimo", "prox", "restan", "fecha", "estatus")
        self.history_service_tree = ttk.Treeview(self.history_service_tab, columns=service_cols, show="headings", height=14)
        service_heads = ["Componente", "Tipo", "Horometro", "Ultimo", "Proximo", "Hrs rest.", "Fecha est.", "Estatus"]
        service_widths = [180, 110, 100, 100, 100, 100, 110, 110]
        for col, head, width in zip(service_cols, service_heads, service_widths):
            self.history_service_tree.heading(col, text=head)
            self.history_service_tree.column(col, width=width, anchor=W)
        self.history_service_tree.tag_configure("urgent", background="#ffe4e6", foreground="#8f1230")
        self.history_service_tree.tag_configure("soon", background="#fff7d6", foreground="#7a4a00")
        self.configure_status_tags(self.history_service_tree)
        self.history_service_tree.pack(fill=BOTH, expand=True)

        order_cols = ("ot", "fecha", "tipo", "prio", "mecanico", "estatus", "falla")
        self.history_order_tree = ttk.Treeview(self.history_order_tab, columns=order_cols, show="headings", height=14)
        order_heads = ["OT", "Fecha", "Tipo", "Prioridad", "Mecanico", "Estatus", "Falla reportada"]
        order_widths = [130, 90, 120, 100, 130, 110, 360]
        for col, head, width in zip(order_cols, order_heads, order_widths):
            self.history_order_tree.heading(col, text=head)
            self.history_order_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.history_order_tree)
        self.history_order_tree.pack(fill=BOTH, expand=True)

        req_cols = ("folio", "fecha", "prioridad", "estatus", "partidas", "notas")
        self.history_req_tree = ttk.Treeview(self.history_req_tab, columns=req_cols, show="headings", height=14)
        req_heads = ["Folio", "Fecha", "Prioridad", "Estatus", "Partidas", "Notas"]
        req_widths = [110, 95, 100, 110, 80, 420]
        for col, head, width in zip(req_cols, req_heads, req_widths):
            self.history_req_tree.heading(col, text=head)
            self.history_req_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.history_req_tree)
        self.history_req_tree.pack(fill=BOTH, expand=True)

    def build_tires(self) -> None:
        top = ttk.Frame(self.tires_tab)
        top.pack(fill=X, pady=(0, 8))

        tire_form = ttk.LabelFrame(top, text="Alta / actualizacion de llanta", padding=10)
        tire_form.pack(side=LEFT, fill=X, expand=True, padx=(0, 8))
        self.tire_vars = {
            "tire_code": tk.StringVar(),
            "equipment": tk.StringVar(),
            "position": tk.StringVar(),
            "brand": tk.StringVar(),
            "model": tk.StringVar(),
            "size": tk.StringVar(),
            "install_date": tk.StringVar(value=today_iso()),
            "install_meter": tk.StringVar(value="0"),
            "current_meter": tk.StringVar(value="0"),
            "target_life_hours": tk.StringVar(value="3000"),
            "tread_initial": tk.StringVar(value="0"),
            "tread_current": tk.StringVar(value="0"),
            "pressure_current": tk.StringVar(value="0"),
            "status": tk.StringVar(value="Montada"),
            "notes": tk.StringVar(),
        }
        tire_fields = [
            ("Serie", "tire_code", 0, 0),
            ("Equipo", "equipment", 0, 2),
            ("Posicion", "position", 0, 4),
            ("Marca", "brand", 1, 0),
            ("Modelo", "model", 1, 2),
            ("Medida", "size", 1, 4),
            ("Fecha montaje", "install_date", 2, 0),
            ("Hor. montaje", "install_meter", 2, 2),
            ("Hor. actual", "current_meter", 2, 4),
            ("Vida objetivo h", "target_life_hours", 3, 0),
            ("Piso inicial mm", "tread_initial", 3, 2),
            ("Piso actual mm", "tread_current", 3, 4),
            ("Presion PSI", "pressure_current", 4, 0),
            ("Estatus", "status", 4, 2),
            ("Notas", "notes", 4, 4),
        ]
        self.tire_equipment_combo = None
        for label, key, row, col in tire_fields:
            ttk.Label(tire_form, text=label).grid(row=row, column=col, sticky=W, padx=(0, 4), pady=3)
            if key == "equipment":
                widget = ttk.Combobox(tire_form, textvariable=self.tire_vars[key], state="readonly", width=22)
                self.tire_equipment_combo = widget
            elif key == "position":
                widget = ttk.Combobox(tire_form, textvariable=self.tire_vars[key], values=TIRE_POSITIONS, width=18)
            elif key == "status":
                widget = ttk.Combobox(tire_form, textvariable=self.tire_vars[key], values=["Montada", "Almacen", "Reparacion", "Baja"], width=18)
            else:
                widget = ttk.Entry(tire_form, textvariable=self.tire_vars[key], width=20)
            widget.grid(row=row, column=col + 1, sticky=W, padx=(0, 10), pady=3)
        tire_actions = ttk.Frame(tire_form, style="Toolbar.TFrame")
        tire_actions.grid(row=5, column=0, columnspan=6, sticky=W, pady=(8, 0))
        ttk.Button(tire_actions, text="Guardar llanta", command=self.save_tire).pack(side=LEFT)
        ttk.Button(tire_actions, text="Editar seleccionada", command=self.edit_selected_tire).pack(side=LEFT, padx=(8, 0))
        ttk.Button(tire_actions, text="Eliminar seleccionada", style="Danger.TButton", command=self.delete_selected_tire).pack(side=LEFT, padx=(8, 0))

        event_form = ttk.LabelFrame(top, text="Inspeccion / movimiento", padding=10)
        event_form.pack(side=LEFT, fill=X, expand=True)
        self.tire_event_vars = {
            "tire": tk.StringVar(),
            "event_date": tk.StringVar(value=today_iso()),
            "event_type": tk.StringVar(value="Inspeccion"),
            "equipment": tk.StringVar(),
            "position": tk.StringVar(),
            "meter": tk.StringVar(value="0"),
            "tread_mm": tk.StringVar(value="0"),
            "pressure_psi": tk.StringVar(value="0"),
            "cost": tk.StringVar(value="0"),
            "notes": tk.StringVar(),
        }
        event_fields = [
            ("Llanta", "tire", 0, 0),
            ("Fecha", "event_date", 0, 2),
            ("Evento", "event_type", 0, 4),
            ("Equipo", "equipment", 1, 0),
            ("Posicion", "position", 1, 2),
            ("Horometro", "meter", 1, 4),
            ("Piso mm", "tread_mm", 2, 0),
            ("Presion PSI", "pressure_psi", 2, 2),
            ("Costo", "cost", 2, 4),
            ("Notas", "notes", 3, 0),
        ]
        self.tire_event_tire_combo = None
        self.tire_event_equipment_combo = None
        for label, key, row, col in event_fields:
            ttk.Label(event_form, text=label).grid(row=row, column=col, sticky=W, padx=(0, 4), pady=3)
            if key == "tire":
                widget = ttk.Combobox(event_form, textvariable=self.tire_event_vars[key], state="readonly", width=22)
                widget.bind("<<ComboboxSelected>>", lambda _e: self.refresh_tire_events())
                self.tire_event_tire_combo = widget
            elif key == "equipment":
                widget = ttk.Combobox(event_form, textvariable=self.tire_event_vars[key], state="readonly", width=22)
                self.tire_event_equipment_combo = widget
            elif key == "event_type":
                widget = ttk.Combobox(event_form, textvariable=self.tire_event_vars[key], values=["Montaje", "Inspeccion", "Rotacion", "Reparacion", "Desmontaje", "Baja"], width=18)
            elif key == "position":
                widget = ttk.Combobox(event_form, textvariable=self.tire_event_vars[key], values=TIRE_POSITIONS, width=18)
            else:
                widget = ttk.Entry(event_form, textvariable=self.tire_event_vars[key], width=20)
            span = 5 if key == "notes" else 1
            widget.grid(row=row, column=col + 1, columnspan=span, sticky="ew" if key == "notes" else W, padx=(0, 10), pady=3)
        if self.tire_equipment_combo is not None:
            self.tire_equipment_combo.bind("<<ComboboxSelected>>", lambda _e: self.apply_tire_equipment_from_form())
        if self.tire_event_equipment_combo is not None:
            self.tire_event_equipment_combo.bind("<<ComboboxSelected>>", lambda _e: self.apply_tire_equipment_from_event())
        event_actions = ttk.Frame(event_form, style="Toolbar.TFrame")
        event_actions.grid(row=4, column=0, columnspan=6, sticky=W, pady=(8, 0))
        ttk.Button(event_actions, text="Guardar evento", command=self.save_tire_event).pack(side=LEFT)
        ttk.Button(event_actions, text="Editar evento", command=self.edit_selected_tire_event).pack(side=LEFT, padx=(8, 0))
        ttk.Button(event_actions, text="Eliminar evento", style="Danger.TButton", command=self.delete_selected_tire_event).pack(side=LEFT, padx=(8, 0))

        controls = ttk.Frame(self.tires_tab)
        controls.pack(fill=X, pady=(0, 8))
        self.tire_filter_equipment = tk.StringVar()
        self.tire_filter_equipment_map: dict[str, int | None] = {"Todos los equipos": None}
        ttk.Label(controls, text="Equipo").pack(side=LEFT)
        self.tire_filter_equipment_combo = ttk.Combobox(
            controls,
            textvariable=self.tire_filter_equipment,
            state="readonly",
            values=["Todos los equipos"],
            width=28,
        )
        self.tire_filter_equipment_combo.pack(side=LEFT, padx=(4, 10))
        self.tire_filter_equipment_combo.bind("<<ComboboxSelected>>", lambda _e: self.apply_tire_equipment_filter())
        self.tire_status_filter = tk.StringVar(value="Todas")
        ttk.Label(controls, text="Ver").pack(side=LEFT)
        status_combo = ttk.Combobox(
            controls,
            textvariable=self.tire_status_filter,
            state="readonly",
            values=["Todas", "Montada", "Almacen", "Reparacion", "Baja"],
            width=16,
        )
        status_combo.pack(side=LEFT, padx=(4, 10))
        status_combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh_tires())
        self.tire_life_filter = tk.StringVar(value="Todas")
        ttk.Label(controls, text="Condicion").pack(side=LEFT)
        life_combo = ttk.Combobox(
            controls,
            textvariable=self.tire_life_filter,
            state="readonly",
            values=["Todas", "Criticas", "Proximas", "Revision", "OK", "Almacen", "Baja"],
            width=14,
        )
        life_combo.pack(side=LEFT, padx=(4, 10))
        life_combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh_tires())
        ttk.Button(controls, text="Actualizar llantas", command=self.refresh_tires).pack(side=LEFT)
        ttk.Button(controls, text="Reporte Excel", style="Secondary.TButton", command=self.export_tire_report_excel_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Reporte PDF", style="Secondary.TButton", command=self.export_tire_report_pdf_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Abrir carpeta", style="Secondary.TButton", command=self.open_tire_report_folder).pack(side=LEFT, padx=(8, 0))

        ppt_controls = ttk.LabelFrame(self.tires_tab, text="Reporte PowerPoint por equipo", padding=8)
        ppt_controls.pack(fill=X, pady=(0, 8))
        self.tire_ppt_equipment = tk.StringVar()
        self.tire_ppt_photo_status = tk.StringVar(value="Fotos PPT: 0")
        ttk.Label(ppt_controls, text="Equipo").pack(side=LEFT)
        self.tire_ppt_equipment_combo = ttk.Combobox(
            ppt_controls,
            textvariable=self.tire_ppt_equipment,
            state="readonly",
            width=34,
        )
        self.tire_ppt_equipment_combo.pack(side=LEFT, padx=(4, 8))
        ttk.Button(ppt_controls, text="Seleccionar fotos", style="Secondary.TButton", command=self.select_tire_report_photos).pack(side=LEFT)
        ttk.Label(ppt_controls, textvariable=self.tire_ppt_photo_status, style="Muted.TLabel").pack(side=LEFT, padx=(8, 12))
        ttk.Button(ppt_controls, text="Generar PPT equipo", style="Secondary.TButton", command=self.export_tire_equipment_ppt_to_folder).pack(side=LEFT)

        self.tire_summary_text = tk.StringVar(value="Total: 0 | Criticas: 0 | Proximas: 0 | Revision: 0 | OK: 0 | Vida prom.: 0%")
        summary_bar = ttk.Frame(self.tires_tab, style="Card.TFrame", padding=(10, 7))
        summary_bar.pack(fill=X, pady=(0, 8))
        ttk.Label(summary_bar, textvariable=self.tire_summary_text, style="Muted.TLabel").pack(side=LEFT)

        tire_cols = ("serie", "equipo", "pos", "marca", "modelo", "medida", "montaje", "h_inst", "h_act", "h_uso", "vida", "restan", "piso", "piso_pct", "presion", "condicion", "accion", "estatus", "notas")
        self.tire_tree = ttk.Treeview(self.tires_tab, columns=tire_cols, show="headings", height=9)
        tire_heads = ["Serie", "Equipo", "Pos.", "Marca", "Modelo", "Medida", "Montaje", "Hor. inst.", "Hor. act.", "Hrs uso", "% vida", "Hrs rest.", "Piso mm", "% piso", "PSI", "Condicion", "Accion", "Estatus", "Notas"]
        tire_widths = [100, 80, 65, 90, 95, 85, 90, 80, 80, 75, 65, 80, 65, 60, 60, 95, 130, 85, 220]
        for col, head, width in zip(tire_cols, tire_heads, tire_widths):
            self.tire_tree.heading(col, text=head)
            self.tire_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.tire_tree)
        self.tire_tree.pack(fill=X, pady=(0, 8))
        self.tire_tree.bind("<<TreeviewSelect>>", lambda _e: self.select_tire_from_tree())
        self.tire_tree.bind("<Double-1>", lambda _e: self.edit_selected_tire())

        event_frame = ttk.LabelFrame(self.tires_tab, text="Historial de llanta seleccionada", padding=8)
        event_frame.pack(fill=BOTH, expand=True)
        event_cols = ("fecha", "evento", "equipo", "pos", "hor", "piso", "psi", "costo", "notas")
        self.tire_event_tree = ttk.Treeview(event_frame, columns=event_cols, show="headings", height=8)
        event_heads = ["Fecha", "Evento", "Equipo", "Pos.", "Horometro", "Piso mm", "PSI", "Costo", "Notas"]
        event_widths = [90, 110, 85, 70, 90, 70, 60, 70, 360]
        for col, head, width in zip(event_cols, event_heads, event_widths):
            self.tire_event_tree.heading(col, text=head)
            self.tire_event_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.tire_event_tree)
        self.tire_event_tree.pack(fill=BOTH, expand=True)
        self.tire_event_tree.bind("<Double-1>", lambda _e: self.edit_selected_tire_event())

    def build_work_orders(self) -> None:
        actions = ttk.LabelFrame(self.work_orders_tab, text="Acciones / archivo", padding=8)
        actions.pack(fill=X, pady=(0, 8))
        primary_actions = ttk.Frame(actions, style="Toolbar.TFrame")
        primary_actions.pack(fill=X, pady=(0, 6))
        file_actions = ttk.Frame(actions, style="Toolbar.TFrame")
        file_actions.pack(fill=X)
        ttk.Button(primary_actions, text="Nueva orden", style="Compact.TButton", command=self.new_work_order).pack(side=LEFT)
        ttk.Button(primary_actions, text="Guardar orden", style="Compact.TButton", command=self.save_work_order).pack(side=LEFT, padx=(8, 0))
        ttk.Button(primary_actions, text="Iniciar OT", style="Compact.TButton", command=self.start_selected_work_order).pack(side=LEFT, padx=(8, 0))
        ttk.Button(primary_actions, text="Cerrar OT + actualizar PM", style="Compact.TButton", command=self.close_selected_work_order).pack(side=LEFT, padx=(8, 0))
        ttk.Button(primary_actions, text="Cancelar OT", style="Danger.TButton", command=self.cancel_selected_work_order).pack(side=LEFT, padx=(8, 0))
        ttk.Button(primary_actions, text="Generar req. OT", style="Compact.TButton", command=self.create_requisition_from_work_order).pack(side=LEFT, padx=(8, 0))
        ttk.Button(primary_actions, text="Abrir req. OT", style="Compact.TButton", command=self.open_requisition_from_work_order).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="Guardar PDF", style="Secondary.TButton", command=self.export_work_order_pdf_to_folder).pack(side=LEFT)
        ttk.Button(file_actions, text="Guardar Excel", style="Secondary.TButton", command=self.export_work_order_excel_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="PDF + Excel", style="Secondary.TButton", command=self.export_work_order_files_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="PDF elegir ruta", style="Secondary.TButton", command=self.export_work_order_pdf_dialog).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="Imprimir", style="Secondary.TButton", command=self.print_work_order).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="Abrir carpeta", style="Secondary.TButton", command=self.open_work_order_folder).pack(side=RIGHT)

        form = ttk.LabelFrame(self.work_orders_tab, text="Orden de trabajo", padding=10)
        form.pack(fill=X, pady=(0, 8))
        self.work_order_vars = {
            "order_number": tk.StringVar(value=self.repo.next_work_order_number()),
            "work_date": tk.StringVar(value=today_iso()),
            "supervisor": tk.StringVar(),
            "mechanic": tk.StringVar(),
            "assistant": tk.StringVar(),
            "start_time": tk.StringVar(),
            "end_time": tk.StringVar(),
            "estimated_time": tk.StringVar(),
            "shift": tk.StringVar(),
            "location": tk.StringVar(),
            "equipment": tk.StringVar(),
            "equipment_model": tk.StringVar(),
            "serial_number": tk.StringVar(),
            "motor": tk.StringVar(),
            "equipment_number": tk.StringVar(),
            "diesel_meter": tk.StringVar(value="0"),
            "electric_meter": tk.StringVar(value="0"),
            "percussion_hours": tk.StringVar(value="0"),
            "compressor_hours": tk.StringVar(value="0"),
            "priority": tk.StringVar(value="24 Hrs"),
            "maintenance_type": tk.StringVar(value="Preventivo"),
            "attribute": tk.StringVar(value="Motor"),
            "service_machinery": tk.StringVar(value=""),
            "service_tractos": tk.StringVar(value=""),
            "oil_motor_15w40": tk.StringVar(value="0"),
            "oil_hydraulic": tk.StringVar(value="0"),
            "oil_transmission": tk.StringVar(value="0"),
            "oil_differential": tk.StringVar(value="0"),
            "coolant_liters": tk.StringVar(value="0"),
            "atf_liters": tk.StringVar(value="0"),
            "status": tk.StringVar(value="Abierta"),
        }

        fields = [
            ("No. OT", "order_number", 0, 0, "entry"),
            ("Fecha", "work_date", 0, 2, "entry"),
            ("Equipo", "equipment", 0, 4, "equipment"),
            ("Supervisor", "supervisor", 1, 0, "entry"),
            ("Mecanico", "mechanic", 1, 2, "entry"),
            ("Ayudante", "assistant", 1, 4, "entry"),
            ("Inicio", "start_time", 2, 0, "entry"),
            ("Termino", "end_time", 2, 2, "entry"),
            ("Tiempo est.", "estimated_time", 2, 4, "entry"),
            ("Turno", "shift", 3, 0, "entry"),
            ("Ubicacion", "location", 3, 2, "entry"),
            ("Modelo", "equipment_model", 3, 4, "entry"),
            ("No. serie", "serial_number", 4, 0, "entry"),
            ("Motor", "motor", 4, 2, "entry"),
            ("No. economico", "equipment_number", 4, 4, "entry"),
            ("Hor. diesel", "diesel_meter", 5, 0, "entry"),
            ("Hor. electrico", "electric_meter", 5, 2, "entry"),
            ("H. percusion", "percussion_hours", 5, 4, "entry"),
            ("H. compresor", "compressor_hours", 6, 0, "entry"),
            ("Estado orden", "priority", 6, 2, WORK_ORDER_PRIORITY),
            ("Tipo mtto.", "maintenance_type", 6, 4, WORK_ORDER_MAINTENANCE_TYPES),
            ("Atributo", "attribute", 7, 0, WORK_ORDER_ATTRIBUTES),
            ("Servicio maq.", "service_machinery", 7, 2, WORK_ORDER_SERVICE_MACHINERY),
            ("Servicio tractos", "service_tractos", 7, 4, WORK_ORDER_SERVICE_TRACTOS),
            ("15W40 L", "oil_motor_15w40", 8, 0, "entry"),
            ("Hidraulico L", "oil_hydraulic", 8, 2, "entry"),
            ("Transmision L", "oil_transmission", 8, 4, "entry"),
            ("Diferencial L", "oil_differential", 9, 0, "entry"),
            ("Anticongelante L", "coolant_liters", 9, 2, "entry"),
            ("ATF L", "atf_liters", 9, 4, "entry"),
            ("Estatus", "status", 10, 0, WORK_ORDER_STATUS),
        ]
        self.work_order_equipment_combo = None
        for label, key, row, col, kind in fields:
            ttk.Label(form, text=label).grid(row=row, column=col, sticky=W, padx=(0, 5), pady=3)
            if kind == "equipment":
                widget = ttk.Combobox(form, textvariable=self.work_order_vars[key], state="readonly", width=24)
                widget.bind("<<ComboboxSelected>>", lambda _e: self.fill_work_order_equipment())
                self.work_order_equipment_combo = widget
            elif isinstance(kind, list):
                widget = ttk.Combobox(form, textvariable=self.work_order_vars[key], values=kind, width=24)
            else:
                widget = ttk.Entry(form, textvariable=self.work_order_vars[key], width=26)
            widget.grid(row=row, column=col + 1, sticky=W, padx=(0, 14), pady=3)
        for c in range(6):
            form.columnconfigure(c, weight=1 if c in (1, 3, 5) else 0)

        notes = ttk.LabelFrame(self.work_orders_tab, text="Detalles para ejecucion", padding=10)
        notes.pack(fill=X, pady=(0, 8))
        note_fields = [
            ("Instrucciones del supervisor o mecanico", "instructions", 0, 0),
            ("Falla reportada", "reported_failure", 0, 1),
            ("Como se corrigio la falla", "correction", 1, 0),
            ("Otras fallas encontradas", "other_failures", 1, 1),
        ]
        self.work_order_texts: dict[str, tk.Text] = {}
        for label, key, row, col in note_fields:
            box = ttk.LabelFrame(notes, text=label, padding=4)
            box.grid(row=row, column=col, sticky="nsew", padx=4, pady=4)
            text = tk.Text(box, height=3, width=48, wrap="word")
            text.pack(fill=BOTH, expand=True)
            self.work_order_texts[key] = text
        notes.columnconfigure(0, weight=1)
        notes.columnconfigure(1, weight=1)

        filter_start, filter_end = month_bounds()
        self.work_order_filter_start = tk.StringVar(value=filter_start)
        self.work_order_filter_end = tk.StringVar(value=filter_end)
        self.work_order_filter_status = tk.StringVar(value="Todas")
        self.work_order_filter_query = tk.StringVar(value="")
        self.work_order_summary = tk.StringVar(value="")

        filter_bar = ttk.LabelFrame(self.work_orders_tab, text="Filtros de ordenes", padding=8)
        filter_bar.pack(fill=X, pady=(0, 8))
        ttk.Label(filter_bar, text="Desde").pack(side=LEFT)
        ttk.Entry(filter_bar, textvariable=self.work_order_filter_start, width=12).pack(side=LEFT, padx=(4, 10))
        ttk.Label(filter_bar, text="Hasta").pack(side=LEFT)
        ttk.Entry(filter_bar, textvariable=self.work_order_filter_end, width=12).pack(side=LEFT, padx=(4, 10))
        ttk.Label(filter_bar, text="Estatus").pack(side=LEFT)
        ttk.Combobox(
            filter_bar,
            textvariable=self.work_order_filter_status,
            values=["Todas", "Abiertas", *WORK_ORDER_STATUS],
            state="readonly",
            width=13,
        ).pack(side=LEFT, padx=(4, 10))
        ttk.Label(filter_bar, text="Buscar").pack(side=LEFT)
        search_entry = ttk.Entry(filter_bar, textvariable=self.work_order_filter_query, width=24)
        search_entry.pack(side=LEFT, padx=(4, 8))
        search_entry.bind("<Return>", lambda _e: self.refresh_work_orders())
        ttk.Button(filter_bar, text="Aplicar filtros", command=self.refresh_work_orders).pack(side=LEFT, padx=(0, 8))
        ttk.Button(filter_bar, text="Exportar lista Excel", command=self.export_filtered_work_orders_excel).pack(side=LEFT, padx=(0, 8))
        ttk.Button(filter_bar, text="Mostrar todo", command=self.clear_work_order_filters).pack(side=LEFT)
        ttk.Label(filter_bar, textvariable=self.work_order_summary, foreground=MGA_MUTED).pack(side=RIGHT)

        list_actions = ttk.Frame(self.work_orders_tab)
        list_actions.pack(fill=X, pady=(0, 8))
        ttk.Button(list_actions, text="Actualizar lista", command=self.refresh_work_orders).pack(side=RIGHT)

        columns = ("ot", "fecha", "equipo", "componente", "mecanico", "tipo", "estatus", "req")
        self.work_order_tree = ttk.Treeview(self.work_orders_tab, columns=columns, show="headings", height=8)
        heads = ["No. OT", "Fecha", "Equipo", "Componente", "Mecanico", "Tipo", "Estatus", "Req."]
        widths = [145, 90, 110, 130, 155, 115, 105, 55]
        for col, head, width in zip(columns, heads, widths):
            self.work_order_tree.heading(col, text=head)
            self.work_order_tree.column(col, width=width, anchor=W)
        self.work_order_tree.tag_configure("open", background="#eef6ff", foreground=MGA_TEXT)
        self.work_order_tree.tag_configure("progress", background="#fff7d6", foreground="#7a4a00")
        self.work_order_tree.tag_configure("closed", background="#ecfdf3", foreground="#166534")
        self.work_order_tree.tag_configure("cancelled", background="#f1f5f9", foreground=MGA_MUTED)
        self.configure_status_tags(self.work_order_tree)
        self.work_order_tree.pack(fill=BOTH, expand=True)
        self.work_order_tree.bind("<<TreeviewSelect>>", lambda _e: self.select_work_order_from_tree())
        self.work_order_tree.bind("<Double-1>", lambda _e: self.select_work_order_from_tree())

    def build_services(self) -> None:
        controls = ttk.Frame(self.service_tab)
        controls.pack(fill=X, pady=(0, 8))
        start, end = month_bounds()
        self.service_period = tk.StringVar(value="Mes")
        self.service_anchor = tk.StringVar(value=today_iso())
        self.service_month = tk.StringVar(value=MONTH_NAMES[date.today().month - 1])
        self.service_year = tk.StringVar(value=str(date.today().year))
        self.service_start = tk.StringVar(value=start)
        self.service_end = tk.StringVar(value=end)
        self.service_meter_type = tk.StringVar(value="Todos")
        self.service_family = tk.StringVar(value="Todos")
        self.service_equipment = tk.StringVar(value="Todos")
        self.service_equipment_map: dict[str, int | None] = {"Todos": None}

        period_controls = ttk.Frame(controls)
        period_controls.pack(fill=X, pady=(0, 6))
        filter_controls = ttk.Frame(controls)
        filter_controls.pack(fill=X)

        ttk.Label(period_controls, text="Periodo").pack(side=LEFT)
        period_combo = ttk.Combobox(
            period_controls,
            textvariable=self.service_period,
            state="readonly",
            width=10,
            values=["Semana", "Mes", "Anual"],
        )
        period_combo.pack(side=LEFT, padx=(4, 12))
        period_combo.bind("<<ComboboxSelected>>", lambda _e: self.update_service_period())
        ttk.Label(period_controls, text="Fecha base").pack(side=LEFT)
        ttk.Entry(period_controls, textvariable=self.service_anchor, width=12).pack(side=LEFT, padx=(4, 12))
        ttk.Label(period_controls, text="Mes").pack(side=LEFT)
        service_month_combo = ttk.Combobox(
            period_controls,
            textvariable=self.service_month,
            state="readonly",
            width=11,
            values=MONTH_NAMES,
        )
        service_month_combo.pack(side=LEFT, padx=(4, 8))
        service_month_combo.bind("<<ComboboxSelected>>", lambda _e: self.apply_service_month())
        ttk.Label(period_controls, text="Ano").pack(side=LEFT)
        ttk.Entry(period_controls, textvariable=self.service_year, width=7).pack(side=LEFT, padx=(4, 8))
        ttk.Button(period_controls, text="Aplicar mes", command=self.apply_service_month).pack(side=LEFT, padx=(0, 8))
        ttk.Button(period_controls, text="Aplicar periodo", command=self.update_service_period).pack(side=LEFT)
        ttk.Label(period_controls, text="Desde").pack(side=LEFT, padx=(14, 4))
        ttk.Entry(period_controls, textvariable=self.service_start, width=12, state="readonly").pack(side=LEFT)
        ttk.Label(period_controls, text="Hasta").pack(side=LEFT, padx=(10, 4))
        ttk.Entry(period_controls, textvariable=self.service_end, width=12, state="readonly").pack(side=LEFT)
        ttk.Button(period_controls, text="Exportar cronograma PDF", command=self.export_services_pdf_dialog).pack(side=RIGHT, padx=(8, 0))
        ttk.Button(period_controls, text="Exportar cronograma Excel", command=self.export_services_excel_dialog).pack(side=RIGHT, padx=(8, 0))

        ttk.Label(filter_controls, text="Tipos horometro").pack(side=LEFT, padx=(0, 4))
        meter_select = ttk.Frame(filter_controls)
        meter_select.pack(side=LEFT, padx=(0, 12))
        self.service_meter_type_listbox = tk.Listbox(
            meter_select,
            selectmode=tk.MULTIPLE,
            height=4,
            width=16,
            exportselection=False,
            activestyle="dotbox",
        )
        self.service_meter_type_listbox.pack(side=LEFT, fill=Y)
        meter_scroll = ttk.Scrollbar(meter_select, orient="vertical", command=self.service_meter_type_listbox.yview)
        meter_scroll.pack(side=LEFT, fill=Y)
        self.service_meter_type_listbox.configure(yscrollcommand=meter_scroll.set)
        self.service_meter_type_listbox.insert(END, "Todos")
        self.service_meter_type_listbox.selection_set(0)
        self.service_meter_type_listbox.bind("<<ListboxSelect>>", lambda _e: self.apply_service_meter_type_selection())

        ttk.Label(filter_controls, text="Familias").pack(side=LEFT, padx=(4, 4))
        family_select = ttk.Frame(filter_controls)
        family_select.pack(side=LEFT, padx=(0, 12))
        self.service_family_listbox = tk.Listbox(
            family_select,
            selectmode=tk.MULTIPLE,
            height=4,
            width=13,
            exportselection=False,
            activestyle="dotbox",
        )
        self.service_family_listbox.pack(side=LEFT, fill=Y)
        family_scroll = ttk.Scrollbar(family_select, orient="vertical", command=self.service_family_listbox.yview)
        family_scroll.pack(side=LEFT, fill=Y)
        self.service_family_listbox.configure(yscrollcommand=family_scroll.set)
        self.service_family_listbox.insert(END, "Todos")
        self.service_family_listbox.selection_set(0)
        self.service_family_listbox.bind("<<ListboxSelect>>", lambda _e: self.apply_service_family_selection())

        ttk.Label(filter_controls, text="Equipo").pack(side=LEFT, padx=(4, 4))
        self.service_equipment_combo = ttk.Combobox(
            filter_controls,
            textvariable=self.service_equipment,
            state="readonly",
            width=28,
            values=["Todos"],
        )
        self.service_equipment_combo.pack(side=LEFT, padx=(0, 8))
        self.service_equipment_combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh_services())
        ttk.Button(filter_controls, text="Ejecutar servicio", style="Compact.TButton", command=self.execute_selected_service).pack(side=LEFT, padx=(8, 0))
        ttk.Button(filter_controls, text="Ejecutar cualquier servicio", style="Secondary.TButton", command=self.execute_any_service).pack(side=LEFT, padx=(8, 0))
        ttk.Button(filter_controls, text="Editar componente", command=self.edit_selected_service_component).pack(side=LEFT, padx=(8, 0))
        ttk.Button(filter_controls, text="Abrir carpeta", command=self.open_preventive_schedule_folder).pack(side=LEFT, padx=(8, 0))

        calendar_frame = ttk.LabelFrame(self.service_tab, text="Calendario visual de preventivos", padding=8)
        calendar_frame.pack(fill=X, pady=(10, 0))
        self.service_calendar_canvas = tk.Canvas(calendar_frame, bg=MGA_SURFACE, height=165, highlightthickness=0)
        calendar_scroll = ttk.Scrollbar(calendar_frame, orient=HORIZONTAL, command=self.service_calendar_canvas.xview)
        self.service_calendar_canvas.configure(xscrollcommand=calendar_scroll.set)
        self.service_calendar_canvas.pack(fill=X, expand=True)
        calendar_scroll.pack(fill=X)

        columns = ("equipo", "componente", "tipo", "actual", "ultimo", "proximo", "restan", "fecha", "estatus")
        self.service_tree = ttk.Treeview(self.service_tab, columns=columns, show="headings", height=24)
        heads = ["Equipo", "Componente", "Tipo hor.", "Horometro", "Ultimo serv.", "Prox. serv.", "Hrs restantes", "Fecha estimada", "Estatus"]
        widths = [120, 160, 120, 110, 110, 110, 110, 120, 110]
        for col, head, width in zip(columns, heads, widths):
            self.service_tree.heading(col, text=head)
            self.service_tree.column(col, width=width, anchor=W)
        self.service_tree.tag_configure("urgent", background="#ffe4e6", foreground="#8f1230")
        self.service_tree.tag_configure("soon", background="#fff7d6", foreground="#7a4a00")
        self.service_tree.tag_configure("programmed", background="#e8f0ff", foreground=MGA_BLUE)
        self.configure_status_tags(self.service_tree)
        self.service_tree.pack(fill=BOTH, expand=True, pady=10)
        self.service_tree.bind("<Double-1>", lambda _e: self.execute_selected_service())

    def build_weekly_plan(self) -> None:
        start, end = week_bounds()
        controls = ttk.LabelFrame(self.weekly_plan_tab, text="Planeacion semanal automatica", padding=10)
        controls.pack(fill=X, pady=(0, 10))
        self.weekly_start = tk.StringVar(value=start)
        self.weekly_end = tk.StringVar(value=end)
        ttk.Label(controls, text="Desde").pack(side=LEFT)
        ttk.Entry(controls, textvariable=self.weekly_start, width=12).pack(side=LEFT, padx=(5, 14))
        ttk.Label(controls, text="Hasta").pack(side=LEFT)
        ttk.Entry(controls, textvariable=self.weekly_end, width=12).pack(side=LEFT, padx=(5, 14))
        ttk.Button(controls, text="Semana actual", command=self.apply_current_week_plan).pack(side=LEFT)
        ttk.Button(controls, text="Actualizar plan", command=self.refresh_weekly_plan).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Exportar Excel", command=self.export_weekly_plan_excel_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Exportar PDF", command=self.export_weekly_plan_pdf_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Abrir carpeta", command=self.open_weekly_plan_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Generar OT seleccionada", command=self.create_work_order_from_weekly_service).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Ejecutar servicio", style="Compact.TButton", command=self.execute_selected_weekly_service).pack(side=LEFT, padx=(8, 0))
        ttk.Button(controls, text="Generar requisicion", command=self.create_requisition_from_weekly_plan).pack(side=LEFT, padx=(8, 0))

        self.weekly_summary_frame = ttk.Frame(self.weekly_plan_tab)
        self.weekly_summary_frame.pack(fill=X, pady=(0, 10))
        self.weekly_summary_vars = {}
        summary_labels = [
            "Servicios",
            "Vencidos",
            "Urgentes",
            "Proximos",
            "Cumpl. PM",
            "Cumpl. plan",
            "Refacciones",
            "OT abiertas",
            "Req abiertas",
        ]
        for idx, label in enumerate(summary_labels):
            box = ttk.LabelFrame(self.weekly_summary_frame, text=label, padding=8)
            box.grid(row=idx // 5, column=idx % 5, padx=4, pady=3, sticky="ew")
            var = tk.StringVar(value="0")
            ttk.Label(box, textvariable=var, font=("Segoe UI", 13, "bold")).pack(anchor=W)
            self.weekly_summary_vars[label] = var
        for col in range(5):
            self.weekly_summary_frame.columnconfigure(col, weight=1)

        book = ttk.Notebook(self.weekly_plan_tab)
        book.pack(fill=BOTH, expand=True)
        self.weekly_service_tab = ttk.Frame(book, padding=6)
        self.weekly_parts_tab = ttk.Frame(book, padding=6)
        book.add(self.weekly_service_tab, text="Servicios a programar")
        book.add(self.weekly_parts_tab, text="Refacciones sugeridas")

        service_cols = ("equipo", "comp", "tipo", "actual", "prox", "restan", "fecha", "estatus")
        self.weekly_service_tree = ttk.Treeview(self.weekly_service_tab, columns=service_cols, show="headings", height=16)
        service_heads = ["Equipo", "Componente", "Tipo", "Horometro", "Proximo", "Hrs restantes", "Fecha estimada", "Estatus"]
        service_widths = [95, 170, 110, 100, 100, 110, 120, 110]
        for col, head, width in zip(service_cols, service_heads, service_widths):
            self.weekly_service_tree.heading(col, text=head)
            self.weekly_service_tree.column(col, width=width, anchor=W)
        self.weekly_service_tree.tag_configure("urgent", background="#ffe4e6", foreground="#8f1230")
        self.weekly_service_tree.tag_configure("soon", background="#fff7d6", foreground="#7a4a00")
        self.configure_status_tags(self.weekly_service_tree)
        self.weekly_service_tree.bind("<Double-1>", lambda _e: self.execute_selected_weekly_service())
        self.weekly_service_tree.pack(fill=BOTH, expand=True)

        part_cols = ("equipo", "servicio", "fecha", "estatus", "tipo", "parte", "donaldson", "desc", "cant", "unidad", "notas")
        self.weekly_parts_tree = ttk.Treeview(self.weekly_parts_tab, columns=part_cols, show="headings", height=16)
        part_heads = ["Equipo", "Servicio", "Fecha", "Estatus", "Tipo", "No. parte", "Donaldson", "Descripcion", "Cant.", "Unidad", "Notas"]
        part_widths = [90, 80, 95, 90, 95, 120, 120, 260, 70, 70, 220]
        for col, head, width in zip(part_cols, part_heads, part_widths):
            self.weekly_parts_tree.heading(col, text=head)
            self.weekly_parts_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.weekly_parts_tree)
        self.weekly_parts_tree.pack(fill=BOTH, expand=True)

    def build_filter_parts(self) -> None:
        form = ttk.LabelFrame(self.filters_tab, text="Registro de filtros/refacciones por servicio", padding=10)
        form.pack(fill=X, pady=(0, 8))
        self.filter_vars = {
            "request_date": tk.StringVar(value=today_iso()),
            "requester": tk.StringVar(),
            "equipment": tk.StringVar(),
            "service_interval": tk.StringVar(value="250H"),
            "item_type": tk.StringVar(value="Filtro"),
            "part_number": tk.StringVar(),
            "donaldson_part": tk.StringVar(),
            "description": tk.StringVar(),
            "quantity": tk.StringVar(value="1"),
            "unit": tk.StringVar(value="PZA"),
            "notes": tk.StringVar(),
        }
        self.filter_show_all_equipment = tk.BooleanVar(value=True)
        self.filter_selection_summary = tk.StringVar(value="Seleccionados: 0 | Mostrando todo el equipo")
        self.filter_inventory_summary_var = tk.StringVar(value="Inventario almacen: sin importar")
        self.filter_equipment_combo = None
        fields = [
            ("Fecha solicitud", "request_date", 0, 0, "entry"),
            ("Solicitante", "requester", 0, 2, "entry"),
            ("Equipo", "equipment", 0, 4, "equipment"),
            ("Servicio", "service_interval", 1, 0, FILTER_SERVICE_INTERVALS),
            ("Tipo", "item_type", 1, 2, ["Filtro", "Aceite", "Refaccion", "Kit"]),
            ("No. parte", "part_number", 1, 4, "entry"),
            ("Descripcion", "description", 2, 0, "entry"),
            ("Cantidad", "quantity", 2, 2, "entry"),
            ("Unidad", "unit", 2, 4, FILTER_UNITS),
            ("Donaldson", "donaldson_part", 3, 0, "entry"),
            ("Notas", "notes", 3, 2, "entry"),
        ]
        for label, key, row, col, kind in fields:
            ttk.Label(form, text=label).grid(row=row, column=col, sticky=W, padx=(0, 5), pady=4)
            if kind == "equipment":
                widget = ttk.Combobox(form, textvariable=self.filter_vars[key], state="readonly", width=28)
                widget.bind("<<ComboboxSelected>>", lambda _e: self.refresh_filter_parts())
                self.filter_equipment_combo = widget
            elif isinstance(kind, list):
                widget = ttk.Combobox(form, textvariable=self.filter_vars[key], values=kind, width=24)
                if key == "service_interval":
                    widget.bind("<<ComboboxSelected>>", lambda _e: self.refresh_filter_parts())
            else:
                widget = ttk.Entry(form, textvariable=self.filter_vars[key], width=30)
            span = 3 if key == "notes" else 1
            widget.grid(row=row, column=col + 1, columnspan=span, sticky="ew" if key == "notes" else W, padx=(0, 14), pady=4)
        for c in range(6):
            form.columnconfigure(c, weight=1 if c in (1, 3, 5) else 0)

        actions = ttk.LabelFrame(self.filters_tab, text="Solicitud a almacen", padding=8)
        actions.pack(fill=X, pady=(0, 8))
        edit_actions = ttk.Frame(actions, style="Toolbar.TFrame")
        edit_actions.pack(fill=X, pady=(0, 6))
        select_actions = ttk.Frame(actions, style="Toolbar.TFrame")
        select_actions.pack(fill=X, pady=(0, 6))
        file_actions = ttk.Frame(actions, style="Toolbar.TFrame")
        file_actions.pack(fill=X)
        ttk.Button(edit_actions, text="Nuevo renglon", style="Compact.TButton", command=self.new_filter_part).pack(side=LEFT)
        ttk.Button(edit_actions, text="Guardar filtro", style="Compact.TButton", command=self.save_filter_part).pack(side=LEFT, padx=(8, 0))
        ttk.Button(edit_actions, text="Editar seleccionado", style="Secondary.TButton", command=self.load_selected_filter_part).pack(side=LEFT, padx=(8, 0))
        ttk.Button(edit_actions, text="Eliminar seleccionado", style="Danger.TButton", command=self.delete_selected_filter_part).pack(side=LEFT, padx=(8, 0))
        ttk.Button(edit_actions, text="Importar lista", style="Secondary.TButton", command=self.import_filter_parts_dialog).pack(side=LEFT, padx=(8, 0))
        ttk.Button(edit_actions, text="Importar inventario", style="Secondary.TButton", command=self.import_filter_inventory_dialog).pack(side=LEFT, padx=(8, 0))
        ttk.Button(edit_actions, text="Req. faltantes", style="Danger.TButton", command=self.create_requisitions_from_inventory_shortages).pack(side=LEFT, padx=(8, 0))
        ttk.Button(edit_actions, text="Plantilla Excel", style="Secondary.TButton", command=self.create_filter_import_template_dialog).pack(side=LEFT, padx=(8, 0))
        ttk.Button(edit_actions, text="Buscar Donaldson", style="Secondary.TButton", command=self.open_donaldson_lookup).pack(side=LEFT, padx=(8, 0))
        ttk.Button(select_actions, text="Asignar seleccionados al servicio", style="Compact.TButton", command=self.assign_selected_filters_to_service).pack(side=LEFT)
        ttk.Button(select_actions, text="Copiar a equipo", style="Secondary.TButton", command=self.copy_filter_parts_to_equipment_dialog).pack(side=LEFT, padx=(8, 0))
        ttk.Button(select_actions, text="Seleccionar visibles", style="Secondary.TButton", command=self.select_visible_filter_parts).pack(side=LEFT, padx=(8, 0))
        ttk.Button(select_actions, text="Limpiar seleccion", style="Secondary.TButton", command=self.clear_filter_selection).pack(side=LEFT, padx=(8, 0))
        ttk.Checkbutton(select_actions, text="Ver todos del equipo", variable=self.filter_show_all_equipment, command=self.refresh_filter_parts).pack(side=LEFT, padx=(12, 10))
        ttk.Label(select_actions, textvariable=self.filter_selection_summary, style="Muted.TLabel").pack(side=LEFT, padx=(0, 12))
        ttk.Button(file_actions, text="Generar PDF", style="Secondary.TButton", command=self.export_filter_request_pdf_to_folder).pack(side=LEFT)
        ttk.Button(file_actions, text="Generar Excel", style="Secondary.TButton", command=self.export_filter_request_excel_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="PDF + Excel", style="Secondary.TButton", command=self.export_filter_request_files_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Label(file_actions, textvariable=self.filter_inventory_summary_var, style="Muted.TLabel").pack(side=LEFT, padx=(12, 0))
        ttk.Button(file_actions, text="Abrir carpeta", style="Secondary.TButton", command=self.open_filter_request_folder).pack(side=RIGHT)

        columns = ("equipo", "servicio", "tipo", "parte", "donaldson", "descripcion", "cantidad", "existencia", "faltante", "unidad", "notas")
        self.filter_tree = ttk.Treeview(self.filters_tab, columns=columns, show="headings", height=16, selectmode="extended")
        heads = ["Equipo", "Servicio", "Tipo", "No. parte", "Donaldson", "Descripcion", "Cant.", "Exist.", "Faltante", "Unidad", "Notas"]
        widths = [90, 75, 85, 115, 115, 250, 60, 65, 70, 60, 230]
        for col, head, width in zip(columns, heads, widths):
            self.filter_tree.heading(col, text=head)
            self.filter_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.filter_tree)
        self.filter_tree.pack(fill=BOTH, expand=True)
        self.filter_tree.bind("<<TreeviewSelect>>", lambda _e: self.handle_filter_tree_selection())
        self.filter_tree.bind("<Double-1>", lambda _e: self.load_selected_filter_part())

    def build_lubricants(self) -> None:
        start, end = month_bounds()
        self.lubricant_start = tk.StringVar(value=start)
        self.lubricant_end = tk.StringVar(value=end)
        self.lubricant_order_anchor = tk.StringVar(value=today_iso())
        self.lubricant_entry_vars = {
            "movement_date": tk.StringVar(value=today_iso()),
            "product": tk.StringVar(),
            "presentation": tk.StringVar(value="Tambor"),
            "units": tk.StringVar(value="1"),
            "liters_per_unit": tk.StringVar(value="208"),
            "reference": tk.StringVar(),
            "supplier": tk.StringVar(),
            "notes": tk.StringVar(),
        }
        self.lubricant_adjust_vars = {
            "product": tk.StringVar(),
            "liters": tk.StringVar(value="0"),
            "reference": tk.StringVar(),
            "notes": tk.StringVar(),
        }
        self.lubricant_product_vars = {
            "product": tk.StringVar(),
            "name": tk.StringVar(),
            "presentation": tk.StringVar(value="Tambor"),
            "liters_per_unit": tk.StringVar(value="208"),
            "min_stock": tk.StringVar(value="0"),
        }
        self.lubricant_product_map: dict[str, int] = {}

        top = ttk.Frame(self.lubricants_tab)
        top.pack(fill=X, pady=(0, 8))
        entry = ttk.LabelFrame(top, text="Entrada a taller", padding=10)
        entry.pack(side=LEFT, fill=X, expand=True, padx=(0, 8))
        config = ttk.LabelFrame(top, text="Catalogo y minimos", padding=10)
        config.pack(side=LEFT, fill=X, expand=True)

        def product_combo(parent, variable, row: int, col: int, width: int = 28):
            combo = ttk.Combobox(parent, textvariable=variable, state="readonly", width=width)
            combo.grid(row=row, column=col, sticky=W, padx=(0, 12), pady=4)
            return combo

        ttk.Label(entry, text="Fecha").grid(row=0, column=0, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(entry, textvariable=self.lubricant_entry_vars["movement_date"], width=14).grid(row=0, column=1, sticky=W, padx=(0, 12), pady=4)
        ttk.Label(entry, text="Lubricante").grid(row=0, column=2, sticky=W, padx=(0, 5), pady=4)
        self.lubricant_entry_product_combo = product_combo(entry, self.lubricant_entry_vars["product"], 0, 3)
        self.lubricant_entry_product_combo.bind("<<ComboboxSelected>>", lambda _e: self.apply_selected_lubricant_defaults("entry"))
        ttk.Label(entry, text="Presentacion").grid(row=1, column=0, sticky=W, padx=(0, 5), pady=4)
        presentation_values = [name for name, _liters in LUBRICANT_PRESENTATIONS]
        entry_presentation = ttk.Combobox(entry, textvariable=self.lubricant_entry_vars["presentation"], values=presentation_values, width=14)
        entry_presentation.grid(row=1, column=1, sticky=W, padx=(0, 12), pady=4)
        entry_presentation.bind("<<ComboboxSelected>>", lambda _e: self.apply_lubricant_presentation_defaults("entry"))
        ttk.Label(entry, text="Unidades").grid(row=1, column=2, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(entry, textvariable=self.lubricant_entry_vars["units"], width=12).grid(row=1, column=3, sticky=W, padx=(0, 12), pady=4)
        ttk.Label(entry, text="L / presentacion").grid(row=2, column=0, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(entry, textvariable=self.lubricant_entry_vars["liters_per_unit"], width=14).grid(row=2, column=1, sticky=W, padx=(0, 12), pady=4)
        ttk.Label(entry, text="Referencia").grid(row=2, column=2, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(entry, textvariable=self.lubricant_entry_vars["reference"], width=30).grid(row=2, column=3, sticky=W, padx=(0, 12), pady=4)
        ttk.Label(entry, text="Proveedor").grid(row=3, column=0, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(entry, textvariable=self.lubricant_entry_vars["supplier"], width=22).grid(row=3, column=1, sticky=W, padx=(0, 12), pady=4)
        ttk.Label(entry, text="Notas").grid(row=3, column=2, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(entry, textvariable=self.lubricant_entry_vars["notes"], width=30).grid(row=3, column=3, sticky=W, padx=(0, 12), pady=4)
        ttk.Button(entry, text="Registrar entrada", style="Compact.TButton", command=self.save_lubricant_entry).grid(row=4, column=0, columnspan=2, sticky=W, pady=(8, 0))

        ttk.Label(config, text="Lubricante").grid(row=0, column=0, sticky=W, padx=(0, 5), pady=4)
        self.lubricant_config_product_combo = product_combo(config, self.lubricant_product_vars["product"], 0, 1)
        self.lubricant_config_product_combo.bind("<<ComboboxSelected>>", lambda _e: self.load_selected_lubricant_product())
        ttk.Label(config, text="Nombre").grid(row=1, column=0, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(config, textvariable=self.lubricant_product_vars["name"], width=30).grid(row=1, column=1, sticky=W, padx=(0, 12), pady=4)
        ttk.Label(config, text="Presentacion base").grid(row=2, column=0, sticky=W, padx=(0, 5), pady=4)
        product_presentation = ttk.Combobox(config, textvariable=self.lubricant_product_vars["presentation"], values=presentation_values, width=16)
        product_presentation.grid(row=2, column=1, sticky=W, padx=(0, 12), pady=4)
        product_presentation.bind("<<ComboboxSelected>>", lambda _e: self.apply_lubricant_presentation_defaults("product"))
        ttk.Label(config, text="L / presentacion").grid(row=3, column=0, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(config, textvariable=self.lubricant_product_vars["liters_per_unit"], width=16).grid(row=3, column=1, sticky=W, padx=(0, 12), pady=4)
        ttk.Label(config, text="Minimo L").grid(row=4, column=0, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(config, textvariable=self.lubricant_product_vars["min_stock"], width=16).grid(row=4, column=1, sticky=W, padx=(0, 12), pady=4)
        ttk.Button(config, text="Guardar catalogo", style="Compact.TButton", command=self.save_lubricant_product_config).grid(row=5, column=0, columnspan=2, sticky=W, pady=(8, 0))

        adjust = ttk.LabelFrame(self.lubricants_tab, text="Salida manual / ajuste", padding=10)
        adjust.pack(fill=X, pady=(0, 8))
        ttk.Label(adjust, text="Lubricante").pack(side=LEFT)
        self.lubricant_adjust_product_combo = ttk.Combobox(adjust, textvariable=self.lubricant_adjust_vars["product"], state="readonly", width=28)
        self.lubricant_adjust_product_combo.pack(side=LEFT, padx=(4, 10))
        ttk.Label(adjust, text="Litros").pack(side=LEFT)
        ttk.Entry(adjust, textvariable=self.lubricant_adjust_vars["liters"], width=10).pack(side=LEFT, padx=(4, 10))
        ttk.Label(adjust, text="Referencia").pack(side=LEFT)
        ttk.Entry(adjust, textvariable=self.lubricant_adjust_vars["reference"], width=20).pack(side=LEFT, padx=(4, 10))
        ttk.Label(adjust, text="Notas").pack(side=LEFT)
        ttk.Entry(adjust, textvariable=self.lubricant_adjust_vars["notes"], width=28).pack(side=LEFT, padx=(4, 10))
        ttk.Button(adjust, text="Registrar salida", style="Danger.TButton", command=self.save_lubricant_manual_output).pack(side=LEFT)
        ttk.Button(adjust, text="Ajuste positivo", style="Secondary.TButton", command=self.save_lubricant_positive_adjustment).pack(side=LEFT, padx=(8, 0))

        filters = ttk.Frame(self.lubricants_tab)
        filters.pack(fill=X, pady=(0, 8))
        ttk.Label(filters, text="Desde").pack(side=LEFT)
        ttk.Entry(filters, textvariable=self.lubricant_start, width=12).pack(side=LEFT, padx=(4, 10))
        ttk.Label(filters, text="Hasta").pack(side=LEFT)
        ttk.Entry(filters, textvariable=self.lubricant_end, width=12).pack(side=LEFT, padx=(4, 10))
        ttk.Button(filters, text="Actualizar", style="Compact.TButton", command=self.refresh_lubricants).pack(side=LEFT)
        ttk.Button(filters, text="Recalcular consumo bitacora", style="Secondary.TButton", command=self.rebuild_lubricant_consumption).pack(side=LEFT, padx=(8, 0))

        order_frame = ttk.LabelFrame(self.lubricants_tab, text="Pedido calculado de lubricantes", padding=8)
        order_frame.pack(fill=X, pady=(0, 8))
        order_controls = ttk.Frame(order_frame, style="Toolbar.TFrame")
        order_controls.pack(fill=X, pady=(0, 8))
        ttk.Label(order_controls, text="Fecha base").pack(side=LEFT)
        ttk.Entry(order_controls, textvariable=self.lubricant_order_anchor, width=12).pack(side=LEFT, padx=(4, 10))
        ttk.Button(order_controls, text="Actualizar pedido", style="Compact.TButton", command=self.refresh_lubricant_order).pack(side=LEFT)
        ttk.Button(order_controls, text="Exportar pedido Excel", style="Secondary.TButton", command=self.export_lubricant_order_excel_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Label(
            order_controls,
            text="Incluye consumo real, servicios programados y reserva de 5% por semana.",
            style="Muted.TLabel",
        ).pack(side=LEFT, padx=(12, 0))
        order_cols = ("lubricante", "stock", "semana", "pedido_sem", "tambos_sem", "quincena", "pedido_15", "tambos_15", "mes", "pedido_mes", "tambos_mes", "servicios")
        self.lubricant_order_tree = ttk.Treeview(order_frame, columns=order_cols, show="headings", height=8)
        order_heads = ["Lubricante", "Stock L", "Cons.7d", "Ped.7d", "Tambos 7d", "Cons.15d", "Ped.15d", "Tambos 15d", "Cons.30d", "Ped.30d", "Tambos 30d", "Serv.30d"]
        order_widths = [165, 65, 62, 70, 75, 70, 75, 82, 72, 78, 88, 70]
        for col, head, width in zip(order_cols, order_heads, order_widths):
            self.lubricant_order_tree.heading(col, text=head)
            self.lubricant_order_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.lubricant_order_tree)
        self.lubricant_order_tree.pack(fill=X)

        machine_frame = ttk.LabelFrame(self.lubricants_tab, text="Consumo por maquina y sistema", padding=8)
        machine_frame.pack(fill=X, pady=(0, 8))
        machine_cols = ("equipo", "sistema", "lubricante", "servicio", "fechas", "cons7", "mas7", "t7", "cons15", "mas15", "t15", "cons30", "mas30", "t30")
        self.lubricant_machine_tree = ttk.Treeview(machine_frame, columns=machine_cols, show="headings", height=7)
        machine_heads = ["Equipo", "Sistema", "Aceite", "Servicio", "Fechas", "Ped.7d L", "+5% 7d", "T 7d", "Ped.15d L", "+5% 15d", "T 15d", "Ped.30d L", "+5% 30d", "T 30d"]
        machine_widths = [70, 105, 150, 70, 155, 70, 60, 50, 75, 60, 55, 75, 62, 58]
        for col, head, width in zip(machine_cols, machine_heads, machine_widths):
            self.lubricant_machine_tree.heading(col, text=head)
            self.lubricant_machine_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.lubricant_machine_tree)
        self.lubricant_machine_tree.pack(fill=X)

        summary_frame = ttk.LabelFrame(self.lubricants_tab, text="Existencias y KPI de lubricantes", padding=8)
        summary_frame.pack(fill=X, pady=(0, 8))
        cols = ("lubricante", "existencia", "entradas", "consumo", "salidas", "minimo", "estatus")
        self.lubricant_stock_tree = ttk.Treeview(summary_frame, columns=cols, show="headings", height=8)
        heads = ["Lubricante", "Existencia L", "Entradas periodo", "Consumo bitacora", "Salidas manuales", "Minimo L", "Estatus"]
        widths = [210, 95, 110, 120, 115, 85, 100]
        for col, head, width in zip(cols, heads, widths):
            self.lubricant_stock_tree.heading(col, text=head)
            self.lubricant_stock_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.lubricant_stock_tree)
        self.lubricant_stock_tree.pack(fill=X)

        movement_frame = ttk.LabelFrame(self.lubricants_tab, text="Movimientos", padding=8)
        movement_frame.pack(fill=BOTH, expand=True)
        move_cols = ("fecha", "tipo", "lubricante", "presentacion", "unidades", "litros", "ref", "equipo", "notas")
        self.lubricant_movement_tree = ttk.Treeview(movement_frame, columns=move_cols, show="headings", height=12)
        move_heads = ["Fecha", "Tipo", "Lubricante", "Presentacion", "Unid.", "Litros", "Referencia", "Equipo", "Notas"]
        move_widths = [88, 130, 190, 105, 70, 80, 125, 95, 280]
        for col, head, width in zip(move_cols, move_heads, move_widths):
            self.lubricant_movement_tree.heading(col, text=head)
            self.lubricant_movement_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.lubricant_movement_tree)
        y_scroll = ttk.Scrollbar(movement_frame, orient="vertical", command=self.lubricant_movement_tree.yview)
        self.lubricant_movement_tree.configure(yscrollcommand=y_scroll.set)
        self.lubricant_movement_tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        movement_frame.columnconfigure(0, weight=1)
        movement_frame.rowconfigure(0, weight=1)

    def build_requisitions(self) -> None:
        top = ttk.Frame(self.requisitions_tab)
        top.pack(fill=X, pady=(0, 8))

        form = ttk.LabelFrame(top, text="Encabezado de requisicion", padding=10)
        form.pack(side=LEFT, fill=X, expand=True, padx=(0, 8))
        self.requisition_vars = {
            "folio": tk.StringVar(value=self.repo.next_requisition_folio()),
            "request_date": tk.StringVar(value=today_iso()),
            "authorization_date": tk.StringVar(value=today_iso()),
            "equipment": tk.StringVar(value="PARA STOCK"),
            "cost_center": tk.StringVar(),
            "request_area": tk.StringVar(value="MTTO"),
            "location": tk.StringVar(value="PROVIDENCIA"),
            "requesting_unit": tk.StringVar(value="TALLER CENTRAL"),
            "operating_unit": tk.StringVar(value="PROVIDENCIA"),
            "priority": tk.StringVar(value="URGENTE"),
            "recommendation": tk.StringVar(value="ORIGINAL"),
            "status": tk.StringVar(value="Abierta"),
            "notes": tk.StringVar(),
        }
        self.requisition_equipment_combo = None
        fields = [
            ("Folio", "folio", 0, 0, "entry"),
            ("Fecha solicitada", "request_date", 0, 2, "entry"),
            ("Fecha autorizacion", "authorization_date", 0, 4, "entry"),
            ("Equipo", "equipment", 1, 0, "equipment"),
            ("Centro costos", "cost_center", 1, 2, "entry"),
            ("Area solicita", "request_area", 1, 4, "entry"),
            ("Ubicacion", "location", 2, 0, "entry"),
            ("Unidad solicita", "requesting_unit", 2, 2, "entry"),
            ("Unidad operativa", "operating_unit", 2, 4, "entry"),
            ("Prioridad", "priority", 3, 0, REQUISITION_PRIORITIES),
            ("Recomendacion", "recommendation", 3, 2, REQUISITION_RECOMMENDATIONS),
            ("Estatus", "status", 3, 4, REQUISITION_STATUS),
            ("Notas", "notes", 4, 0, "entry"),
        ]
        for label, key, row, col, kind in fields:
            ttk.Label(form, text=label).grid(row=row, column=col, sticky=W, padx=(0, 5), pady=4)
            if kind == "equipment":
                widget = ttk.Combobox(form, textvariable=self.requisition_vars[key], width=28)
                self.requisition_equipment_combo = widget
            elif isinstance(kind, list):
                widget = ttk.Combobox(form, textvariable=self.requisition_vars[key], values=kind, width=24)
            else:
                widget = ttk.Entry(form, textvariable=self.requisition_vars[key], width=28)
            span = 5 if key == "notes" else 1
            widget.grid(row=row, column=col + 1, columnspan=span, sticky="ew" if key == "notes" else W, padx=(0, 12), pady=4)
        for c in range(6):
            form.columnconfigure(c, weight=1 if c in (1, 3, 5) else 0)

        item_form = ttk.LabelFrame(top, text="Partida", padding=10)
        item_form.pack(side=LEFT, fill=X, expand=True)
        self.requisition_item_vars = {
            "quantity": tk.StringVar(value="1"),
            "unit": tk.StringVar(value="PZA"),
            "part_number": tk.StringVar(),
            "description": tk.StringVar(),
        }
        self.requisition_item_inventory_var = tk.StringVar(value="Existencia almacen: 0")
        self.requisition_item_vars["part_number"].trace_add("write", lambda *_args: self.update_requisition_item_inventory_preview())
        item_fields = [
            ("Cantidad", "quantity", 0, 0, "entry"),
            ("Unidad", "unit", 0, 2, REQUISITION_UNITS),
            ("No. parte", "part_number", 1, 0, "entry"),
            ("Descripcion", "description", 2, 0, "entry"),
        ]
        for label, key, row, col, kind in item_fields:
            ttk.Label(item_form, text=label).grid(row=row, column=col, sticky=W, padx=(0, 5), pady=4)
            if isinstance(kind, list):
                widget = ttk.Combobox(item_form, textvariable=self.requisition_item_vars[key], values=kind, width=18)
            else:
                widget = ttk.Entry(item_form, textvariable=self.requisition_item_vars[key], width=28)
            span = 3 if key == "description" else 1
            widget.grid(row=row, column=col + 1, columnspan=span, sticky="ew" if key == "description" else W, padx=(0, 12), pady=4)
        ttk.Label(item_form, textvariable=self.requisition_item_inventory_var, style="Muted.TLabel").grid(
            row=1,
            column=2,
            columnspan=2,
            sticky=W,
            padx=(0, 12),
            pady=4,
        )
        item_form.columnconfigure(1, weight=1)
        item_form.columnconfigure(3, weight=1)

        actions = ttk.LabelFrame(self.requisitions_tab, text="Acciones", padding=8)
        actions.pack(fill=X, pady=(0, 8))
        req_actions = ttk.Frame(actions, style="Toolbar.TFrame")
        req_actions.pack(fill=X, pady=(0, 6))
        file_actions = ttk.Frame(actions, style="Toolbar.TFrame")
        file_actions.pack(fill=X)
        ttk.Button(req_actions, text="Nueva requisicion", style="Compact.TButton", command=self.new_requisition).pack(side=LEFT)
        ttk.Button(req_actions, text="Guardar requisicion", style="Compact.TButton", command=self.save_requisition).pack(side=LEFT, padx=(8, 0))
        ttk.Button(req_actions, text="Autorizar", style="Compact.TButton", command=self.authorize_selected_requisition).pack(side=LEFT, padx=(8, 0))
        ttk.Button(req_actions, text="Marcar surtida", style="Compact.TButton", command=self.mark_selected_requisition_supplied).pack(side=LEFT, padx=(8, 0))
        ttk.Button(req_actions, text="Cancelar", style="Danger.TButton", command=self.cancel_selected_requisition_status).pack(side=LEFT, padx=(8, 0))
        ttk.Button(req_actions, text="Eliminar requisicion", style="Danger.TButton", command=self.delete_selected_requisition).pack(side=LEFT, padx=(8, 0))
        ttk.Button(req_actions, text="Nueva partida", style="Compact.TButton", command=self.new_requisition_item).pack(side=LEFT, padx=(18, 0))
        ttk.Button(req_actions, text="Guardar partida", style="Compact.TButton", command=self.save_requisition_item).pack(side=LEFT, padx=(8, 0))
        ttk.Button(req_actions, text="Eliminar partida", style="Danger.TButton", command=self.delete_selected_requisition_item).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="Importar Excel modelo", style="Secondary.TButton", command=self.import_requisition_excel_dialog).pack(side=LEFT)
        ttk.Button(file_actions, text="Generar PDF", style="Secondary.TButton", command=self.export_requisition_pdf_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="Generar Excel", style="Secondary.TButton", command=self.export_requisition_excel_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="PDF + Excel", style="Secondary.TButton", command=self.export_requisition_files_to_folder).pack(side=LEFT, padx=(8, 0))
        ttk.Button(file_actions, text="Abrir carpeta", style="Secondary.TButton", command=self.open_requisition_folder).pack(side=RIGHT)

        filter_start, filter_end = month_bounds()
        self.requisition_filter_start = tk.StringVar(value=filter_start)
        self.requisition_filter_end = tk.StringVar(value=filter_end)
        self.requisition_filter_status = tk.StringVar(value="Todas")
        self.requisition_filter_query = tk.StringVar(value="")
        self.requisition_filter_without_items = tk.BooleanVar(value=False)
        self.requisition_summary = tk.StringVar(value="")

        filters = ttk.LabelFrame(self.requisitions_tab, text="Filtros de requisiciones", padding=8)
        filters.pack(fill=X, pady=(0, 8))
        ttk.Label(filters, text="Desde").pack(side=LEFT)
        ttk.Entry(filters, textvariable=self.requisition_filter_start, width=12).pack(side=LEFT, padx=(4, 10))
        ttk.Label(filters, text="Hasta").pack(side=LEFT)
        ttk.Entry(filters, textvariable=self.requisition_filter_end, width=12).pack(side=LEFT, padx=(4, 10))
        ttk.Label(filters, text="Estatus").pack(side=LEFT)
        ttk.Combobox(
            filters,
            textvariable=self.requisition_filter_status,
            values=["Todas", "Abiertas", *REQUISITION_STATUS],
            state="readonly",
            width=13,
        ).pack(side=LEFT, padx=(4, 10))
        ttk.Label(filters, text="Buscar").pack(side=LEFT)
        req_search = ttk.Entry(filters, textvariable=self.requisition_filter_query, width=24)
        req_search.pack(side=LEFT, padx=(4, 8))
        req_search.bind("<Return>", lambda _e: self.refresh_requisitions())
        ttk.Checkbutton(
            filters,
            text="Solo sin partidas",
            variable=self.requisition_filter_without_items,
            command=self.refresh_requisitions,
        ).pack(side=LEFT, padx=(0, 8))
        ttk.Button(filters, text="Aplicar filtros", command=self.refresh_requisitions).pack(side=LEFT, padx=(0, 8))
        ttk.Button(filters, text="Exportar lista Excel", command=self.export_filtered_requisitions_excel).pack(side=LEFT, padx=(0, 8))
        ttk.Button(filters, text="Mostrar todo", command=self.clear_requisition_filters).pack(side=LEFT)
        ttk.Label(filters, textvariable=self.requisition_summary, foreground=MGA_MUTED).pack(side=RIGHT)

        lists = ttk.Frame(self.requisitions_tab)
        lists.pack(fill=BOTH, expand=True)
        left = ttk.LabelFrame(lists, text="Requisiciones", padding=6)
        left.pack(side=LEFT, fill=BOTH, expand=True, padx=(0, 8))
        columns = ("folio", "fecha", "ot", "equipo", "area", "prioridad", "estatus", "partidas")
        self.requisition_tree = ttk.Treeview(left, columns=columns, show="headings", height=14)
        heads = ["Folio", "Fecha", "OT", "Equipo", "Area", "Prioridad", "Estatus", "Partidas"]
        widths = [90, 90, 130, 120, 90, 85, 90, 70]
        for col, head, width in zip(columns, heads, widths):
            self.requisition_tree.heading(col, text=head)
            self.requisition_tree.column(col, width=width, anchor=W)
        self.requisition_tree.tag_configure("open", background="#eef6ff", foreground=MGA_TEXT)
        self.requisition_tree.tag_configure("authorized", background="#fff7d6", foreground="#7a4a00")
        self.requisition_tree.tag_configure("closed", background="#ecfdf3", foreground="#166534")
        self.requisition_tree.tag_configure("cancelled", background="#f1f5f9", foreground=MGA_MUTED)
        self.requisition_tree.tag_configure("empty", background="#ffe4e6", foreground="#8f1230")
        self.configure_status_tags(self.requisition_tree)
        self.requisition_tree.pack(fill=BOTH, expand=True)
        self.requisition_tree.bind("<<TreeviewSelect>>", lambda _e: self.load_selected_requisition(silent=True))
        self.requisition_tree.bind("<Double-1>", lambda _e: self.load_selected_requisition())

        right = ttk.LabelFrame(lists, text="Partidas de la requisicion", padding=6)
        right.pack(side=LEFT, fill=BOTH, expand=True)
        item_cols = ("cantidad", "unidad", "parte", "existencia", "descripcion")
        self.requisition_item_tree = ttk.Treeview(right, columns=item_cols, show="headings", height=14)
        item_heads = ["Cant.", "Unidad", "No. parte", "Exist.", "Descripcion"]
        item_widths = [65, 75, 130, 75, 390]
        for col, head, width in zip(item_cols, item_heads, item_widths):
            self.requisition_item_tree.heading(col, text=head)
            self.requisition_item_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.requisition_item_tree)
        self.requisition_item_tree.pack(fill=BOTH, expand=True)
        self.requisition_item_tree.bind("<<TreeviewSelect>>", lambda _e: self.load_selected_requisition_item(silent=True))
        self.requisition_item_tree.bind("<Double-1>", lambda _e: self.load_selected_requisition_item())

    def build_monthly_report(self) -> None:
        selector = ttk.LabelFrame(self.monthly_report_tab, text="Reporte mensual PowerPoint", padding=12)
        selector.pack(fill=X, pady=(0, 10))

        ttk.Label(selector, text="Mes").grid(row=0, column=0, sticky=W, padx=(0, 5), pady=4)
        ttk.Combobox(
            selector,
            textvariable=self.monthly_month,
            values=MONTH_NAMES,
            state="readonly",
            width=16,
        ).grid(row=0, column=1, sticky=W, padx=(0, 18), pady=4)

        years = [str(year) for year in range(date.today().year - 3, date.today().year + 4)]
        ttk.Label(selector, text="Ano").grid(row=0, column=2, sticky=W, padx=(0, 5), pady=4)
        ttk.Combobox(
            selector,
            textvariable=self.monthly_year,
            values=years,
            state="readonly",
            width=10,
        ).grid(row=0, column=3, sticky=W, padx=(0, 18), pady=4)

        ttk.Button(selector, text="Ejecutivo PDF", command=self.export_executive_monthly_report_to_folder).grid(row=0, column=4, sticky=W, padx=(0, 8), pady=4)
        ttk.Button(selector, text="PowerPoint", command=self.export_monthly_report_to_folder).grid(row=0, column=5, sticky=W, padx=(0, 8), pady=4)
        ttk.Button(selector, text="KPI aceites PDF", command=self.export_oil_report_pdf_to_folder).grid(row=0, column=6, sticky=W, padx=(0, 8), pady=4)
        ttk.Button(selector, text="Abrir carpeta", command=self.open_monthly_report_folder).grid(row=0, column=7, sticky=W, pady=4)

        ttk.Label(selector, text="Plantilla").grid(row=1, column=0, sticky=W, padx=(0, 5), pady=(10, 4))
        ttk.Entry(selector, textvariable=self.monthly_template_path, width=92).grid(row=1, column=1, columnspan=6, sticky="ew", padx=(0, 8), pady=(10, 4))
        ttk.Button(selector, text="Seleccionar", command=self.select_monthly_template).grid(row=1, column=7, sticky=W, pady=(10, 4))
        selector.columnconfigure(6, weight=1)

        info = ttk.LabelFrame(self.monthly_report_tab, text="Contenido que se actualiza", padding=12)
        info.pack(fill=X)
        ttk.Label(
            info,
            text=(
                "Usa la presentacion base adjunta, conserva logos/diseno y actualiza: "
                "portada, mes, KPI de barrenacion, KPI de rezagado, vida util de llantas, diesel acumulado y KPI de aceites."
                " El reporte ejecutivo PDF se genera automaticamente desde los datos del mes seleccionado."
            ),
            wraplength=980,
        ).pack(anchor=W)
        ttk.Label(
            info,
            text="Los archivos se guardan automaticamente en la carpeta Reportes_mensuales.",
            wraplength=980,
        ).pack(anchor=W, pady=(6, 0))

    def build_availability_report(self) -> None:
        header = ttk.LabelFrame(self.availability_tab, text="Encabezado editable", padding=10)
        header.pack(fill=X, pady=(0, 8))
        ttk.Label(header, text="Titulo izquierdo").grid(row=0, column=0, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(header, textvariable=self.availability_left_title, width=12).grid(row=0, column=1, sticky=W, padx=(0, 14), pady=4)
        ttk.Label(header, text="Proyecto").grid(row=0, column=2, sticky=W, padx=(0, 5), pady=4)
        ttk.Entry(header, textvariable=self.availability_project, width=42).grid(row=0, column=3, sticky="ew", padx=(0, 14), pady=4)
        ttk.Button(header, text="Guardar encabezado", style="Secondary.TButton", command=self.save_availability_header).grid(row=0, column=4, sticky=W, padx=(0, 8), pady=4)
        ttk.Button(header, text="Excel", style="Compact.TButton", command=self.export_availability_excel_to_folder).grid(row=0, column=5, sticky=W, padx=(0, 8), pady=4)
        ttk.Button(header, text="PDF", style="Compact.TButton", command=self.export_availability_pdf_to_folder).grid(row=0, column=6, sticky=W, padx=(0, 8), pady=4)
        ttk.Button(header, text="PDF + Excel", style="Compact.TButton", command=self.export_availability_files_to_folder).grid(row=0, column=7, sticky=W, pady=4)
        header.columnconfigure(3, weight=1)

        actions = ttk.LabelFrame(self.availability_tab, text="Renglones de disponibilidad", padding=8)
        actions.pack(fill=X, pady=(0, 8))
        ttk.Button(actions, text="Nuevo renglon", style="Compact.TButton", command=self.new_availability_row).pack(side=LEFT)
        ttk.Button(actions, text="Editar seleccionado", style="Secondary.TButton", command=self.edit_selected_availability_row).pack(side=LEFT, padx=(8, 0))
        ttk.Button(actions, text="Eliminar seleccionado", style="Danger.TButton", command=self.delete_selected_availability_row).pack(side=LEFT, padx=(8, 0))
        ttk.Button(actions, text="Subir", style="Secondary.TButton", command=lambda: self.move_selected_availability_row(-1)).pack(side=LEFT, padx=(8, 0))
        ttk.Button(actions, text="Bajar", style="Secondary.TButton", command=lambda: self.move_selected_availability_row(1)).pack(side=LEFT, padx=(8, 0))
        ttk.Button(actions, text="Cargar plantilla imagen", style="Secondary.TButton", command=self.reset_availability_template).pack(side=LEFT, padx=(8, 0))

        table_frame = ttk.LabelFrame(self.availability_tab, text="Vista editable para Excel y PDF", padding=6)
        table_frame.pack(fill=BOTH, expand=True)
        columns = ("categoria", "equipo", "eco", "condicion", "observaciones", "resaltar")
        self.availability_tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=22)
        headings = ["Categoria", "Equipo", "No ECO", "Condicion", "Observaciones", "Obs. amarillo"]
        widths = [155, 210, 90, 145, 560, 95]
        for col, head, width in zip(columns, headings, widths):
            self.availability_tree.heading(col, text=head)
            self.availability_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.availability_tree)
        self.availability_tree.tag_configure("availability-highlight", background="#fff59d", foreground=MGA_TEXT)
        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.availability_tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.availability_tree.xview)
        self.availability_tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.availability_tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)
        self.availability_tree.bind("<<TreeviewSelect>>", lambda _e: self.track_selected_availability_row())
        self.availability_tree.bind("<Double-1>", lambda _e: self.edit_selected_availability_row())

    def build_config(self) -> None:
        form = ttk.LabelFrame(self.config_tab, text="Parametros generales del sistema", padding=14)
        form.pack(fill=X, pady=(0, 10))
        self.config_vars = {}
        for idx, (label, key, _kind, help_text) in enumerate(CONFIG_FIELDS):
            self.config_vars[key] = tk.StringVar()
            ttk.Label(form, text=label).grid(row=idx, column=0, sticky=W, padx=(0, 8), pady=6)
            ttk.Entry(form, textvariable=self.config_vars[key], width=24).grid(row=idx, column=1, sticky=W, padx=(0, 14), pady=6)
            ttk.Label(form, text=help_text, foreground=MGA_MUTED).grid(row=idx, column=2, sticky=W, pady=6)
        form.columnconfigure(2, weight=1)

        actions = ttk.LabelFrame(self.config_tab, text="Acciones", padding=10)
        actions.pack(fill=X, pady=(0, 10))
        ttk.Button(actions, text="Guardar configuracion", command=self.save_config).pack(side=LEFT)
        ttk.Button(actions, text="Restaurar valores base", command=self.reset_config_defaults).pack(side=LEFT, padx=(8, 0))
        ttk.Button(actions, text="Recargar", command=self.load_config_values).pack(side=LEFT, padx=(8, 0))

        info = ttk.LabelFrame(self.config_tab, text="Impacto", padding=12)
        info.pack(fill=X)
        ttk.Label(
            info,
            text=(
                "Estos parametros afectan KPI, disponibilidad/utilizacion objetivo, calculo de horas periodo, "
                "alertas, formatos KPI y reportes exportados. No modifican capturas historicas."
            ),
            wraplength=1000,
        ).pack(anchor=W)
        self.load_config_values()

    def build_equipment(self) -> None:
        form = ttk.LabelFrame(self.equipment_tab, text="Alta rapida", padding=12)
        form.pack(fill=X)
        self.eq_code = tk.StringVar()
        self.eq_desc = tk.StringVar()
        self.eq_family = tk.StringVar()
        self.eq_component = tk.StringVar(value="MOTOR")
        self.eq_meter_type = tk.StringVar(value="MOTOR")
        self.eq_interval = tk.StringVar(value="250")
        items = [
            ("No. economico", self.eq_code),
            ("Descripcion", self.eq_desc),
            ("Familia", self.eq_family),
            ("Componente", self.eq_component),
            ("Tipo hor.", self.eq_meter_type),
            ("Intervalo PM", self.eq_interval),
        ]
        for idx, (label, var) in enumerate(items):
            row_idx = idx // 3
            col_idx = (idx % 3) * 2
            ttk.Label(form, text=label).grid(row=row_idx, column=col_idx, sticky=W, padx=(0, 4), pady=4)
            ttk.Entry(form, textvariable=var, width=24).grid(row=row_idx, column=col_idx + 1, sticky="ew", padx=(0, 12), pady=4)
        action_row = ttk.Frame(form, style="Toolbar.TFrame")
        action_row.grid(row=2, column=0, columnspan=6, sticky=W, pady=(8, 0))
        ttk.Button(action_row, text="Guardar equipo", style="Compact.TButton", command=self.save_equipment).pack(side=LEFT)
        ttk.Button(action_row, text="Editar seleccionado", style="Secondary.TButton", command=self.edit_selected_equipment).pack(side=LEFT, padx=(8, 0))
        ttk.Button(action_row, text="Eliminar seleccionado", style="Danger.TButton", command=self.delete_selected_equipment).pack(side=LEFT, padx=(8, 0))
        for col in (1, 3, 5):
            form.columnconfigure(col, weight=1)

        catalog = ttk.Frame(self.equipment_tab)
        catalog.pack(fill=BOTH, expand=True, pady=10)

        equipment_box = ttk.LabelFrame(catalog, text="Equipos", padding=6)
        equipment_box.pack(side=LEFT, fill=BOTH, expand=True, padx=(0, 8))
        columns = ("codigo", "descripcion", "familia", "estatus")
        self.equipment_tree = ttk.Treeview(equipment_box, columns=columns, show="headings", height=18)
        for col, head, width in zip(columns, ["Codigo", "Descripcion", "Familia", "Estatus"], [105, 245, 155, 105]):
            self.equipment_tree.heading(col, text=head)
            self.equipment_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.equipment_tree)
        self.equipment_tree.pack(fill=BOTH, expand=True)
        self.equipment_tree.bind("<<TreeviewSelect>>", lambda _e: self.select_catalog_equipment())
        self.equipment_tree.bind("<Double-1>", lambda _e: self.edit_selected_equipment())

        component_box = ttk.LabelFrame(catalog, text="Componentes del equipo", padding=6)
        component_box.pack(side=LEFT, fill=BOTH, expand=True)
        self.catalog_equipment_label = tk.StringVar(value="Selecciona un equipo para ver sus componentes.")
        ttk.Label(component_box, textvariable=self.catalog_equipment_label, font=("Segoe UI", 9, "bold")).pack(anchor=W, pady=(0, 6))
        self.catalog_component_vars = {
            "name": tk.StringVar(value="MOTOR"),
            "meter_type": tk.StringVar(value="MOTOR"),
            "current_meter": tk.StringVar(value="0"),
            "last_service_meter": tk.StringVar(value="0"),
            "service_interval": tk.StringVar(value="250"),
            "daily_average": tk.StringVar(value="8"),
        }
        comp_form = ttk.Frame(component_box)
        comp_form.pack(fill=X, pady=(0, 6))
        comp_fields = [
            ("Componente", "name"),
            ("Tipo hor.", "meter_type"),
            ("Horometro", "current_meter"),
            ("Ultimo serv.", "last_service_meter"),
            ("Intervalo PM", "service_interval"),
            ("Prom. diario", "daily_average"),
        ]
        for idx, (label, key) in enumerate(comp_fields):
            row_idx = idx // 2
            col_idx = (idx % 2) * 2
            ttk.Label(comp_form, text=label).grid(row=row_idx, column=col_idx, sticky=W, padx=(0, 4), pady=3)
            if key == "meter_type":
                widget = ttk.Combobox(
                    comp_form,
                    textvariable=self.catalog_component_vars[key],
                    values=[item for item in METER_TYPE_PREFERRED_ORDER if item != "HOROMETRO"] + ["HOROMETRO"],
                    width=20,
                )
            else:
                widget = ttk.Entry(comp_form, textvariable=self.catalog_component_vars[key], width=22)
            widget.grid(row=row_idx, column=col_idx + 1, sticky="ew", padx=(0, 10), pady=3)
        for col in (1, 3):
            comp_form.columnconfigure(col, weight=1)

        comp_actions = ttk.Frame(component_box, style="Toolbar.TFrame")
        comp_actions.pack(fill=X, pady=(0, 6))
        ttk.Button(comp_actions, text="Nuevo componente", style="Secondary.TButton", command=self.new_catalog_component).pack(side=LEFT)
        ttk.Button(comp_actions, text="Guardar componente", style="Compact.TButton", command=self.save_catalog_component).pack(side=LEFT, padx=(8, 0))
        ttk.Button(comp_actions, text="Eliminar componente", style="Danger.TButton", command=self.delete_selected_catalog_component).pack(side=LEFT, padx=(8, 0))

        comp_columns = ("componente", "tipo", "actual", "ultimo", "intervalo", "promedio")
        self.component_catalog_tree = ttk.Treeview(component_box, columns=comp_columns, show="headings", height=10)
        comp_heads = ["Componente", "Tipo", "Horometro", "Ultimo serv.", "Intervalo", "Prom. diario"]
        comp_widths = [140, 95, 85, 85, 75, 85]
        for col, head, width in zip(comp_columns, comp_heads, comp_widths):
            self.component_catalog_tree.heading(col, text=head)
            self.component_catalog_tree.column(col, width=width, anchor=W)
        self.configure_status_tags(self.component_catalog_tree)
        self.component_catalog_tree.pack(fill=BOTH, expand=True)
        self.component_catalog_tree.bind("<<TreeviewSelect>>", lambda _e: self.load_selected_catalog_component(silent=True))
        self.component_catalog_tree.bind("<Double-1>", lambda _e: self.load_selected_catalog_component())

    def refresh_all(self) -> None:
        self.load_config_values()
        self.refresh_equipment()
        self.refresh_dashboard()
        self.refresh_kpi_format()
        self.refresh_bitacora()
        self.refresh_history()
        self.refresh_tires()
        self.refresh_work_orders()
        self.refresh_services()
        self.refresh_weekly_plan()
        self.refresh_filter_parts()
        self.refresh_lubricants()
        self.refresh_requisitions()
        self.refresh_availability_report()
        self.refresh_home()

    def refresh_equipment(self) -> None:
        equipment = self.repo.equipment()
        self.equipment_map = {f"{row['code']} - {row['description']}": row["id"] for row in equipment}
        values = list(self.equipment_map.keys())
        if self.equipment_combo:
            self.equipment_combo["values"] = values
            if values and not self.capture_vars["equipment"].get():
                self.capture_vars["equipment"].set(values[0])
        if hasattr(self, "bitacora_equipment_combo"):
            self.bitacora_equipment_map = {"Todos los equipos": None}
            self.bitacora_equipment_map.update(self.equipment_map)
            bitacora_values = list(self.bitacora_equipment_map.keys())
            self.bitacora_equipment_combo["values"] = bitacora_values
            if self.bitacora_equipment.get() not in self.bitacora_equipment_map:
                self.bitacora_equipment.set("Todos los equipos")
        if hasattr(self, "history_equipment_combo"):
            self.history_equipment_map = {
                f"{row['code']} - {row['description']}": row["id"]
                for row in equipment
                if is_real_equipment_code(row["code"])
            }
            history_values = list(self.history_equipment_map.keys())
            self.history_equipment_combo["values"] = history_values
            if history_values and self.history_equipment.get() not in self.history_equipment_map:
                self.history_equipment.set(history_values[0])
        if hasattr(self, "tire_equipment_combo"):
            self.tire_equipment_map = self.equipment_map.copy()
            tire_equipment_values = list(self.tire_equipment_map.keys())
            self.tire_equipment_combo["values"] = tire_equipment_values
            self.tire_event_equipment_combo["values"] = tire_equipment_values
            if hasattr(self, "tire_filter_equipment_combo"):
                self.tire_filter_equipment_map = {"Todos los equipos": None}
                self.tire_filter_equipment_map.update(self.tire_equipment_map)
                tire_filter_values = list(self.tire_filter_equipment_map.keys())
                self.tire_filter_equipment_combo["values"] = tire_filter_values
                if self.tire_filter_equipment.get() not in self.tire_filter_equipment_map:
                    self.tire_filter_equipment.set(tire_equipment_values[0] if tire_equipment_values else "Todos los equipos")
            if hasattr(self, "tire_ppt_equipment_combo"):
                self.tire_ppt_equipment_combo["values"] = tire_equipment_values
            if tire_equipment_values and not self.tire_vars["equipment"].get():
                self.tire_vars["equipment"].set(tire_equipment_values[0])
            if tire_equipment_values and not self.tire_event_vars["equipment"].get():
                self.tire_event_vars["equipment"].set(tire_equipment_values[0])
            if tire_equipment_values and not self.tire_ppt_equipment.get():
                self.tire_ppt_equipment.set(tire_equipment_values[0])
        if hasattr(self, "work_order_equipment_combo"):
            self.work_order_equipment_map = {"": None}
            self.work_order_equipment_map.update(self.equipment_map)
            self.work_order_equipment_combo["values"] = list(self.work_order_equipment_map.keys())
        if hasattr(self, "service_equipment_combo"):
            service_equipment = self.repo.service_equipment()
            self.service_equipment_map = {"Todos": None}
            self.service_equipment_map.update(
                {f"{row['code']} - {row['description']}": row["id"] for row in service_equipment}
            )
            service_equipment_values = list(self.service_equipment_map.keys())
            self.service_equipment_combo["values"] = service_equipment_values
            if self.service_equipment.get() not in self.service_equipment_map:
                self.service_equipment.set("Todos")
        if hasattr(self, "filter_equipment_combo"):
            self.filter_equipment_map = self.equipment_map.copy()
            filter_values = list(self.filter_equipment_map.keys())
            self.filter_equipment_combo["values"] = filter_values
            if filter_values and self.filter_vars["equipment"].get() not in self.filter_equipment_map:
                self.filter_vars["equipment"].set(filter_values[0])
        if hasattr(self, "requisition_equipment_combo"):
            equipment_codes = [row["code"] for row in equipment]
            values = ["PARA STOCK", "TALLER"] + equipment_codes
            self.requisition_equipment_combo["values"] = values
        if hasattr(self, "equipment_tree"):
            selected_iid = f"eq-{self.selected_catalog_equipment_id}" if self.selected_catalog_equipment_id else ""
            for item in self.equipment_tree.get_children():
                self.equipment_tree.delete(item)
            for idx, row in enumerate(equipment):
                self.equipment_tree.insert(
                    "",
                    END,
                    iid=f"eq-{row['id']}",
                    tags=self.tree_row_tags(idx, row["status"]),
                    values=(row["code"], row["description"], row["family"], row["status"]),
                )
            if selected_iid and self.equipment_tree.exists(selected_iid):
                self.select_tree_item(self.equipment_tree, selected_iid)
            elif equipment:
                default_equipment = next((row for row in equipment if is_real_equipment_code(row["code"])), equipment[0])
                self.selected_catalog_equipment_id = default_equipment["id"]
                self.select_tree_item(self.equipment_tree, f"eq-{default_equipment['id']}")
            else:
                self.selected_catalog_equipment_id = None
            self.refresh_component_catalog()
        self.refresh_component_combo()

    def refresh_component_combo(self) -> None:
        if not self.component_combo:
            return
        equipment_id = self.equipment_map.get(self.capture_vars["equipment"].get())
        comps = self.repo.components(equipment_id) if equipment_id else []
        self.component_map = {row["name"]: row["id"] for row in comps}
        values = list(self.component_map.keys())
        self.component_combo["values"] = values
        if values:
            self.capture_vars["component"].set(values[0])
        else:
            self.capture_vars["component"].set("")
        self.autofill_capture_hi()

    def current_catalog_equipment_id(self) -> int | None:
        if hasattr(self, "equipment_tree"):
            selected_id = self._selected_record_id(self.equipment_tree, "eq-")
            if selected_id:
                self.selected_catalog_equipment_id = selected_id
        return self.selected_catalog_equipment_id

    def select_catalog_equipment(self) -> None:
        equipment_id = self._selected_record_id(self.equipment_tree, "eq-")
        if not equipment_id:
            return
        if equipment_id != self.selected_catalog_equipment_id:
            self.selected_catalog_component_id = None
            self.new_catalog_component(clear_selection=False)
        self.selected_catalog_equipment_id = equipment_id
        self.refresh_component_catalog()

    def refresh_component_catalog(self) -> None:
        if not hasattr(self, "component_catalog_tree"):
            return
        equipment_id = self.current_catalog_equipment_id()
        for item in self.component_catalog_tree.get_children():
            self.component_catalog_tree.delete(item)
        if not equipment_id:
            self.catalog_equipment_label.set("Selecciona un equipo para ver sus componentes.")
            self.new_catalog_component(clear_selection=False)
            return
        equipment = self.repo.equipment_by_id(equipment_id)
        if not equipment:
            self.catalog_equipment_label.set("No se encontro el equipo seleccionado.")
            self.new_catalog_component(clear_selection=False)
            return
        self.catalog_equipment_label.set(f"{equipment['code']} - {equipment['description'] or 'SIN DESCRIPCION'}")
        components = self.repo.components(equipment_id)
        for idx, row in enumerate(components):
            self.component_catalog_tree.insert(
                "",
                END,
                iid=f"catcomp-{row['id']}",
                tags=self.tree_row_tags(idx),
                values=(
                    row["name"],
                    meter_type_label(row["meter_type"], row["name"]),
                    f"{(row['current_meter'] or 0):.1f}",
                    f"{(row['last_service_meter'] or 0):.1f}",
                    f"{(row['service_interval'] or 0):.1f}",
                    f"{(row['daily_average'] or 0):.1f}",
                ),
            )
        selected_iid = f"catcomp-{self.selected_catalog_component_id}" if self.selected_catalog_component_id else ""
        if selected_iid and self.component_catalog_tree.exists(selected_iid):
            self.select_tree_item(self.component_catalog_tree, selected_iid)
            self.load_selected_catalog_component(silent=True)
        else:
            self.selected_catalog_component_id = None
            self.new_catalog_component(clear_selection=False)

    def new_catalog_component(self, clear_selection: bool = True) -> None:
        self.selected_catalog_component_id = None
        if clear_selection and hasattr(self, "component_catalog_tree"):
            self.component_catalog_tree.selection_remove(self.component_catalog_tree.selection())
        if hasattr(self, "catalog_component_vars"):
            defaults = {
                "name": "MOTOR",
                "meter_type": "MOTOR",
                "current_meter": "0",
                "last_service_meter": "0",
                "service_interval": "250",
                "daily_average": "8",
            }
            for key, value in defaults.items():
                self.catalog_component_vars[key].set(value)

    def load_selected_catalog_component(self, silent: bool = False) -> None:
        component_id = self._selected_record_id(self.component_catalog_tree, "catcomp-")
        if not component_id:
            if not silent:
                messagebox.showwarning(APP_NAME, "Selecciona un componente.")
            return
        row = self.repo.component_by_id(component_id)
        if not row:
            return
        self.selected_catalog_component_id = component_id
        self.selected_catalog_equipment_id = row["equipment_id"]
        values = {
            "name": row["name"],
            "meter_type": meter_type_label(row["meter_type"], row["name"]),
            "current_meter": f"{(row['current_meter'] or 0):g}",
            "last_service_meter": f"{(row['last_service_meter'] or 0):g}",
            "service_interval": f"{(row['service_interval'] or 0):g}",
            "daily_average": f"{(row['daily_average'] or 0):g}",
        }
        for key, value in values.items():
            self.catalog_component_vars[key].set(value)

    def catalog_component_data(self) -> dict:
        name = self.catalog_component_vars["name"].get().strip().upper()
        if not name:
            raise ValueError("Captura el nombre del componente.")
        current_meter = parse_float(self.catalog_component_vars["current_meter"].get(), 0) or 0
        last_service = parse_float(self.catalog_component_vars["last_service_meter"].get(), 0) or 0
        interval = parse_float(self.catalog_component_vars["service_interval"].get(), 250) or 250
        daily_average = parse_float(self.catalog_component_vars["daily_average"].get(), 8) or 8
        if interval <= 0:
            raise ValueError("El intervalo PM debe ser mayor a cero.")
        if daily_average <= 0:
            raise ValueError("El promedio diario debe ser mayor a cero.")
        return {
            "name": name,
            "meter_type": self.catalog_component_vars["meter_type"].get(),
            "current_meter": current_meter,
            "last_service_meter": last_service,
            "service_interval": interval,
            "daily_average": daily_average,
        }

    def save_catalog_component(self) -> None:
        equipment_id = self.current_catalog_equipment_id()
        if not equipment_id:
            messagebox.showwarning(APP_NAME, "Selecciona un equipo para guardar el componente.")
            return
        try:
            data = self.catalog_component_data()
            if self.selected_catalog_component_id:
                self.repo.update_component(
                    self.selected_catalog_component_id,
                    data["name"],
                    data["meter_type"],
                    data["current_meter"],
                    data["last_service_meter"],
                    data["service_interval"],
                    data["daily_average"],
                )
            else:
                self.selected_catalog_component_id = self.repo.add_component(
                    equipment_id,
                    data["name"],
                    data["current_meter"],
                    data["last_service_meter"],
                    data["service_interval"],
                    data["daily_average"],
                    data["meter_type"],
                )
            self.refresh_all()
            messagebox.showinfo(APP_NAME, "Componente guardado.")
        except sqlite3.IntegrityError:
            messagebox.showerror(APP_NAME, "Ya existe un componente con ese nombre para el equipo seleccionado.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def delete_selected_catalog_component(self) -> None:
        if not self.require_role("Administrador"):
            return
        component_id = self.selected_catalog_component_id or self._selected_record_id(self.component_catalog_tree, "catcomp-")
        if not component_id:
            messagebox.showwarning(APP_NAME, "Selecciona un componente para eliminar.")
            return
        row = self.repo.component_by_id(component_id)
        if not row:
            return
        confirmed = messagebox.askyesno(
            APP_NAME,
            "Se quitara este componente de captura y preventivos.\n"
            "Las capturas y OT historicas conservan el equipo; el componente queda archivado.\n\n"
            f"Equipo: {row['equipment_code']} - {row['equipment_description']}\n"
            f"Componente: {row['name']}\n\n"
            "Deseas continuar?",
        )
        if not confirmed:
            return
        try:
            self.repo.delete_component(component_id)
            self.selected_catalog_component_id = None
            self.refresh_all()
            messagebox.showinfo(APP_NAME, "Componente eliminado del catalogo activo.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def load_config_values(self) -> None:
        if not getattr(self, "config_vars", None):
            return
        for _label, key, _kind, _help in CONFIG_FIELDS:
            self.config_vars[key].set(self.repo.setting(key, CONFIG_DEFAULTS.get(key, "")))

    def save_config(self) -> None:
        if not getattr(self, "config_vars", None):
            return
        values: dict[str, str] = {}
        for label, key, kind, _help in CONFIG_FIELDS:
            value = self.config_vars[key].get().strip()
            if kind == "float":
                number = parse_float(value)
                if number is None or number < 0:
                    messagebox.showwarning(APP_NAME, f"Captura un valor numerico valido para: {label}")
                    return
                if key in {"META_DISPONIBILIDAD", "META_UTILIZACION"} and number > 100:
                    messagebox.showwarning(APP_NAME, f"La meta de porcentaje no debe ser mayor a 100: {label}")
                    return
                value = f"{number:g}"
            elif not value:
                value = CONFIG_DEFAULTS.get(key, "")
            values[key] = value
        try:
            for key, value in values.items():
                self.repo.set_setting(key, value)
            self.refresh_dashboard()
            self.refresh_kpi_format()
            self.refresh_bitacora()
            self.refresh_services()
            self.refresh_weekly_plan()
            self.refresh_alerts()
            messagebox.showinfo(APP_NAME, "Configuracion guardada.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo guardar configuracion:\n{exc}")

    def reset_config_defaults(self) -> None:
        if not messagebox.askyesno(APP_NAME, "Se restauraran las metas y parametros base. Deseas continuar?"):
            return
        try:
            for key, value in CONFIG_DEFAULTS.items():
                self.repo.set_setting(key, value)
            self.load_config_values()
            self.refresh_dashboard()
            self.refresh_kpi_format()
            self.refresh_bitacora()
            self.refresh_services()
            self.refresh_weekly_plan()
            self.refresh_alerts()
            messagebox.showinfo(APP_NAME, "Valores base restaurados.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo restaurar configuracion:\n{exc}")

    def capture_date_values(self) -> list[str]:
        dates = set(date_options_around(self.capture_vars["work_date"].get() if hasattr(self, "capture_vars") else None))
        dates.update(self.repo.capture_dates())
        current = self.capture_vars["work_date"].get() if hasattr(self, "capture_vars") else ""
        if current:
            dates.add(current)
        return sorted(dates, reverse=True)

    def refresh_capture_date_combo(self) -> None:
        if hasattr(self, "capture_date_combo") and self.capture_date_combo:
            self.capture_date_combo["values"] = self.capture_date_values()

    def autofill_capture_hi(self) -> None:
        if not hasattr(self, "capture_vars"):
            return
        current_hi = self.capture_vars["hi"].get().strip()
        last_auto_hi = getattr(self, "capture_last_auto_hi", "")
        if current_hi and current_hi != last_auto_hi:
            return
        equipment_id = self.equipment_map.get(self.capture_vars["equipment"].get())
        if not equipment_id:
            return
        component_id = self.component_map.get(self.capture_vars["component"].get())
        meter = self.repo.previous_horometer(
            equipment_id,
            component_id,
            self.capture_vars["work_date"].get(),
            self.capture_vars["shift"].get(),
        )
        value = "" if meter is None else f"{meter:g}"
        self.capture_last_auto_hi = value
        self.capture_vars["hi"].set(value)
        self.update_capture_worked_hours()

    def update_capture_worked_hours(self) -> None:
        if not hasattr(self, "capture_vars") or getattr(self, "capture_updating_worked", False):
            return
        hi = parse_float(self.capture_vars["hi"].get())
        hf = parse_float(self.capture_vars["hf"].get())
        current = self.capture_vars["worked_hours"].get().strip()
        last_auto = getattr(self, "capture_last_auto_worked", "")
        try:
            self.capture_updating_worked = True
            if hi is None or hf is None:
                if current == last_auto:
                    self.capture_vars["worked_hours"].set("")
                    self.capture_last_auto_worked = ""
                return
            value = f"{max(hf - hi, 0):g}"
            self.capture_last_auto_worked = value
            self.capture_vars["worked_hours"].set(value)
        finally:
            self.capture_updating_worked = False

    def refresh_dashboard(self) -> None:
        start, end = self.start_var.get(), self.end_var.get()
        data = self.repo.dashboard(start, end)
        self.kpi_vars["Disponibilidad"].set(f"{data['availability']:.1f}%")
        self.kpi_vars["Utilizacion"].set(f"{data['utilization']:.1f}%")
        self.kpi_vars["TMEF / MTBF"].set(f"{data['tmef']:.1f} h")
        self.kpi_vars["TMPR / MTTR"].set(f"{data['tmpr']:.1f} h")
        self.kpi_vars["Cumplimiento PM"].set(f"{data['pm_compliance']:.1f}%")
        self.kpi_vars["Cumpl. plan"].set(f"{data['schedule_compliance']:.1f}%")
        self.kpi_vars["Horas trabajadas"].set(f"{data['worked']:.1f}")
        self.kpi_vars["Horas MP"].set(f"{data['mp']:.1f}")
        self.kpi_vars["Horas MC"].set(f"{data['mc']:.1f}")
        self.kpi_vars["Aceite L"].set(f"{data['oil']:.1f}")
        for item in self.capture_tree.get_children():
            self.capture_tree.delete(item)
        for idx, row in enumerate(self.repo.capture_rows(start, end)):
            self.capture_tree.insert(
                "",
                END,
                iid=f"dashcap-{row['id']}",
                tags=self.tree_row_tags(idx, row["status"]),
                values=(
                    row["work_date"], row["shift"], row["code"], row["description"], row["component"],
                    row["hf"], row["worked_hours"], row["mp_hours"], row["mc_hours"],
                    row["fault"], row["observations"],
                ),
            )
        self.refresh_alerts()

    def refresh_alerts(self) -> None:
        if not hasattr(self, "alert_tree"):
            return
        start, end = self.start_var.get(), self.end_var.get()
        for item in self.alert_tree.get_children():
            self.alert_tree.delete(item)
        self.alert_action_map = {}
        try:
            alerts = self.repo.system_alerts(start, end)
        except Exception as exc:
            alerts = [("ALTA", "Sistema", f"No se pudo revisar alertas: {exc}", "Revisar datos del periodo.")]
        counts: dict[str, int] = {}
        for idx, alert in enumerate(alerts):
            level, module, detail, action = alert[:4]
            target_type = alert[4] if len(alert) > 4 else ""
            target_id = alert[5] if len(alert) > 5 else ""
            counts[level] = counts.get(level, 0) + 1
            iid = f"alert-{idx}"
            self.alert_action_map[iid] = (target_type, target_id)
            self.alert_tree.insert("", END, iid=iid, values=(level, module, detail, action), tags=(level,))
        if counts.get("ALTA"):
            summary = f"{counts['ALTA']} alerta(s) alta(s)"
        elif counts.get("MEDIA"):
            summary = f"{counts['MEDIA']} alerta(s) media(s)"
        elif counts.get("BAJA"):
            summary = f"{counts['BAJA']} aviso(s) bajo(s)"
        else:
            summary = "Sin alertas criticas"
        if self.last_backup_path:
            summary = f"{summary} | Respaldo: {self.last_backup_path.name}"
        self.alert_summary_var.set(summary)
        if hasattr(self, "backup_status_var"):
            self.backup_status_var.set(self.backup_status_text())

    def select_tree_item(self, tree: ttk.Treeview, iid: str) -> bool:
        if not tree.exists(iid):
            return False
        tree.selection_set(iid)
        tree.focus(iid)
        tree.see(iid)
        return True

    def open_selected_alert_target(self) -> None:
        if not hasattr(self, "alert_tree"):
            return
        selected = self.alert_tree.selection()
        if not selected:
            messagebox.showwarning(APP_NAME, "Selecciona una alerta para atender.")
            return
        target_type, target_id = self.alert_action_map.get(selected[0], ("", ""))
        if not target_type:
            messagebox.showinfo(APP_NAME, "Esta alerta no requiere abrir otro modulo.")
            return
        self.open_alert_target(target_type, target_id)

    def open_alert_target(self, target_type: str, target_id: str) -> None:
        try:
            if target_type == "dashboard":
                self.select_module(self.dashboard_tab_container)
            elif target_type == "capture":
                self.open_alert_capture(target_id)
            elif target_type == "capture_missing":
                self.open_alert_missing_capture(target_id)
            elif target_type == "service":
                self.open_alert_service(target_id)
            elif target_type == "requisition":
                self.open_requisition_by_id(int(target_id), clear_filters=True)
            elif target_type == "equipment":
                self.open_alert_equipment(target_id)
            elif target_type == "weekly_plan":
                self.select_module(self.weekly_plan_tab_container)
            else:
                messagebox.showinfo(APP_NAME, "La alerta no tiene una accion configurada.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo abrir la alerta:\n{exc}")
        finally:
            self.update_sidebar_active()

    def open_alert_capture(self, target_id: str) -> None:
        capture_id = int(target_id)
        if not self.select_module(self.dashboard_tab_container):
            return
        self.refresh_dashboard()
        if not self.select_tree_item(self.capture_tree, f"dashcap-{capture_id}"):
            messagebox.showwarning(APP_NAME, "No se encontro la captura dentro del periodo visible.")

    def open_alert_missing_capture(self, target_id: str) -> None:
        date_text, equipment_text = (target_id.split("|", 1) + [""])[:2]
        equipment_id = int(equipment_text) if equipment_text else None
        if not self.select_module(self.capture_tab_container):
            return
        if hasattr(self, "capture_vars"):
            self.capture_vars["work_date"].set(date_text)
            self.capture_vars["shift"].set("Turno 1")
            self.refresh_capture_date_combo()
            selected_equipment = next((label for label, value in self.equipment_map.items() if value == equipment_id), "")
            if selected_equipment:
                self.capture_vars["equipment"].set(selected_equipment)
                self.refresh_component_combo()
                self.autofill_capture_hi()
            for key in ("hi", "hf", "worked_hours", "fault", "wear"):
                self.capture_vars[key].set("")
            for key in ("mp_hours", "mc_hours", "standby_hours", "stops", "oil_liters", *OIL_DB_COLUMNS):
                self.capture_vars[key].set("0")
            self.capture_vars["status"].set("Disponible")
            if hasattr(self, "observations"):
                self.observations.delete("1.0", END)

    def open_alert_service(self, target_id: str) -> None:
        component_id = int(target_id)
        if not self.select_module(self.service_tab_container):
            return
        if hasattr(self, "service_start"):
            self.service_start.set(self.start_var.get())
            self.service_end.set(self.end_var.get())
        self.set_service_meter_type_selection(["Todos"])
        self.set_service_family_selection(["Todos"])
        if hasattr(self, "service_equipment"):
            self.service_equipment.set("Todos")
        self.refresh_services()
        if not self.select_tree_item(self.service_tree, f"svccomp-{component_id}"):
            messagebox.showwarning(APP_NAME, "No se encontro el preventivo en el cronograma visible.")

    def open_requisition_by_id(self, requisition_id: int, clear_filters: bool = False) -> bool:
        if not self.select_module(self.requisitions_tab_container):
            return False
        self.selected_requisition_id = requisition_id
        if clear_filters and hasattr(self, "requisition_filter_start"):
            self.requisition_filter_start.set("")
            self.requisition_filter_end.set("")
            self.requisition_filter_status.set("Todas")
            self.requisition_filter_query.set("")
            self.requisition_filter_without_items.set(False)
        self.refresh_requisitions()
        iid = f"req-{requisition_id}"
        if not hasattr(self, "requisition_tree") or not self.select_tree_item(self.requisition_tree, iid):
            messagebox.showwarning(APP_NAME, "No se encontro la requisicion en la lista.")
            return False
        self.load_selected_requisition(silent=True)
        return True

    def open_alert_equipment(self, target_id: str) -> None:
        equipment_id = int(target_id)
        if not self.select_module(self.equipment_tab_container):
            return
        self.refresh_equipment()
        if not self.select_tree_item(self.equipment_tree, f"eq-{equipment_id}"):
            messagebox.showwarning(APP_NAME, "No se encontro el equipo en catalogo.")

    def backup_status_text(self) -> str:
        try:
            files = backup_files(self.repo, 1)
            total = len(backup_files(self.repo))
            if not files:
                return "Respaldos: sin respaldos registrados."
            latest = files[0]
            stamp = datetime.fromtimestamp(latest.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
            size_mb = latest.stat().st_size / (1024 * 1024)
            return f"Respaldos: ultimo {latest.name} | {stamp} | {size_mb:.1f} MB | total {total}"
        except Exception as exc:
            return f"Respaldos: no se pudo leer historial ({exc})."

    def review_inconsistencies(self) -> None:
        start, end = self.start_var.get(), self.end_var.get()
        self.refresh_alerts()
        try:
            details = self.repo.system_inconsistency_details(start, end)
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo revisar inconsistencias:\n{exc}")
            return
        findings = [item for item in details if item["level"] != "OK"]
        counts: dict[str, int] = {}
        for item in findings:
            counts[item["level"]] = counts.get(item["level"], 0) + 1
        status = (
            f"Revision completa: {len(findings)} hallazgo(s) | "
            f"altas {counts.get('ALTA', 0)} | medias {counts.get('MEDIA', 0)} | bajas {counts.get('BAJA', 0)}"
        )
        if hasattr(self, "inconsistency_status_var"):
            self.inconsistency_status_var.set(status)
        for iid in self.alert_tree.get_children():
            values = self.alert_tree.item(iid, "values")
            if values and values[0] != "OK":
                self.select_tree_item(self.alert_tree, iid)
                break
        if findings:
            messagebox.showinfo(
                APP_NAME,
                f"{status}\n\n"
                "Selecciona una alerta y usa 'Atender alerta' para ir al registro.\n"
                "Puedes generar el detalle con 'Exportar revision Excel'.",
            )
        else:
            messagebox.showinfo(APP_NAME, "Revision completa: no se encontraron inconsistencias criticas.")

    def export_inconsistency_report_excel_to_folder(self) -> Path | None:
        start, end = self.start_var.get(), self.end_var.get()
        path = inconsistency_report_file_path(start, end)
        try:
            export_inconsistency_report_excel(self.repo, path, start, end)
            details = self.repo.system_inconsistency_details(start, end)
            findings = [item for item in details if item["level"] != "OK"]
            if hasattr(self, "inconsistency_status_var"):
                self.inconsistency_status_var.set(f"Revision exportada: {len(findings)} hallazgo(s) en {path.name}")
            messagebox.showinfo(APP_NAME, f"Revision de inconsistencias exportada:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo exportar la revision:\n{exc}")
            return None

    def open_backup_folder(self) -> None:
        folder = backup_output_dir()
        try:
            os.startfile(str(folder))
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo abrir la carpeta:\n{folder}\n\n{exc}")

    def create_manual_backup(self) -> None:
        try:
            path = create_database_backup(self.repo, "manual")
            self.last_backup_path = path
            self.refresh_alerts()
            if hasattr(self, "backup_status_var"):
                self.backup_status_var.set(self.backup_status_text())
            messagebox.showinfo(APP_NAME, f"Respaldo creado:\n{path}")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo crear respaldo:\n{exc}")

    def restore_backup_dialog(self) -> None:
        if not self.require_role("Administrador"):
            return
        path = filedialog.askopenfilename(
            title="Seleccionar respaldo de base de datos",
            initialdir=str(backup_output_dir()),
            filetypes=[("Base de datos SQLite", "*.db"), ("Todos los archivos", "*.*")],
        )
        if not path:
            return
        source = Path(path)
        if not source.exists():
            messagebox.showwarning(APP_NAME, "No se encontro el respaldo seleccionado.")
            return
        confirm = messagebox.askyesno(
            APP_NAME,
            "Se restaurara la base de datos desde el respaldo seleccionado.\n"
            "Antes de restaurar se creara un respaldo de seguridad del estado actual.\n\n"
            f"Respaldo: {source}\n\n"
            "Deseas continuar?",
        )
        if not confirm:
            return
        db_file = self.repo.path
        try:
            safety_backup = create_database_backup(self.repo, "antes_restaurar")
            self.repo.close()
            shutil.copy2(source, db_file)
            self.repo = Repository(db_file)
            self.last_backup_path = safety_backup
            self.refresh_all()
            self.backup_status_var.set(self.backup_status_text())
            messagebox.showinfo(APP_NAME, f"Respaldo restaurado correctamente.\nRespaldo previo creado:\n{safety_backup}")
        except Exception as exc:
            try:
                self.repo = Repository(db_file)
            except Exception:
                pass
            messagebox.showerror(APP_NAME, f"No se pudo restaurar el respaldo:\n{exc}")

    def current_service_period(self) -> tuple[str, str]:
        if not hasattr(self, "service_start") or not hasattr(self, "service_end"):
            return month_bounds()
        return self.service_start.get(), self.service_end.get()

    def current_service_meter_types(self) -> list[str]:
        if not hasattr(self, "service_meter_type_listbox"):
            return []
        values = list(self.service_meter_type_listbox.get(0, END))
        selected = [values[idx] for idx in self.service_meter_type_listbox.curselection()]
        return meter_type_filter_values(selected)

    def current_service_meter_type(self) -> str:
        return meter_type_filter_label(self.current_service_meter_types())

    def set_service_meter_type_selection(self, selected: list[str]) -> None:
        if not hasattr(self, "service_meter_type_listbox"):
            return
        self._updating_service_meter_type_selection = True
        try:
            values = list(self.service_meter_type_listbox.get(0, END))
            self.service_meter_type_listbox.selection_clear(0, END)
            selected_values = meter_type_filter_values(selected)
            if not selected_values:
                if values:
                    self.service_meter_type_listbox.selection_set(0)
                self.service_meter_type.set("Todos")
                self._service_meter_type_previous_selection = {"Todos"}
                return
            for idx, value in enumerate(values):
                if normalize_meter_type(value) in selected_values:
                    self.service_meter_type_listbox.selection_set(idx)
            self.service_meter_type.set(meter_type_filter_label(selected_values))
            self._service_meter_type_previous_selection = set(selected_values)
        finally:
            self._updating_service_meter_type_selection = False

    def apply_service_meter_type_selection(self) -> None:
        if getattr(self, "_updating_service_meter_type_selection", False):
            return
        values = list(self.service_meter_type_listbox.get(0, END))
        selected = [values[idx] for idx in self.service_meter_type_listbox.curselection()]
        previous = getattr(self, "_service_meter_type_previous_selection", {"Todos"})
        selected_set = set(selected)
        if "Todos" in selected_set and "Todos" not in previous:
            selected = ["Todos"]
        elif "Todos" in selected_set and len(selected_set) > 1:
            selected = [value for value in selected if value != "Todos"]
        if not selected:
            selected = ["Todos"]
        self.set_service_meter_type_selection(selected)
        self.refresh_services()

    def refresh_service_meter_type_options(self) -> None:
        if not hasattr(self, "service_meter_type_listbox"):
            return
        previous = self.current_service_meter_types()
        values = self.repo.service_meter_types()
        current_values = list(self.service_meter_type_listbox.get(0, END))
        if current_values != values:
            self.service_meter_type_listbox.delete(0, END)
            for value in values:
                self.service_meter_type_listbox.insert(END, value)
        available = {normalize_meter_type(value) for value in values}
        selected = [value for value in previous if normalize_meter_type(value) in available]
        self.set_service_meter_type_selection(selected)

    def current_service_families(self) -> list[str]:
        if not hasattr(self, "service_family_listbox"):
            return []
        values = list(self.service_family_listbox.get(0, END))
        selected = [values[idx] for idx in self.service_family_listbox.curselection()]
        return meter_type_filter_values(selected)

    def set_service_family_selection(self, selected: list[str]) -> None:
        if not hasattr(self, "service_family_listbox"):
            return
        self._updating_service_family_selection = True
        try:
            values = list(self.service_family_listbox.get(0, END))
            self.service_family_listbox.selection_clear(0, END)
            selected_values = meter_type_filter_values(selected)
            if not selected_values:
                if values:
                    self.service_family_listbox.selection_set(0)
                self.service_family.set("Todos")
                self._service_family_previous_selection = {"Todos"}
                return
            for idx, value in enumerate(values):
                if normalize_meter_type(value) in selected_values:
                    self.service_family_listbox.selection_set(idx)
            self.service_family.set(filter_summary_label(selected_values))
            self._service_family_previous_selection = set(selected_values)
        finally:
            self._updating_service_family_selection = False

    def apply_service_family_selection(self) -> None:
        if getattr(self, "_updating_service_family_selection", False):
            return
        values = list(self.service_family_listbox.get(0, END))
        selected = [values[idx] for idx in self.service_family_listbox.curselection()]
        previous = getattr(self, "_service_family_previous_selection", {"Todos"})
        selected_set = set(selected)
        if "Todos" in selected_set and "Todos" not in previous:
            selected = ["Todos"]
        elif "Todos" in selected_set and len(selected_set) > 1:
            selected = [value for value in selected if value != "Todos"]
        if not selected:
            selected = ["Todos"]
        self.set_service_family_selection(selected)
        self.refresh_services()

    def refresh_service_family_options(self) -> None:
        if not hasattr(self, "service_family_listbox"):
            return
        previous = self.current_service_families()
        values = self.repo.service_families()
        current_values = list(self.service_family_listbox.get(0, END))
        if current_values != values:
            self.service_family_listbox.delete(0, END)
            for value in values:
                self.service_family_listbox.insert(END, value)
        available = {normalize_meter_type(value) for value in values}
        selected = [value for value in previous if normalize_meter_type(value) in available]
        self.set_service_family_selection(selected)

    def current_service_equipment_id(self) -> int | None:
        if not hasattr(self, "service_equipment_map"):
            return None
        return self.service_equipment_map.get(self.service_equipment.get())

    def current_service_equipment_label(self) -> str:
        if not hasattr(self, "service_equipment"):
            return "Todos"
        value = self.service_equipment.get() or "Todos"
        return value.split(" - ", 1)[0] if value != "Todos" else "Todos"

    def current_service_filter_file_label(self) -> str:
        parts = []
        meter_text = meter_type_filter_label(self.current_service_meter_types())
        family_text = filter_summary_label(self.current_service_families())
        equipment_text = self.current_service_equipment_label()
        if meter_text != "Todos":
            parts.append(meter_text)
        if family_text != "Todos":
            parts.append(family_text)
        if equipment_text != "Todos":
            parts.append(equipment_text)
        return "_".join(parts) or "Todos"

    def apply_service_month(self) -> None:
        try:
            month = MONTH_NAME_TO_NUMBER.get(self.service_month.get(), date.today().month)
            year = int((self.service_year.get() or str(date.today().year)).strip())
            start, end = month_bounds_for(year, month)
            self.service_period.set("Mes")
            self.service_anchor.set(start)
            self.service_start.set(start)
            self.service_end.set(end)
            self.refresh_services()
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo aplicar el mes: {exc}")

    def sync_service_month_fields(self, start: str) -> None:
        parsed = parse_date(start)
        if not parsed:
            return
        value = date.fromisoformat(parsed)
        self.service_month.set(MONTH_NAMES[value.month - 1])
        self.service_year.set(str(value.year))

    def update_service_period(self) -> None:
        try:
            start, end = period_bounds(self.service_period.get(), self.service_anchor.get())
            self.service_start.set(start)
            self.service_end.set(end)
            self.sync_service_month_fields(start)
            self.refresh_services()
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo aplicar el periodo: {exc}")

    def refresh_services(self) -> None:
        self.refresh_service_meter_type_options()
        self.refresh_service_family_options()
        self.service_row_map = {}
        for item in self.service_tree.get_children():
            self.service_tree.delete(item)
        start, end = self.current_service_period()
        rows = self.repo.service_rows(
            self.current_service_meter_types(),
            self.current_service_families(),
            self.current_service_equipment_id(),
        )
        planned_rows = planned_service_rows(rows, start, end)
        display_rows = list(planned_rows)
        displayed_components = {row.component_id for row, _projected_day in display_rows}
        start_date = datetime.strptime(parse_date(start) or today_iso(), "%Y-%m-%d").date()
        severity_order = {"VENCIDO": 0, "URGENTE": 1, "PROXIMO": 2, "PROGRAMADO": 3}
        for row in rows:
            if row.component_id in displayed_components or row.status not in {"VENCIDO", "URGENTE"}:
                continue
            projected = parse_date(row.projected_date)
            projected_day = datetime.strptime(projected, "%Y-%m-%d").date() if projected else start_date
            display_rows.append((row, projected_day))
            displayed_components.add(row.component_id)
        display_rows.sort(key=lambda item: (severity_order.get(item[0].status, 9), item[1], item[0].equipment_code, item[0].component))
        self.draw_service_calendar(planned_rows, start, end)
        for idx, (row, _projected_day) in enumerate(display_rows):
            iid = f"svccomp-{row.component_id}"
            self.service_row_map[iid] = row
            self.service_tree.insert(
                "",
                END,
                iid=iid,
                tags=self.tree_row_tags(idx, row.status),
                values=(
                    row.equipment_code, row.component, row.meter_type, f"{row.current_meter:.1f}",
                    f"{row.last_service_meter:.1f}", f"{row.next_service_meter:.1f}",
                    f"{row.hours_remaining:.1f}", row.projected_date or "", row.status,
                ),
            )

    def draw_service_calendar(self, planned_rows: list[tuple[ServiceRow, date]], start: str, end: str) -> None:
        if not hasattr(self, "service_calendar_canvas"):
            return
        canvas = self.service_calendar_canvas
        canvas.delete("all")
        start_date, end_date = period_dates(start, end)
        days = date_span(start, end)
        if not days:
            return
        cell_w = 88 if len(days) <= 7 else 42 if len(days) <= 45 else 34
        left = 112
        top = 26
        row_h = 24
        width = left + len(days) * cell_w + 24
        height = max(165, top + 95)
        canvas.configure(scrollregion=(0, 0, width, height))
        canvas.create_text(10, 10, anchor="w", text=f"{schedule_period_label(start, end)} | {start_date.isoformat()} a {end_date.isoformat()}", fill=MGA_BLUE, font=("Segoe UI", 9, "bold"))
        for idx, day in enumerate(days):
            x = left + idx * cell_w
            fill = "#f8fafc" if day.weekday() < 5 else "#eef2f7"
            canvas.create_rectangle(x, top, x + cell_w, height - 18, fill=fill, outline=MGA_BORDER)
            canvas.create_text(x + cell_w / 2, top + 10, text=f"{day.day:02d}", fill=MGA_TEXT, font=("Segoe UI", 8, "bold"))
            canvas.create_text(x + cell_w / 2, top + 24, text=MONTH_SHORT_NAMES[day.month - 1], fill=MGA_MUTED, font=("Segoe UI", 7))

        grouped: dict[date, list[ServiceRow]] = {}
        for row, projected_day in planned_rows:
            grouped.setdefault(projected_day, []).append(row)
        status_color = {
            "VENCIDO": "#be123c",
            "URGENTE": "#e11d48",
            "PROXIMO": "#b45309",
            "PROGRAMADO": "#0b2f6f",
        }
        overflow_notes = []
        for day, rows in grouped.items():
            if day < start_date or day > end_date:
                continue
            day_index = (day - start_date).days
            x = left + day_index * cell_w + 3
            visible = rows[:4]
            for idx, row in enumerate(visible):
                y = top + 36 + idx * row_h
                color = status_color.get(row.status, MGA_BLUE)
                canvas.create_rectangle(x, y, x + cell_w - 6, y + row_h - 4, fill=color, outline=color)
                label = row.equipment_code if cell_w < 52 else f"{row.equipment_code} {row.component[:6]}"
                canvas.create_text(x + 4, y + 10, anchor="w", text=label, fill="white", font=("Segoe UI", 7, "bold"))
            if len(rows) > len(visible):
                overflow_notes.append(f"{day.isoformat()}: +{len(rows) - len(visible)}")
                y = top + 36 + len(visible) * row_h
                canvas.create_text(x + 3, y + 8, anchor="w", text=f"+{len(rows) - len(visible)}", fill=MGA_MUTED, font=("Segoe UI", 7, "bold"))
        legend_y = height - 12
        legend = [("Vencido/Urgente", "#e11d48"), ("Proximo", "#b45309"), ("Programado", "#0b2f6f")]
        lx = 10
        for text, color in legend:
            canvas.create_rectangle(lx, legend_y - 8, lx + 10, legend_y + 2, fill=color, outline=color)
            canvas.create_text(lx + 14, legend_y - 3, anchor="w", text=text, fill=MGA_MUTED, font=("Segoe UI", 7))
            lx += 105
        if not planned_rows:
            canvas.create_text(width / 2, 88, text="Sin preventivos programados en el periodo visible", fill=MGA_MUTED, font=("Segoe UI", 10, "bold"))

    def apply_current_week_plan(self) -> None:
        start, end = week_bounds()
        self.weekly_start.set(start)
        self.weekly_end.set(end)
        self.refresh_weekly_plan()

    def refresh_weekly_plan(self) -> None:
        if not hasattr(self, "weekly_service_tree"):
            return
        for tree in (self.weekly_service_tree, self.weekly_parts_tree):
            for item in tree.get_children():
                tree.delete(item)
        try:
            plan = self.repo.weekly_plan(self.weekly_start.get(), self.weekly_end.get())
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar el plan semanal:\n{exc}")
            return
        self.weekly_service_map = {}
        totals = plan["totals"]
        self.weekly_summary_vars["Servicios"].set(str(totals["services"]))
        self.weekly_summary_vars["Vencidos"].set(str(totals["vencidos"]))
        self.weekly_summary_vars["Urgentes"].set(str(totals["urgentes"]))
        self.weekly_summary_vars["Proximos"].set(str(totals["proximos"]))
        self.weekly_summary_vars["Cumpl. PM"].set(f"{totals['pm_compliance']:.1f}%")
        self.weekly_summary_vars["Cumpl. plan"].set(f"{totals['schedule_compliance']:.1f}%")
        self.weekly_summary_vars["Refacciones"].set(str(totals["parts"]))
        self.weekly_summary_vars["OT abiertas"].set(str(totals["open_orders"]))
        self.weekly_summary_vars["Req abiertas"].set(str(totals["open_requisitions"]))
        for idx, (row, projected_day) in enumerate(plan["services"]):
            iid = f"weeksvc-{row.component_id}-{idx}"
            self.weekly_service_map[iid] = (row, projected_day)
            self.weekly_service_tree.insert(
                "",
                END,
                iid=iid,
                tags=self.tree_row_tags(idx, row.status),
                values=(
                    row.equipment_code,
                    row.component,
                    row.meter_type,
                    f"{row.current_meter:.1f}",
                    f"{row.next_service_meter:.1f}",
                    f"{row.hours_remaining:.1f}",
                    projected_day.isoformat(),
                    row.status,
                ),
            )
        for idx, item in enumerate(plan["parts"]):
            self.weekly_parts_tree.insert(
                "",
                END,
                tags=self.tree_row_tags(idx, item["status"]),
                values=(
                    item["equipment_code"],
                    item["service_interval"],
                    item["projected_date"],
                    item["status"],
                    item["item_type"],
                    item["part_number"],
                    item.get("donaldson_part", ""),
                    item["description"],
                    f"{item['quantity']:g}",
                    item["unit"],
                    item["notes"],
                ),
            )

    def export_weekly_plan_excel_to_folder(self) -> Path | None:
        try:
            plan = self.repo.weekly_plan(self.weekly_start.get(), self.weekly_end.get())
            path = weekly_plan_file_path(plan["start"], plan["end"], "xlsx")
            export_weekly_plan_excel(plan, path)
            messagebox.showinfo(APP_NAME, f"Plan semanal exportado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo exportar plan semanal:\n{exc}")
            return None

    def export_weekly_plan_pdf_to_folder(self) -> Path | None:
        try:
            plan = self.repo.weekly_plan(self.weekly_start.get(), self.weekly_end.get())
            path = weekly_plan_file_path(plan["start"], plan["end"], "pdf")
            export_weekly_plan_pdf(plan, path)
            messagebox.showinfo(APP_NAME, f"Plan semanal PDF exportado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo exportar PDF del plan semanal:\n{exc}")
            return None

    def open_weekly_plan_folder(self) -> None:
        folder = weekly_plan_output_dir()
        try:
            os.startfile(str(folder))
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo abrir la carpeta:\n{folder}\n\n{exc}")

    def service_row_label(self, row: ServiceRow) -> str:
        return (
            f"{row.equipment_code} - {row.component} | {row.meter_type} | "
            f"actual {row.current_meter:.1f} | prox {row.next_service_meter:.1f} | {row.status} | ID {row.component_id}"
        )

    def all_service_row_labels(self) -> tuple[list[str], dict[str, ServiceRow]]:
        rows = self.repo.service_rows()
        labels = [self.service_row_label(row) for row in rows]
        return labels, {label: row for label, row in zip(labels, rows)}

    def execute_selected_service(self) -> None:
        selected = self.service_tree.selection() if hasattr(self, "service_tree") else []
        if not selected:
            messagebox.showwarning(APP_NAME, "Selecciona un servicio preventivo.")
            return
        row = self.service_row_map.get(selected[0])
        if not row:
            component_id = self._selected_record_id(self.service_tree, "svccomp-")
            row = next((item for item in self.repo.service_rows() if item.component_id == component_id), None)
        if not row:
            messagebox.showwarning(APP_NAME, "No se encontro el servicio seleccionado.")
            return
        self.open_service_execution_dialog(row)

    def execute_selected_weekly_service(self) -> None:
        selected = self.weekly_service_tree.selection() if hasattr(self, "weekly_service_tree") else []
        if not selected:
            messagebox.showwarning(APP_NAME, "Selecciona un servicio del plan semanal.")
            return
        service_item = self.weekly_service_map.get(selected[0])
        if not service_item:
            messagebox.showwarning(APP_NAME, "No se encontro el servicio seleccionado.")
            return
        row, _projected_day = service_item
        self.open_service_execution_dialog(row)

    def execute_any_service(self) -> None:
        labels, row_by_label = self.all_service_row_labels()
        if not labels:
            messagebox.showwarning(APP_NAME, "No hay componentes preventivos activos.")
            return
        data = self._edit_dialog(
            "Seleccionar servicio a ejecutar",
            [{"label": "Componente", "key": "component", "value": labels[0], "values": labels}],
        )
        if not data:
            return
        row = row_by_label.get(data.get("component", ""))
        if not row:
            messagebox.showerror(APP_NAME, "Selecciona un componente valido.")
            return
        self.open_service_execution_dialog(row)

    def open_service_execution_dialog(self, row: ServiceRow | None) -> None:
        if row is None:
            self.execute_any_service()
            return
        selected_label = self.service_row_label(row)
        labels = [selected_label]
        row_by_label = {selected_label: row}
        selected_row = row
        service_label = work_order_service_label(selected_row.service_interval) or service_interval_label(selected_row.service_interval)
        reason = "Servicio vencido" if selected_row.status == "VENCIDO" else "Servicio adelantado" if selected_row.current_meter < selected_row.next_service_meter else "Servicio normal"
        fields = [
            {"label": "Componente", "key": "component", "value": selected_label, "values": labels},
            {"label": "Fecha realizado", "key": "completed_date", "value": today_iso()},
            {"label": "Horometro realizado", "key": "completed_meter", "value": f"{selected_row.current_meter:.1f}"},
            {"label": "Servicio", "key": "service_name", "value": service_label},
            {"label": "Horometro programado", "key": "scheduled_meter", "value": f"{selected_row.next_service_meter:.1f}"},
            {"label": "Fecha programada", "key": "due_date", "value": selected_row.projected_date or today_iso()},
            {"label": "Motivo", "key": "reason", "value": reason, "values": SERVICE_EXECUTION_REASONS},
            {"label": "Supervisor", "key": "supervisor", "value": ""},
            {"label": "Mecanico", "key": "mechanic", "value": ""},
            {"label": "Ayudante", "key": "assistant", "value": ""},
            {"label": "Inicio", "key": "start_time", "value": ""},
            {"label": "Termino", "key": "end_time", "value": datetime.now().strftime("%H:%M")},
            {"label": "Tiempo est.", "key": "estimated_time", "value": ""},
            {"label": "Turno", "key": "shift", "value": ""},
            {"label": "Ubicacion", "key": "location", "value": self.repo.setting("UNIDAD", "Providencia")},
            {"label": "Crear/cerrar OT", "key": "create_order", "value": "Si", "values": ["Si", "No"]},
            {"label": "Descontar filtros", "key": "discount_filters", "value": "Si", "values": ["Si", "No"]},
            {"label": "Descontar aceites", "key": "discount_lubricants", "value": "Si", "values": ["Si", "No"]},
        ]
        fields.extend({"label": label, "key": key, "value": "0"} for label, key, _oil_column in SERVICE_EXECUTION_OIL_FIELDS)
        fields.append({"label": "Observaciones / checklist", "key": "notes", "value": "", "multiline": True})
        data = self._edit_dialog("Ejecutar servicio preventivo", fields)
        if not data:
            return
        selected = data.get("component", "")
        if selected not in row_by_label:
            messagebox.showerror(APP_NAME, "Selecciona un componente valido.")
            return
        service_row = row_by_label[selected]
        completed_meter = parse_float(data.get("completed_meter"), None)
        scheduled_meter = parse_float(data.get("scheduled_meter"), service_row.next_service_meter) or service_row.next_service_meter
        if completed_meter is None:
            messagebox.showerror(APP_NAME, "Captura el horometro realizado.")
            return
        if completed_meter < scheduled_meter:
            advance = scheduled_meter - completed_meter
            confirmed = messagebox.askyesno(
                APP_NAME,
                f"Este servicio se registrara adelantado {advance:g} h antes del horometro programado.\n\n"
                "El siguiente preventivo se calculara desde el horometro realizado.\n\n"
                "Deseas continuar?",
            )
            if not confirmed:
                return
        data["component_id"] = service_row.component_id
        try:
            result = self.repo.execute_preventive_service(data)
            self.refresh_all()
            if result.get("order_id"):
                self.load_work_order(result["order_id"])
            messagebox.showinfo(
                APP_NAME,
                "Servicio registrado correctamente.\n\n"
                f"Equipo: {result['equipment']}\n"
                f"Componente: {result['component']}\n"
                f"Horometro realizado: {result['completed_meter']:.1f}\n"
                f"Proximo servicio: {result['next_meter']:.1f}\n"
                f"OT: {result['order_number'] or 'No generada'}",
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo ejecutar el servicio:\n{exc}")

    def create_work_order_from_weekly_service(self) -> int | None:
        selected = self.weekly_service_tree.selection()
        if not selected:
            messagebox.showwarning(APP_NAME, "Selecciona un servicio del plan semanal.")
            return None
        item_key = selected[0]
        service_item = self.weekly_service_map.get(item_key)
        if not service_item:
            messagebox.showwarning(APP_NAME, "No se encontro el servicio seleccionado.")
            return None
        row, projected_day = service_item
        equipment = self.repo.equipment_by_id(row.equipment_id)
        if not equipment:
            messagebox.showwarning(APP_NAME, "No se encontro el equipo del servicio seleccionado.")
            return None
        service_label = work_order_service_label(row.service_interval)
        existing = self.repo.open_preventive_work_order(
            row.equipment_id,
            projected_day.isoformat(),
            service_label,
            row.component,
            row.component_id,
        )
        if existing:
            self.refresh_work_orders()
            self.load_work_order(existing["id"])
            self.select_module(self.work_orders_tab_container)
            messagebox.showinfo(APP_NAME, f"Ya existe una OT abierta para este servicio:\n{existing['order_number']}")
            return existing["id"]

        priority = "Inmediato" if row.status == "VENCIDO" else "24 Hrs" if row.status == "URGENTE" else "Mas de 1 semana"
        service_text = service_label or f"{row.service_interval:g}H"
        data = {
            "order_number": self.repo.next_work_order_number(),
            "work_date": projected_day.isoformat(),
            "supervisor": "",
            "mechanic": "",
            "assistant": "",
            "start_time": "",
            "end_time": "",
            "estimated_time": "",
            "shift": "",
            "location": self.repo.setting("UNIDAD", "Providencia"),
            "equipment_id": row.equipment_id,
            "component_id": row.component_id,
            "equipment_model": equipment["description"],
            "serial_number": "",
            "motor": row.meter_type,
            "equipment_number": equipment["code"],
            "diesel_meter": row.current_meter if row.meter_type in ("MOTOR", "DIESEL") else 0,
            "electric_meter": row.current_meter if row.meter_type == "ELECTRICO" else 0,
            "percussion_hours": row.current_meter if row.meter_type == "PERCUSION" else 0,
            "compressor_hours": row.current_meter if row.meter_type == "COMPRESOR" else 0,
            "priority": priority,
            "maintenance_type": "Preventivo",
            "attribute": work_order_attribute_for_meter(row.meter_type),
            "service_machinery": service_label,
            "service_tractos": "",
            "oil_motor_15w40": 0,
            "oil_hydraulic": 0,
            "oil_transmission": 0,
            "oil_differential": 0,
            "coolant_liters": 0,
            "atf_liters": 0,
            "instructions": (
                f"Realizar servicio preventivo {service_text} "
                f"del componente {row.component}. Horometro actual {row.current_meter:.1f}, "
                f"proximo servicio {row.next_service_meter:.1f}."
            ),
            "reported_failure": f"Servicio preventivo programado desde Plan semanal. Estatus: {row.status}.",
            "correction": "",
            "other_failures": "",
            "status": "Abierta",
        }
        try:
            work_order_id = self.repo.save_work_order(data)
            self.refresh_work_orders()
            self.refresh_weekly_plan()
            self.load_work_order(work_order_id)
            self.select_module(self.work_orders_tab_container)
            messagebox.showinfo(APP_NAME, f"Orden preventiva generada:\n{data['order_number']}")
            return work_order_id
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar OT:\n{exc}")
            return None

    def create_requisition_from_weekly_plan(self) -> int | None:
        try:
            result = self.repo.create_requisition_from_weekly_plan(self.weekly_start.get(), self.weekly_end.get())
            if not result["id"]:
                messagebox.showwarning(
                    APP_NAME,
                    "El plan semanal no tiene refacciones sugeridas.\n\n"
                    "Registra filtros/refacciones en 'Filtros servicio' para los equipos y servicios correspondientes.",
                )
                return None
            self.selected_requisition_id = result["id"]
            self.refresh_requisitions()
            if hasattr(self, "requisition_tree") and self.requisition_tree.exists(f"req-{result['id']}"):
                self.requisition_tree.selection_set(f"req-{result['id']}")
                self.requisition_tree.focus(f"req-{result['id']}")
                self.requisition_tree.see(f"req-{result['id']}")
                self.load_selected_requisition(silent=True)
            self.select_module(self.requisitions_tab_container)
            messagebox.showinfo(
                APP_NAME,
                f"Requisicion generada desde plan semanal:\n{result['folio']}\n\n"
                f"Partidas agrupadas: {result['items']}\nRefacciones detectadas: {result['parts']}",
            )
            return result["id"]
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar requisicion:\n{exc}")
            return None

    def refresh_filter_parts(self) -> None:
        if not hasattr(self, "filter_tree"):
            return
        equipment_id = self.filter_equipment_map.get(self.filter_vars["equipment"].get())
        selected_service = normalize_filter_interval(self.filter_vars["service_interval"].get())
        show_all = self.filter_show_all_equipment.get() if hasattr(self, "filter_show_all_equipment") else False
        service_interval = None if show_all else selected_service
        for item in self.filter_tree.get_children():
            self.filter_tree.delete(item)
        rows = list(self.repo.filter_parts(equipment_id, service_interval))
        inventory_status = self.repo.filter_inventory_status_for_rows(rows)
        for idx, row in enumerate(rows):
            item_status = inventory_status.get(int(row["id"]), {})
            available = item_status.get("available")
            shortage = item_status.get("shortage", 0) or 0
            if shortage > 0:
                status = "URGENTE"
            elif available is not None:
                status = "OK"
            else:
                status = "OK" if normalize_filter_interval(row["service_interval"]) == selected_service else None
            self.filter_tree.insert(
                "",
                END,
                iid=f"filterpart-{row['id']}",
                tags=self.tree_row_tags(idx, status),
                values=(
                    row["equipment_code"],
                    row["service_interval"],
                    row["item_type"],
                    row["part_number"],
                    row["donaldson_part"],
                    row["description"],
                    f"{row['quantity']:g}",
                    "" if available is None else f"{available:g}",
                    "" if shortage <= 0 else f"{shortage:g}",
                    row["unit"],
                    row["notes"],
                ),
            )
        if hasattr(self, "filter_inventory_summary_var"):
            try:
                summary = self.repo.filter_inventory_summary()
                if summary["inventory_parts"]:
                    self.filter_inventory_summary_var.set(
                        "Inventario almacen: "
                        f"{summary['inventory_parts']} partes | "
                        f"Empatados {summary['matched_filters']}/{summary['registered_filters']} | "
                        f"Faltantes {summary['shortage_filters']}"
                    )
                else:
                    self.filter_inventory_summary_var.set("Inventario almacen: sin importar")
            except Exception as exc:
                self.filter_inventory_summary_var.set(f"Inventario almacen: error {exc}")
        self.update_filter_selection_summary()

    def lubricant_product_label(self, row) -> str:
        return f"{row['name']} [{row['oil_column']}]"

    def refresh_lubricant_product_options(self) -> None:
        if not hasattr(self, "lubricant_entry_product_combo"):
            return
        products = self.repo.lubricant_products()
        self.lubricant_product_map = {self.lubricant_product_label(row): row["id"] for row in products}
        values = list(self.lubricant_product_map.keys())
        for combo in (
            self.lubricant_entry_product_combo,
            self.lubricant_adjust_product_combo,
            self.lubricant_config_product_combo,
        ):
            combo["values"] = values
        for vars_dict in (self.lubricant_entry_vars, self.lubricant_adjust_vars, self.lubricant_product_vars):
            if values and vars_dict["product"].get() not in self.lubricant_product_map:
                vars_dict["product"].set(values[0])
        self.apply_selected_lubricant_defaults("entry")
        self.load_selected_lubricant_product()

    def selected_lubricant_product_id(self, vars_dict: dict[str, tk.StringVar]) -> int | None:
        return self.lubricant_product_map.get(vars_dict["product"].get())

    def apply_lubricant_presentation_defaults(self, target: str) -> None:
        liters = dict(LUBRICANT_PRESENTATIONS).get(
            self.lubricant_entry_vars["presentation"].get() if target == "entry" else self.lubricant_product_vars["presentation"].get(),
            1,
        )
        if target == "entry":
            self.lubricant_entry_vars["liters_per_unit"].set(f"{liters:g}")
        else:
            self.lubricant_product_vars["liters_per_unit"].set(f"{liters:g}")

    def apply_selected_lubricant_defaults(self, target: str) -> None:
        vars_dict = self.lubricant_entry_vars if target == "entry" else self.lubricant_product_vars
        product_id = self.selected_lubricant_product_id(vars_dict)
        if not product_id:
            return
        row = self.repo.lubricant_product_by_id(product_id)
        if not row:
            return
        if target == "entry":
            self.lubricant_entry_vars["presentation"].set(row["default_presentation"])
            self.lubricant_entry_vars["liters_per_unit"].set(f"{(row['default_liters_per_unit'] or 0):g}")

    def load_selected_lubricant_product(self) -> None:
        if not hasattr(self, "lubricant_product_vars"):
            return
        product_id = self.selected_lubricant_product_id(self.lubricant_product_vars)
        if not product_id:
            return
        row = self.repo.lubricant_product_by_id(product_id)
        if not row:
            return
        self.lubricant_product_vars["name"].set(row["name"])
        self.lubricant_product_vars["presentation"].set(row["default_presentation"])
        self.lubricant_product_vars["liters_per_unit"].set(f"{(row['default_liters_per_unit'] or 0):g}")
        self.lubricant_product_vars["min_stock"].set(f"{(row['min_stock_liters'] or 0):g}")

    def refresh_lubricants(self) -> None:
        if not hasattr(self, "lubricant_stock_tree"):
            return
        self.refresh_lubricant_product_options()
        start = parse_date(self.lubricant_start.get()) or month_bounds()[0]
        end = parse_date(self.lubricant_end.get()) or month_bounds()[1]
        self.lubricant_start.set(start)
        self.lubricant_end.set(end)
        for item in self.lubricant_stock_tree.get_children():
            self.lubricant_stock_tree.delete(item)
        for idx, row in enumerate(self.repo.lubricant_stock_summary(start, end)):
            if row.stock_liters <= 0:
                status = "SIN STOCK"
                tag_status = "URGENTE"
            elif row.min_stock_liters and row.stock_liters < row.min_stock_liters:
                status = "BAJO MINIMO"
                tag_status = "PROXIMO"
            else:
                status = "OK"
                tag_status = "OK"
            self.lubricant_stock_tree.insert(
                "",
                END,
                iid=f"lubestock-{row.id}",
                tags=self.tree_row_tags(idx, tag_status),
                values=(
                    row.name,
                    f"{row.stock_liters:.1f}",
                    f"{row.entries_liters:.1f}",
                    f"{row.consumption_liters:.1f}",
                    f"{row.other_outputs_liters:.1f}",
                    f"{row.min_stock_liters:.1f}",
                    status,
                ),
            )
        for item in self.lubricant_movement_tree.get_children():
            self.lubricant_movement_tree.delete(item)
        for idx, row in enumerate(self.repo.lubricant_movements(start, end)):
            liters = parse_float(row["liters"], 0) or 0
            tag = "URGENTE" if liters < 0 else "OK"
            equipment = row["equipment_code"] or ""
            self.lubricant_movement_tree.insert(
                "",
                END,
                iid=f"lubemove-{row['id']}",
                tags=self.tree_row_tags(idx, tag),
                values=(
                    row["movement_date"],
                    row["movement_type"],
                    row["product_name"],
                    row["presentation"],
                    f"{(row['units'] or 0):g}",
                    f"{liters:.1f}",
                    row["reference"],
                    equipment,
                    row["notes"],
                ),
            )
        self.refresh_lubricant_order()

    def refresh_lubricant_order(self) -> None:
        if not hasattr(self, "lubricant_order_tree"):
            return
        anchor = parse_date(self.lubricant_order_anchor.get()) or today_iso()
        self.lubricant_order_anchor.set(anchor)
        projection = self.repo.lubricant_order_projection(anchor)
        for item in self.lubricant_order_tree.get_children():
            self.lubricant_order_tree.delete(item)
        for idx, row in enumerate(projection["rows"]):
            if row.monthly_order_liters > 0:
                status = "URGENTE" if row.stock_liters <= 0 else "PROXIMO"
            else:
                status = "OK"
            self.lubricant_order_tree.insert(
                "",
                END,
                iid=f"lubeorder-{row.id}",
                tags=self.tree_row_tags(idx, status),
                values=(
                    row.name,
                    f"{row.stock_liters:.1f}",
                    f"{row.weekly_liters:.1f}",
                    f"{row.weekly_order_liters:.1f}",
                    lubricant_drum_count(row.weekly_order_liters),
                    f"{row.fortnight_liters:.1f}",
                    f"{row.fortnight_order_liters:.1f}",
                    lubricant_drum_count(row.fortnight_order_liters),
                    f"{row.monthly_liters:.1f}",
                    f"{row.monthly_order_liters:.1f}",
                    lubricant_drum_count(row.monthly_order_liters),
                    f"{row.monthly_service_liters:.1f}",
                ),
            )
        if hasattr(self, "lubricant_machine_tree"):
            for item in self.lubricant_machine_tree.get_children():
                self.lubricant_machine_tree.delete(item)
            for idx, row in enumerate(projection.get("machine_rows", [])):
                weekly_total = row.weekly_liters + row.weekly_buffer_liters
                fortnight_total = row.fortnight_liters + row.fortnight_buffer_liters
                monthly_total = row.monthly_liters + row.monthly_buffer_liters
                status = "URGENTE" if row.status in {"VENCIDO", "URGENTE"} else ("PROXIMO" if monthly_total > 0 else "OK")
                self.lubricant_machine_tree.insert(
                    "",
                    END,
                    iid=f"lubemachine-{idx}",
                    tags=self.tree_row_tags(idx, status),
                    values=(
                        row.equipment_code,
                        row.system,
                        row.lubricant.replace("Aceite ", ""),
                        row.service_interval,
                        row.projected_dates,
                        f"{weekly_total:.1f}",
                        f"{row.weekly_buffer_liters:.1f}",
                        lubricant_drum_count(weekly_total),
                        f"{fortnight_total:.1f}",
                        f"{row.fortnight_buffer_liters:.1f}",
                        lubricant_drum_count(fortnight_total),
                        f"{monthly_total:.1f}",
                        f"{row.monthly_buffer_liters:.1f}",
                        lubricant_drum_count(monthly_total),
                    ),
                )

    def export_lubricant_order_excel_to_folder(self) -> Path | None:
        try:
            anchor = parse_date(self.lubricant_order_anchor.get()) or today_iso()
            projection = self.repo.lubricant_order_projection(anchor)
            path = monthly_report_output_dir() / f"Pedido_Lubricantes_{safe_file_part(anchor)}.xlsx"
            path.parent.mkdir(parents=True, exist_ok=True)
            wb = Workbook()
            ws = wb.active
            ws.title = "Pedido lubricantes"
            ws["A1"] = "Pedido calculado de lubricantes"
            ws["A2"] = (
                f"Fecha base: {projection['anchor']} | Promedio real: {projection['history_start']} a {projection['history_end']} | "
                "Reserva: 5% por cada 7 dias de consumo proyectado"
            )
            headers = [
                "Lubricante", "Stock L",
                "Necesidad 7d L", "Reserva 7d L", "Pedido 7d L", "Tambos 7d",
                "Necesidad 15d L", "Reserva 15d L", "Pedido 15d L", "Tambos 15d",
                "Necesidad 30d L", "Reserva 30d L", "Pedido 30d L", "Tambos 30d",
                "Promedio real 30 dias", "Servicios programados 30d", "Minimo L", "Presentacion",
            ]
            ws.append([])
            ws.append(headers)
            for row in projection["rows"]:
                ws.append([
                    row.name,
                    row.stock_liters,
                    row.weekly_liters,
                    row.weekly_buffer_liters,
                    row.weekly_order_liters,
                    lubricant_drum_count(row.weekly_order_liters),
                    row.fortnight_liters,
                    row.fortnight_buffer_liters,
                    row.fortnight_order_liters,
                    lubricant_drum_count(row.fortnight_order_liters),
                    row.monthly_liters,
                    row.monthly_buffer_liters,
                    row.monthly_order_liters,
                    lubricant_drum_count(row.monthly_order_liters),
                    row.monthly_history_liters,
                    row.monthly_service_liters,
                    row.min_stock_liters,
                    row.presentation,
                ])

            ws_machine = wb.create_sheet("Consumo por maquina")
            ws_machine["A1"] = "Consumo de lubricantes por maquina y sistema"
            ws_machine["A2"] = "El pedido por maquina es consumo programado + 5% por cada 7 dias; los tambos son equivalentes de 208 L."
            machine_headers = [
                "Equipo", "Componente", "Sistema", "Lubricante", "Servicio", "Fechas", "Estatus",
                "Consumo 7d L", "Reserva 7d L", "Pedido 7d L", "Tambos 7d",
                "Consumo 15d L", "Reserva 15d L", "Pedido 15d L", "Tambos 15d",
                "Consumo 30d L", "Reserva 30d L", "Pedido 30d L", "Tambos 30d",
            ]
            ws_machine.append([])
            ws_machine.append(machine_headers)
            for row in projection.get("machine_rows", []):
                weekly_total = row.weekly_liters + row.weekly_buffer_liters
                fortnight_total = row.fortnight_liters + row.fortnight_buffer_liters
                monthly_total = row.monthly_liters + row.monthly_buffer_liters
                ws_machine.append([
                    row.equipment_code,
                    row.component,
                    row.system,
                    row.lubricant,
                    row.service_interval,
                    row.projected_dates,
                    row.status,
                    row.weekly_liters,
                    row.weekly_buffer_liters,
                    weekly_total,
                    lubricant_drum_count(weekly_total),
                    row.fortnight_liters,
                    row.fortnight_buffer_liters,
                    fortnight_total,
                    lubricant_drum_count(fortnight_total),
                    row.monthly_liters,
                    row.monthly_buffer_liters,
                    monthly_total,
                    lubricant_drum_count(monthly_total),
                ])

            ws_items = wb.create_sheet("Servicios detalle")
            ws_items["A1"] = "Partidas de aceite consideradas en 30 dias"
            ws_items.append([])
            ws_items.append(["Fecha", "Equipo", "Componente", "Sistema", "Servicio", "Estatus", "Lubricante", "Descripcion", "Litros"])
            products_by_column = {row.oil_column: row.name for row in projection["rows"]}
            for item in projection.get("service_items", []):
                ws_items.append([
                    item["projected_date"],
                    item["equipment_code"],
                    item["component"],
                    item["system"],
                    item["service_interval"],
                    item["status"],
                    products_by_column.get(item["oil_column"], item["oil_column"]),
                    item["description"],
                    item["liters"],
                ])

            for sheet in wb.worksheets:
                for column_cells in sheet.columns:
                    width = max(len(str(cell.value or "")) for cell in column_cells) + 2
                    sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(max(width, 10), 42)
                header_row = 4 if sheet is ws or sheet is ws_machine else 3
                for cell in sheet[header_row]:
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill("solid", fgColor="D9EAF7")
            try:
                wb.save(path)
            except PermissionError:
                stamp = datetime.now().strftime("%H%M%S")
                path = path.with_name(f"{path.stem}_{stamp}{path.suffix}")
                wb.save(path)
            messagebox.showinfo(APP_NAME, f"Pedido de lubricantes generado:\n{path}")
            try:
                os.startfile(str(path))
            except Exception:
                pass
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar el pedido:\n{exc}")
            return None

    def save_lubricant_entry(self) -> None:
        try:
            product_id = self.selected_lubricant_product_id(self.lubricant_entry_vars)
            if not product_id:
                raise ValueError("Selecciona un lubricante.")
            units = parse_float(self.lubricant_entry_vars["units"].get(), 0) or 0
            liters_per_unit = parse_float(self.lubricant_entry_vars["liters_per_unit"].get(), 0) or 0
            if units <= 0 or liters_per_unit <= 0:
                raise ValueError("Unidades y litros por presentacion deben ser mayores a cero.")
            self.repo.save_lubricant_movement(
                {
                    "movement_date": self.lubricant_entry_vars["movement_date"].get(),
                    "movement_type": "ENTRADA",
                    "product_id": product_id,
                    "presentation": self.lubricant_entry_vars["presentation"].get(),
                    "units": units,
                    "liters_per_unit": liters_per_unit,
                    "reference": self.lubricant_entry_vars["reference"].get(),
                    "supplier": self.lubricant_entry_vars["supplier"].get(),
                    "notes": self.lubricant_entry_vars["notes"].get(),
                }
            )
            self.lubricant_entry_vars["reference"].set("")
            self.lubricant_entry_vars["supplier"].set("")
            self.lubricant_entry_vars["notes"].set("")
            self.refresh_lubricants()
            messagebox.showinfo(APP_NAME, "Entrada de lubricante registrada.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def save_lubricant_manual_output(self) -> None:
        self.save_lubricant_adjustment("SALIDA MANUAL", negative=True)

    def save_lubricant_positive_adjustment(self) -> None:
        self.save_lubricant_adjustment("AJUSTE", negative=False)

    def save_lubricant_adjustment(self, movement_type: str, negative: bool) -> None:
        try:
            product_id = self.selected_lubricant_product_id(self.lubricant_adjust_vars)
            if not product_id:
                raise ValueError("Selecciona un lubricante.")
            liters = parse_float(self.lubricant_adjust_vars["liters"].get(), 0) or 0
            if liters <= 0:
                raise ValueError("Captura litros mayores a cero.")
            self.repo.save_lubricant_movement(
                {
                    "movement_date": today_iso(),
                    "movement_type": movement_type,
                    "product_id": product_id,
                    "presentation": "Manual",
                    "units": 0,
                    "liters_per_unit": 1,
                    "liters": -liters if negative else liters,
                    "reference": self.lubricant_adjust_vars["reference"].get(),
                    "notes": self.lubricant_adjust_vars["notes"].get(),
                }
            )
            self.lubricant_adjust_vars["liters"].set("0")
            self.lubricant_adjust_vars["reference"].set("")
            self.lubricant_adjust_vars["notes"].set("")
            self.refresh_lubricants()
            messagebox.showinfo(APP_NAME, "Movimiento de lubricante registrado.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def save_lubricant_product_config(self) -> None:
        try:
            product_id = self.selected_lubricant_product_id(self.lubricant_product_vars)
            if not product_id:
                raise ValueError("Selecciona un lubricante.")
            self.repo.update_lubricant_product(
                product_id,
                {
                    "name": self.lubricant_product_vars["name"].get(),
                    "default_presentation": self.lubricant_product_vars["presentation"].get(),
                    "default_liters_per_unit": self.lubricant_product_vars["liters_per_unit"].get(),
                    "min_stock_liters": self.lubricant_product_vars["min_stock"].get(),
                },
            )
            self.refresh_lubricants()
            messagebox.showinfo(APP_NAME, "Catalogo de lubricante actualizado.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def rebuild_lubricant_consumption(self) -> None:
        start = parse_date(self.lubricant_start.get())
        end = parse_date(self.lubricant_end.get())
        confirmed = messagebox.askyesno(
            APP_NAME,
            "Se recalculara el consumo de lubricantes desde la bitacora para el periodo seleccionado.\n\n"
            "Esto reemplaza los consumos automaticos del periodo, sin tocar entradas ni salidas manuales.\n\n"
            "Deseas continuar?",
        )
        if not confirmed:
            return
        try:
            count = self.repo.rebuild_lubricant_capture_movements(start, end)
            self.refresh_lubricants()
            messagebox.showinfo(APP_NAME, f"Consumo recalculado desde bitacora.\nCapturas revisadas: {count}")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo recalcular:\n{exc}")

    def filter_selected_ids(self) -> list[int]:
        if not hasattr(self, "filter_tree"):
            return []
        ids: list[int] = []
        for item_id in self.filter_tree.selection():
            if not str(item_id).startswith("filterpart-"):
                continue
            try:
                ids.append(int(str(item_id).removeprefix("filterpart-")))
            except ValueError:
                pass
        return ids

    def visible_filter_part_ids(self) -> list[int]:
        if not hasattr(self, "filter_tree"):
            return []
        ids: list[int] = []
        for item_id in self.filter_tree.get_children():
            if not str(item_id).startswith("filterpart-"):
                continue
            try:
                ids.append(int(str(item_id).removeprefix("filterpart-")))
            except ValueError:
                pass
        return ids

    def selected_filter_part_rows(self) -> list:
        rows = []
        for filter_id in self.filter_selected_ids():
            row = self.repo.filter_part_by_id(filter_id)
            if row:
                rows.append(row)
        return rows

    def update_filter_selection_summary(self) -> None:
        if not hasattr(self, "filter_selection_summary") or not hasattr(self, "filter_tree"):
            return
        selected = len(self.filter_tree.selection())
        visible = len(self.filter_tree.get_children())
        mode = "todo el equipo" if self.filter_show_all_equipment.get() else f"solo {self.filter_vars['service_interval'].get()}"
        self.filter_selection_summary.set(f"Seleccionados: {selected} | Visibles: {visible} | Vista: {mode}")

    def handle_filter_tree_selection(self) -> None:
        self.update_filter_selection_summary()
        selected = self.filter_tree.selection()
        if len(selected) == 1:
            self.load_selected_filter_part(silent=True)
        elif len(selected) > 1:
            self.selected_filter_part_id = None

    def select_visible_filter_parts(self) -> None:
        if not hasattr(self, "filter_tree"):
            return
        children = self.filter_tree.get_children()
        if not children:
            messagebox.showwarning(APP_NAME, "No hay filtros visibles para seleccionar.")
            return
        self.filter_tree.selection_set(children)
        self.update_filter_selection_summary()

    def clear_filter_selection(self) -> None:
        if not hasattr(self, "filter_tree"):
            return
        self.filter_tree.selection_remove(self.filter_tree.selection())
        self.selected_filter_part_id = None
        self.update_filter_selection_summary()

    def assign_selected_filters_to_service(self) -> None:
        if not self.require_role("Administrador"):
            return
        rows = self.selected_filter_part_rows()
        if not rows:
            messagebox.showwarning(APP_NAME, "Selecciona uno o varios filtros del equipo.")
            return
        target_service = normalize_filter_interval(self.filter_vars["service_interval"].get())
        if not target_service:
            messagebox.showwarning(APP_NAME, "Selecciona el servicio destino.")
            return
        confirmed = messagebox.askyesno(
            APP_NAME,
            f"Se asignaran {len(rows)} filtro(s)/refaccion(es) al servicio {target_service}.\n\n"
            "Si ya existe la misma partida para ese servicio se actualizara, no se duplicara.\n\n"
            "Deseas continuar?",
        )
        if not confirmed:
            return
        created = 0
        updated = 0
        try:
            for row in rows:
                _filter_id, was_created = self.repo.upsert_filter_part(
                    {
                        "equipment_id": row["equipment_id"],
                        "service_interval": target_service,
                        "item_type": row["item_type"],
                        "part_number": row["part_number"],
                        "donaldson_part": row["donaldson_part"],
                        "donaldson_url": row["donaldson_url"],
                        "description": row["description"],
                        "quantity": row["quantity"],
                        "unit": row["unit"],
                        "notes": row["notes"],
                    }
                )
                if was_created:
                    created += 1
                else:
                    updated += 1
            self.filter_show_all_equipment.set(True)
            self.refresh_filter_parts()
            self.publish_cloud_catalog_async()
            messagebox.showinfo(
                APP_NAME,
                f"Asignacion terminada para {target_service}.\nNuevos: {created}\nActualizados: {updated}",
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo asignar al servicio:\n{exc}")

    def copy_filter_parts_to_equipment_dialog(self) -> None:
        if not self.require_role("Administrador"):
            return
        selected_ids = self.filter_selected_ids()
        filter_ids = selected_ids or self.visible_filter_part_ids()
        if not filter_ids:
            messagebox.showwarning(APP_NAME, "Selecciona filtros o usa una vista con filtros visibles.")
            return
        equipment_values = list(self.filter_equipment_map.keys())
        if not equipment_values:
            messagebox.showwarning(APP_NAME, "No hay equipos disponibles para copiar.")
            return
        current_equipment = self.filter_vars["equipment"].get()
        default_target = next((value for value in equipment_values if value != current_equipment), equipment_values[0])
        keep_service_label = "Mantener servicio original"
        data = self._edit_dialog(
            "Copiar filtros a equipo",
            [
                {"label": "Equipo destino", "key": "target_equipment", "value": default_target, "values": equipment_values},
                {
                    "label": "Servicio destino",
                    "key": "target_service",
                    "value": keep_service_label,
                    "values": [keep_service_label, *FILTER_SERVICE_INTERVALS],
                },
            ],
        )
        if not data:
            return
        target_label = data.get("target_equipment", "").strip()
        target_equipment_id = self.filter_equipment_map.get(target_label)
        if not target_equipment_id:
            messagebox.showwarning(APP_NAME, "Selecciona un equipo destino valido.")
            return
        target_service_text = data.get("target_service", keep_service_label).strip()
        target_service = None if target_service_text == keep_service_label else normalize_filter_interval(target_service_text)
        scope = "seleccionados" if selected_ids else "visibles"
        confirmed = messagebox.askyesno(
            APP_NAME,
            f"Se copiaran {len(filter_ids)} registro(s) de filtros {scope} al equipo:\n{target_label}\n\n"
            "Se copian numeros de parte, Donaldson, descripcion y datos de servicio/cantidad.\n"
            "No se modifica el inventario ni las existencias de almacen.\n\n"
            "Deseas continuar?",
        )
        if not confirmed:
            return
        try:
            result = self.repo.copy_filter_parts_to_equipment(filter_ids, target_equipment_id, target_service)
            self.filter_vars["equipment"].set(target_label)
            if target_service:
                self.filter_vars["service_interval"].set(target_service)
            self.filter_show_all_equipment.set(True)
            self.refresh_filter_parts()
            self.publish_cloud_catalog_async()
            messagebox.showinfo(
                APP_NAME,
                "Copia terminada.\n"
                f"Nuevos: {result['created']}\n"
                f"Actualizados: {result['updated']}\n"
                f"Omitidos: {result['skipped']}\n\n"
                "Las existencias de almacen no se modificaron.",
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudieron copiar los filtros:\n{exc}")

    def refresh_requisitions(self) -> None:
        if not hasattr(self, "requisition_tree"):
            return
        current_id = self.selected_requisition_id
        for item in self.requisition_tree.get_children():
            self.requisition_tree.delete(item)
        rows = self.filtered_requisition_rows()
        totals = {"abiertas": 0, "autorizadas": 0, "surtidas": 0, "canceladas": 0, "sin_partidas": 0}
        for row in rows:
            iid = f"req-{row['id']}"
            status_key = normalize_meter_type(row["status"])
            item_count = int(row["items"] or 0)
            if status_key == "SURTIDA":
                totals["surtidas"] += 1
                tag = "closed"
            elif status_key == "CANCELADA":
                totals["canceladas"] += 1
                tag = "cancelled"
            elif status_key == "AUTORIZADA":
                totals["autorizadas"] += 1
                tag = "authorized"
            else:
                totals["abiertas"] += 1
                tag = "open"
            if item_count == 0:
                totals["sin_partidas"] += 1
                tag = "empty"
            self.requisition_tree.insert(
                "",
                END,
                iid=iid,
                values=(
                    row["folio"],
                    row["request_date"],
                    row["work_order_number"],
                    row["equipment"],
                    row["request_area"],
                    row["priority"],
                    row["status"],
                    item_count,
                ),
                tags=(tag,),
            )
        if hasattr(self, "requisition_summary"):
            self.requisition_summary.set(
                f"{len(rows)} req | abiertas {totals['abiertas']} | autorizadas {totals['autorizadas']} | surtidas {totals['surtidas']} | sin partidas {totals['sin_partidas']}"
            )
        if current_id and self.requisition_tree.exists(f"req-{current_id}"):
            iid = f"req-{current_id}"
            self.requisition_tree.selection_set(iid)
            self.requisition_tree.focus(iid)
            self.requisition_tree.see(iid)
        self.refresh_requisition_items()

    def clear_requisition_filters(self) -> None:
        self.requisition_filter_start.set("")
        self.requisition_filter_end.set("")
        self.requisition_filter_status.set("Todas")
        self.requisition_filter_query.set("")
        self.requisition_filter_without_items.set(False)
        self.refresh_requisitions()

    def filtered_requisition_rows(self):
        return self.repo.requisition_rows(
            self.requisition_filter_start.get() if hasattr(self, "requisition_filter_start") else None,
            self.requisition_filter_end.get() if hasattr(self, "requisition_filter_end") else None,
            self.requisition_filter_status.get() if hasattr(self, "requisition_filter_status") else None,
            self.requisition_filter_query.get() if hasattr(self, "requisition_filter_query") else None,
            self.requisition_filter_without_items.get() if hasattr(self, "requisition_filter_without_items") else False,
        )

    def export_filtered_requisitions_excel(self) -> Path | None:
        try:
            rows = self.filtered_requisition_rows()
            if not rows:
                messagebox.showwarning(APP_NAME, "No hay requisiciones para exportar con los filtros actuales.")
                return None
            filters = {
                "Desde": self.requisition_filter_start.get(),
                "Hasta": self.requisition_filter_end.get(),
                "Estatus": self.requisition_filter_status.get(),
                "Busqueda": self.requisition_filter_query.get(),
                "Solo sin partidas": "Si" if self.requisition_filter_without_items.get() else "No",
            }
            path = requisition_list_file_path(filters["Desde"], filters["Hasta"])
            export_requisition_list_excel(self.repo, rows, path, filters)
            messagebox.showinfo(APP_NAME, f"Listado de requisiciones exportado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo exportar listado de requisiciones:\n{exc}")
            return None

    def refresh_availability_report(self) -> None:
        if not hasattr(self, "availability_tree"):
            return
        selected_iid = f"avail-{self.selected_availability_id}" if self.selected_availability_id else ""
        for item in self.availability_tree.get_children():
            self.availability_tree.delete(item)
        for idx, row in enumerate(self.repo.availability_rows()):
            tags = list(self.tree_row_tags(idx, row["condition"]))
            if int(row["highlight_observation"] or 0):
                tags.append("availability-highlight")
            self.availability_tree.insert(
                "",
                END,
                iid=f"avail-{row['id']}",
                tags=tuple(tags),
                values=(
                    row["category"],
                    row["equipment"],
                    row["eco"],
                    row["condition"],
                    row["observations"],
                    "SI" if int(row["highlight_observation"] or 0) else "NO",
                ),
            )
        if selected_iid and self.availability_tree.exists(selected_iid):
            self.select_tree_item(self.availability_tree, selected_iid)

    def track_selected_availability_row(self) -> None:
        self.selected_availability_id = self._selected_record_id(self.availability_tree, "avail-")

    def save_availability_header(self, silent: bool = False) -> None:
        self.repo.set_setting("DISPONIBILIDAD_LEFT_TITLE", self.availability_left_title.get().strip() or AVAILABILITY_REPORT_LEFT_TITLE)
        self.repo.set_setting("DISPONIBILIDAD_PROJECT", self.availability_project.get().strip() or AVAILABILITY_REPORT_PROJECT)
        if not silent:
            messagebox.showinfo(APP_NAME, "Encabezado de disponibilidad guardado.")

    def availability_row_dialog(self, row=None) -> dict | None:
        selected_category = ""
        if row:
            selected_category = row["category"]
        elif self.selected_availability_id:
            selected = self.repo.availability_row_by_id(self.selected_availability_id)
            selected_category = selected["category"] if selected else ""
        data = self._edit_dialog(
            "Renglon de disponibilidad",
            [
                {
                    "label": "Categoria",
                    "key": "category",
                    "value": selected_category or AVAILABILITY_CATEGORIES[0],
                    "values": AVAILABILITY_CATEGORIES,
                },
                {"label": "Equipo", "key": "equipment", "value": row["equipment"] if row else ""},
                {"label": "No ECO", "key": "eco", "value": row["eco"] if row else ""},
                {
                    "label": "Condicion",
                    "key": "condition",
                    "value": row["condition"] if row else "DISPONIBLE",
                    "values": AVAILABILITY_CONDITIONS,
                },
                {
                    "label": "Observaciones",
                    "key": "observations",
                    "value": row["observations"] if row else "",
                    "multiline": True,
                },
                {
                    "label": "Observacion amarilla",
                    "key": "highlight_observation",
                    "value": "SI" if row and int(row["highlight_observation"] or 0) else "NO",
                    "values": ["NO", "SI"],
                },
            ],
        )
        return data

    def new_availability_row(self) -> None:
        data = self.availability_row_dialog()
        if not data:
            return
        try:
            self.selected_availability_id = self.repo.save_availability_row(data)
            self.refresh_availability_report()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def edit_selected_availability_row(self) -> None:
        row_id = self._selected_record_id(self.availability_tree, "avail-")
        if not row_id:
            messagebox.showwarning(APP_NAME, "Selecciona un renglon para editar.")
            return
        row = self.repo.availability_row_by_id(row_id)
        if not row:
            return
        data = self.availability_row_dialog(row)
        if not data:
            return
        try:
            self.repo.save_availability_row(data, row_id)
            self.selected_availability_id = row_id
            self.refresh_availability_report()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def delete_selected_availability_row(self) -> None:
        row_id = self._selected_record_id(self.availability_tree, "avail-")
        if not row_id:
            messagebox.showwarning(APP_NAME, "Selecciona un renglon para eliminar.")
            return
        row = self.repo.availability_row_by_id(row_id)
        if not row:
            return
        confirmed = messagebox.askyesno(
            APP_NAME,
            f"Se quitara este renglon de la disponibilidad:\n\n{row['eco']} - {row['equipment']}\n\nDeseas continuar?",
        )
        if not confirmed:
            return
        self.repo.delete_availability_row(row_id)
        self.selected_availability_id = None
        self.refresh_availability_report()

    def move_selected_availability_row(self, direction: int) -> None:
        row_id = self._selected_record_id(self.availability_tree, "avail-")
        if not row_id:
            messagebox.showwarning(APP_NAME, "Selecciona un renglon para mover.")
            return
        self.repo.move_availability_row(row_id, direction)
        self.selected_availability_id = row_id
        self.refresh_availability_report()

    def reset_availability_template(self) -> None:
        confirmed = messagebox.askyesno(
            APP_NAME,
            "Se reemplazara la lista de disponibilidad actual por la plantilla de la imagen.\n\nDeseas continuar?",
        )
        if not confirmed:
            return
        self.repo.reset_availability_template()
        self.selected_availability_id = None
        self.refresh_availability_report()
        messagebox.showinfo(APP_NAME, "Plantilla de disponibilidad cargada.")

    def export_availability_excel_to_folder(self, show_message: bool = True) -> Path | None:
        try:
            self.save_availability_header(silent=True)
            path = availability_report_file_path("xlsx")
            export_availability_report_excel(
                self.repo,
                path,
                self.availability_project.get(),
                self.availability_left_title.get(),
            )
            if show_message:
                messagebox.showinfo(APP_NAME, f"Disponibilidad Excel generada:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar Excel de disponibilidad:\n{exc}")
            return None

    def export_availability_pdf_to_folder(self, show_message: bool = True) -> Path | None:
        try:
            self.save_availability_header(silent=True)
            path = availability_report_file_path("pdf")
            export_availability_report_pdf(
                self.repo,
                path,
                self.availability_project.get(),
                self.availability_left_title.get(),
            )
            if show_message:
                messagebox.showinfo(APP_NAME, f"Disponibilidad PDF generada:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar PDF de disponibilidad:\n{exc}")
            return None

    def export_availability_files_to_folder(self) -> None:
        self.save_availability_header(silent=True)
        excel_path = availability_report_file_path("xlsx")
        pdf_path = availability_report_file_path("pdf")
        try:
            export_availability_report_excel(
                self.repo,
                excel_path,
                self.availability_project.get(),
                self.availability_left_title.get(),
            )
            export_availability_report_pdf(
                self.repo,
                pdf_path,
                self.availability_project.get(),
                self.availability_left_title.get(),
            )
            messagebox.showinfo(APP_NAME, f"Disponibilidad generada:\n{excel_path}\n{pdf_path}")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudieron generar los archivos:\n{exc}")

    def refresh_requisition_items(self) -> None:
        if not hasattr(self, "requisition_item_tree"):
            return
        for item in self.requisition_item_tree.get_children():
            self.requisition_item_tree.delete(item)
        if not self.selected_requisition_id:
            return
        for idx, row in enumerate(self.repo.requisition_items(self.selected_requisition_id)):
            existence = self.repo.filter_inventory_quantity_for_part(row["part_number"])
            requested = parse_float(row["quantity"], 0) or 0
            status = None
            if row["part_number"]:
                status = "URGENTE" if existence <= 0 else "PROXIMO" if existence < requested else "OK"
            self.requisition_item_tree.insert(
                "",
                END,
                iid=f"reqitem-{row['id']}",
                tags=self.tree_row_tags(idx, status),
                values=(
                    f"{row['quantity']:g}",
                    row["unit"],
                    row["part_number"],
                    f"{existence:g}",
                    row["description"],
                ),
            )

    def refresh_bitacora(self) -> None:
        if not hasattr(self, "bitacora_tree") or not hasattr(self, "bitacora_summary_tree"):
            return
        equipment_id = self.bitacora_equipment_map.get(self.bitacora_equipment.get())
        start = self.bitacora_start.get()
        end = self.bitacora_end.get()
        for item in self.bitacora_summary_tree.get_children():
            self.bitacora_summary_tree.delete(item)
        for idx, row in enumerate(self.repo.equipment_components_summary(equipment_id)):
            self.bitacora_summary_tree.insert(
                "",
                END,
                iid=f"sumcomp-{row['component_id']}" if row["component_id"] else f"sumeq-{row['equipment_id']}",
                tags=self.tree_row_tags(idx, row["status"]),
                values=(
                    row["code"],
                    row["description"],
                    row["family"],
                    row["name"] or "",
                    f"{row['current_meter'] or 0:.1f}",
                    f"{row['last_service_meter'] or 0:.1f}",
                    f"{row['next_service_meter'] or 0:.1f}",
                    f"{row['hours_remaining'] or 0:.1f}",
                    row["projected_date"],
                    row["status"],
                ),
            )
        for item in self.bitacora_tree.get_children():
            self.bitacora_tree.delete(item)
        for idx, row in enumerate(self.repo.equipment_log(equipment_id, start, end)):
            self.bitacora_tree.insert(
                "",
                END,
                iid=f"bitcap-{row['id']}",
                tags=self.tree_row_tags(idx, row["status"]),
                values=(
                    row["work_date"],
                    row["shift"],
                    row["captured_at"],
                    row["code"],
                    row["component"],
                    row["hi"] if row["hi"] is not None else "",
                    row["hf"] if row["hf"] is not None else "",
                    f"{row['worked_hours']:.1f}",
                    f"{row['mp_hours']:.1f}",
                    f"{row['mc_hours']:.1f}",
                    f"{row['standby_hours']:.1f}",
                    row["stops"],
                    f"{row['oil_liters']:.1f}",
                    f"{row['oil_motor_15w40']:.1f}",
                    f"{row['oil_hco_iso68']:.1f}",
                    f"{row['oil_trans_sae30']:.1f}",
                    f"{row['oil_sae50']:.1f}",
                    f"{row['oil_85w140']:.1f}",
                    f"{row['almo_liters']:.1f}",
                    f"{row['coolant_liters']:.1f}",
                    row["evidence_count"] or "",
                    row["status"],
                    row["fault"],
                    row["wear"],
                    row["observations"],
                ),
            )

    def refresh_history(self) -> None:
        if not hasattr(self, "history_capture_tree"):
            return
        equipment_id = self.history_equipment_map.get(self.history_equipment.get())
        trees = [
            self.history_capture_tree,
            self.history_service_tree,
            self.history_order_tree,
            self.history_req_tree,
        ]
        for tree in trees:
            for item in tree.get_children():
                tree.delete(item)
        if not equipment_id:
            for var in self.history_summary_vars.values():
                var.set("0")
            return
        data = self.repo.equipment_history(equipment_id, self.history_start.get(), self.history_end.get())
        if not data:
            return
        totals = data["totals"]
        self.history_summary_vars["Capturas"].set(str(totals["captures"]))
        self.history_summary_vars["Hrs trabajadas"].set(f"{totals['worked']:.1f}")
        self.history_summary_vars["MP"].set(f"{totals['mp']:.1f}")
        self.history_summary_vars["MC"].set(f"{totals['mc']:.1f}")
        self.history_summary_vars["Stand by"].set(f"{totals['standby']:.1f}")
        self.history_summary_vars["Aceite L"].set(f"{totals['oil']:.1f}")
        self.history_summary_vars["OT abiertas"].set(str(totals["open_orders"]))
        self.history_summary_vars["Req abiertas"].set(str(totals["open_requisitions"]))

        for idx, row in enumerate(data["captures"]):
            self.history_capture_tree.insert(
                "",
                END,
                iid=f"histcap-{row['id']}",
                tags=self.tree_row_tags(idx, row["status"]),
                values=(
                    row["work_date"],
                    row["shift"],
                    row["component"],
                    row["hi"],
                    row["hf"],
                    row["worked_hours"],
                    row["mp_hours"],
                    row["mc_hours"],
                    row["standby_hours"],
                    row["oil_liters"],
                    row["evidence_count"] or "",
                    row["status"],
                    row["observations"],
                ),
            )
        for idx, row in enumerate(data["services"]):
            self.history_service_tree.insert(
                "",
                END,
                tags=self.tree_row_tags(idx, row.status),
                values=(
                    row.component,
                    row.meter_type,
                    f"{row.current_meter:.1f}",
                    f"{row.last_service_meter:.1f}",
                    f"{row.next_service_meter:.1f}",
                    f"{row.hours_remaining:.1f}",
                    row.projected_date or "",
                    row.status,
                ),
            )
        for idx, row in enumerate(data["orders"]):
            self.history_order_tree.insert(
                "",
                END,
                tags=self.tree_row_tags(idx, row["status"]),
                values=(
                    row["order_number"],
                    row["work_date"],
                    row["maintenance_type"],
                    row["priority"],
                    row["mechanic"],
                    row["status"],
                    row["reported_failure"],
                ),
            )
        for idx, row in enumerate(data["requisitions"]):
            self.history_req_tree.insert(
                "",
                END,
                tags=self.tree_row_tags(idx, row["status"]),
                values=(
                    row["folio"],
                    row["request_date"],
                    row["priority"],
                    row["status"],
                    row["items"],
                    row["notes"],
                ),
            )

    def export_history_excel_to_folder(self) -> Path | None:
        equipment_id = self.history_equipment_map.get(self.history_equipment.get())
        if not equipment_id:
            messagebox.showwarning(APP_NAME, "Selecciona un equipo para exportar historial.")
            return None
        data = self.repo.equipment_history(equipment_id, self.history_start.get(), self.history_end.get())
        if not data:
            messagebox.showwarning(APP_NAME, "No se encontro informacion para el equipo seleccionado.")
            return None
        path = equipment_history_file_path(data["equipment"], self.history_start.get(), self.history_end.get())
        try:
            export_equipment_history_excel(data, path)
            messagebox.showinfo(APP_NAME, f"Historial exportado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo exportar historial:\n{exc}")
            return None

    def export_history_pdf_to_folder(self) -> Path | None:
        equipment_id = self.history_equipment_map.get(self.history_equipment.get())
        if not equipment_id:
            messagebox.showwarning(APP_NAME, "Selecciona un equipo para exportar expediente.")
            return None
        data = self.repo.equipment_history(equipment_id, self.history_start.get(), self.history_end.get())
        if not data:
            messagebox.showwarning(APP_NAME, "No se encontro informacion para el equipo seleccionado.")
            return None
        path = equipment_history_file_path(data["equipment"], self.history_start.get(), self.history_end.get(), "pdf")
        try:
            export_equipment_history_pdf(self.repo, data, path)
            messagebox.showinfo(APP_NAME, f"Expediente PDF exportado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo exportar expediente PDF:\n{exc}")
            return None

    def selected_tire_filter_equipment_id(self) -> int | None:
        if not hasattr(self, "tire_filter_equipment_map"):
            return None
        equipment_id = self.tire_filter_equipment_map.get(self.tire_filter_equipment.get())
        return int(equipment_id) if equipment_id else None

    def selected_tire_filter_label(self) -> str:
        if not hasattr(self, "tire_filter_equipment"):
            return "Todos los equipos"
        return self.tire_filter_equipment.get() or "Todos los equipos"

    def apply_tire_equipment_from_form(self) -> None:
        selected = self.tire_vars["equipment"].get()
        if selected in self.tire_equipment_map:
            self.tire_filter_equipment.set(selected)
            self.tire_event_vars["equipment"].set(selected)
        self.refresh_tires()

    def apply_tire_equipment_from_event(self) -> None:
        selected = self.tire_event_vars["equipment"].get()
        if selected in self.tire_equipment_map:
            self.tire_filter_equipment.set(selected)
            self.tire_vars["equipment"].set(selected)
        self.refresh_tires()

    def apply_tire_equipment_filter(self) -> None:
        selected = self.tire_filter_equipment.get()
        if selected and selected != "Todos los equipos" and selected in self.tire_equipment_map:
            self.tire_vars["equipment"].set(selected)
            self.tire_event_vars["equipment"].set(selected)
        self.refresh_tires()

    def tire_label_for_id(self, tire_id: int) -> str:
        for label, mapped_id in self.tire_map.items():
            if mapped_id == tire_id:
                return label
        return ""

    def set_tire_event_selection_by_id(self, tire_id: int) -> None:
        label = self.tire_label_for_id(tire_id)
        if label:
            self.tire_event_vars["tire"].set(label)
        self.refresh_tire_events()

    def next_tire_position_for_equipment(self, equipment_id: int | None, current_position: str) -> str:
        current = (current_position or "").strip().upper()
        used = {
            (row.position or "").strip().upper()
            for row in self.repo.tire_rows("Todas", equipment_id)
            if row.status != "Baja"
        }
        if current in TIRE_POSITIONS:
            start = TIRE_POSITIONS.index(current) + 1
            candidates = TIRE_POSITIONS[start:] + TIRE_POSITIONS[:start]
        else:
            candidates = TIRE_POSITIONS
        return next((position for position in candidates if position not in used), current or TIRE_POSITIONS[0])

    def prepare_next_tire_capture(self, equipment_id: int | None, saved_position: str) -> None:
        self.tire_vars["tire_code"].set("")
        self.tire_vars["brand"].set("")
        self.tire_vars["model"].set("")
        self.tire_vars["notes"].set("")
        self.tire_vars["position"].set(self.next_tire_position_for_equipment(equipment_id, saved_position))
        self.tire_vars["tread_current"].set("")
        self.tire_vars["pressure_current"].set("0")

    def refresh_tires(self) -> None:
        if not hasattr(self, "tire_tree"):
            return
        equipment_id = self.selected_tire_filter_equipment_id()
        all_status_tires = self.repo.tire_rows(self.tire_status_filter.get(), equipment_id)
        tires = [row for row in all_status_tires if tire_condition_matches(row, self.tire_life_filter.get())]
        self.tire_map = {
            f"{row.tire_code} - {row.equipment_code or 'SIN EQUIPO'} - {row.position}": row.id
            for row in tires
        }
        tire_values = list(self.tire_map.keys())
        self.tire_event_tire_combo["values"] = tire_values
        if tire_values and self.tire_event_vars["tire"].get() not in tire_values:
            self.tire_event_vars["tire"].set(tire_values[0])
        elif not tire_values:
            self.tire_event_vars["tire"].set("")
        for item in self.tire_tree.get_children():
            self.tire_tree.delete(item)
        counts = {"CRITICA": 0, "PROXIMA": 0, "REVISION": 0, "OK": 0}
        for row in all_status_tires:
            if row.control_status in counts:
                counts[row.control_status] += 1
        avg_life = sum(row.life_percent for row in all_status_tires) / len(all_status_tires) if all_status_tires else 0
        equipment_label = self.selected_tire_filter_label()
        equipment_text = equipment_label.split(" - ", 1)[0] if equipment_label != "Todos los equipos" else "Todos"
        self.tire_summary_text.set(
            f"Equipo: {equipment_text} | Mostrando: {len(tires)} de {len(all_status_tires)} | "
            f"Criticas: {counts['CRITICA']} | Proximas: {counts['PROXIMA']} | "
            f"Revision: {counts['REVISION']} | OK: {counts['OK']} | Vida prom.: {avg_life:.0f}%"
        )
        for idx, row in enumerate(tires):
            self.tire_tree.insert(
                "",
                END,
                iid=str(row.id),
                tags=self.tree_row_tags(idx, row.control_status),
                values=(
                    row.tire_code,
                    row.equipment_code,
                    row.position,
                    row.brand,
                    row.model,
                    row.size,
                    row.install_date,
                    f"{row.install_meter:.1f}",
                    f"{row.current_meter:.1f}",
                    f"{row.hours_used:.1f}",
                    f"{row.life_percent:.0f}%",
                    f"{row.life_remaining_hours:.1f}",
                    f"{row.tread_current:.1f}",
                    f"{row.tread_remaining_percent:.0f}%" if row.tread_initial > 0 and row.tread_current > 0 else "S/D",
                    f"{row.pressure_current:.0f}",
                    row.control_status,
                    row.recommendation,
                    row.status,
                    row.notes,
                ),
            )
        self.refresh_tire_events()

    def refresh_tire_events(self) -> None:
        if not hasattr(self, "tire_event_tree"):
            return
        tire_id = self.tire_map.get(self.tire_event_vars["tire"].get())
        for item in self.tire_event_tree.get_children():
            self.tire_event_tree.delete(item)
        if not tire_id:
            return
        for row in self.repo.tire_events(tire_id):
            self.tire_event_tree.insert(
                "",
                END,
                iid=f"tireevent-{row['id']}",
                values=(
                    row["event_date"],
                    row["event_type"],
                    row["equipment_code"],
                    row["position"],
                    f"{row['meter']:.1f}",
                    f"{row['tread_mm']:.1f}",
                    f"{row['pressure_psi']:.0f}",
                    f"{row['cost']:.2f}",
                    row["notes"],
                ),
            )

    def export_tire_report_excel_to_folder(self) -> Path | None:
        status_filter = self.tire_status_filter.get() if hasattr(self, "tire_status_filter") else "Todas"
        condition_filter = self.tire_life_filter.get() if hasattr(self, "tire_life_filter") else "Todas"
        equipment_id = self.selected_tire_filter_equipment_id()
        equipment_label = self.selected_tire_filter_label()
        path = tire_report_file_path("xlsx", tire_report_filter_label(status_filter, condition_filter, equipment_label))
        try:
            export_tire_report_excel(self.repo, path, status_filter, condition_filter, equipment_id, equipment_label)
            messagebox.showinfo(APP_NAME, f"Reporte de llantas Excel generado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar el reporte de llantas Excel:\n{exc}")
            return None

    def export_tire_report_pdf_to_folder(self) -> Path | None:
        status_filter = self.tire_status_filter.get() if hasattr(self, "tire_status_filter") else "Todas"
        condition_filter = self.tire_life_filter.get() if hasattr(self, "tire_life_filter") else "Todas"
        equipment_id = self.selected_tire_filter_equipment_id()
        equipment_label = self.selected_tire_filter_label()
        path = tire_report_file_path("pdf", tire_report_filter_label(status_filter, condition_filter, equipment_label))
        try:
            export_tire_report_pdf(self.repo, path, status_filter, condition_filter, equipment_id, equipment_label)
            messagebox.showinfo(APP_NAME, f"Reporte de llantas PDF generado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar el reporte de llantas PDF:\n{exc}")
            return None

    def select_tire_report_photos(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Selecciona fotos para reporte de llantas",
            filetypes=[
                ("Imagenes", "*.jpg *.jpeg *.png *.bmp *.webp"),
                ("Todos", "*.*"),
            ],
        )
        if not paths:
            return
        self.tire_report_photo_paths = [Path(path) for path in paths]
        self.tire_ppt_photo_status.set(f"Fotos PPT: {len(self.tire_report_photo_paths)}")

    def export_tire_equipment_ppt_to_folder(self) -> Path | None:
        equipment_label = self.tire_ppt_equipment.get() if hasattr(self, "tire_ppt_equipment") else ""
        equipment_id = self.tire_equipment_map.get(equipment_label)
        if not equipment_id:
            messagebox.showwarning(APP_NAME, "Selecciona el equipo para generar el reporte PPT de llantas.")
            return None
        equipment = self.repo.equipment_by_id(equipment_id)
        equipment_code = equipment["code"] if equipment else "Equipo"
        path = tire_equipment_report_file_path(equipment_code, "pptx")
        try:
            export_tire_equipment_report_pptx(self.repo, path, equipment_id, self.tire_report_photo_paths)
            messagebox.showinfo(APP_NAME, f"Reporte PowerPoint de llantas generado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar el reporte PowerPoint de llantas:\n{exc}")
            return None

    def open_tire_report_folder(self) -> None:
        folder = tire_report_output_dir()
        try:
            os.startfile(str(folder))
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo abrir la carpeta:\n{folder}\n\n{exc}")

    def fill_work_order_equipment(self) -> None:
        equipment_id = self.work_order_equipment_map.get(self.work_order_vars["equipment"].get())
        if not equipment_id:
            return
        row = self.repo.equipment_by_id(equipment_id)
        if not row:
            return
        self.work_order_vars["equipment_number"].set(row["code"])
        self.work_order_vars["equipment_model"].set(row["description"])

    def work_order_form_data(self) -> dict:
        data = {key: var.get() for key, var in self.work_order_vars.items()}
        data["equipment_id"] = self.work_order_equipment_map.get(data.get("equipment", ""))
        data["component_id"] = self.selected_work_order_component_id
        for key, text in self.work_order_texts.items():
            data[key] = text.get("1.0", END)
        return data

    def new_work_order(self) -> None:
        self.selected_work_order_id = None
        self.selected_work_order_component_id = None
        for key, var in self.work_order_vars.items():
            if key == "order_number":
                var.set(self.repo.next_work_order_number())
            elif key == "work_date":
                var.set(today_iso())
            elif key in ("diesel_meter", "electric_meter", "percussion_hours", "compressor_hours", "oil_motor_15w40", "oil_hydraulic", "oil_transmission", "oil_differential", "coolant_liters", "atf_liters"):
                var.set("0")
            elif key == "priority":
                var.set("24 Hrs")
            elif key == "maintenance_type":
                var.set("Preventivo")
            elif key == "attribute":
                var.set("Motor")
            elif key == "status":
                var.set("Abierta")
            else:
                var.set("")
        for text in self.work_order_texts.values():
            text.delete("1.0", END)
        if hasattr(self, "work_order_tree"):
            self.suppress_work_order_select = True
            self.work_order_tree.selection_remove(self.work_order_tree.selection())
            self.after_idle(lambda: setattr(self, "suppress_work_order_select", False))

    def save_work_order(self, show_message: bool = True) -> int | None:
        try:
            data = self.work_order_form_data()
            if self.selected_work_order_id:
                self.repo.update_work_order(self.selected_work_order_id, data)
                work_order_id = self.selected_work_order_id
            else:
                work_order_id = self.repo.save_work_order(data)
                self.selected_work_order_id = work_order_id
            self.refresh_work_orders()
            self.load_work_order(work_order_id)
            if show_message:
                messagebox.showinfo(APP_NAME, "Orden de trabajo guardada.")
            return work_order_id
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return None

    def current_work_order_id(self) -> int | None:
        return self.selected_work_order_id or self._selected_record_id(self.work_order_tree, "wo-")

    def change_selected_work_order_status(self, status: str, confirm_message: str | None = None) -> None:
        work_order_id = self.current_work_order_id()
        if not work_order_id:
            messagebox.showwarning(APP_NAME, "Selecciona una orden de trabajo.")
            return
        if confirm_message and not messagebox.askyesno(APP_NAME, confirm_message):
            return
        try:
            self.repo.update_work_order_status(work_order_id, status)
            self.refresh_work_orders()
            self.refresh_weekly_plan()
            self.refresh_history()
            self.load_work_order(work_order_id)
            messagebox.showinfo(APP_NAME, f"OT actualizada a estatus: {status}.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo actualizar la OT:\n{exc}")

    def start_selected_work_order(self) -> None:
        self.change_selected_work_order_status("En proceso")

    def cancel_selected_work_order(self) -> None:
        self.change_selected_work_order_status(
            "Cancelada",
            "Se marcara la OT como Cancelada.\n\nDeseas continuar?",
        )

    def close_selected_work_order(self) -> None:
        work_order_id = self.save_work_order(show_message=False)
        if not work_order_id:
            return
        row = self.repo.work_order_by_id(work_order_id)
        if not row:
            messagebox.showwarning(APP_NAME, "No se encontro la orden de trabajo.")
            return
        if normalize_meter_type(row["status"]) == "TERMINADA":
            messagebox.showinfo(APP_NAME, "La orden de trabajo ya esta terminada.")
            return
        if not messagebox.askyesno(
            APP_NAME,
            "Se marcara la OT como Terminada.\n\n"
            "Si es preventiva, tambien se actualizara el ultimo servicio del componente.",
        ):
            return
        try:
            result = self.repo.close_work_order(work_order_id)
            self.refresh_work_orders()
            self.refresh_services()
            self.refresh_weekly_plan()
            self.refresh_bitacora()
            self.refresh_history()
            self.load_work_order(work_order_id)
            if result["pm_updated"]:
                messagebox.showinfo(
                    APP_NAME,
                    "OT cerrada y preventivo actualizado.\n\n"
                    f"Componente: {result['component']}\n"
                    f"Ultimo servicio: {result['meter']:.1f}",
                )
            elif result["status"] == "already_closed":
                messagebox.showinfo(APP_NAME, "La orden de trabajo ya estaba terminada.")
            else:
                messagebox.showinfo(
                    APP_NAME,
                    "OT cerrada.\n\n"
                    "No se actualizo PM porque no se identifico un componente preventivo con horometro valido.",
                )
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo cerrar la OT:\n{exc}")

    def create_requisition_from_work_order(self) -> int | None:
        work_order_id = self.save_work_order(show_message=False)
        if not work_order_id:
            return None
        try:
            result = self.repo.create_requisition_from_work_order(work_order_id)
            if not result["id"]:
                if result.get("reason") == "no_equipment":
                    messagebox.showwarning(APP_NAME, "La OT no tiene equipo ligado para buscar refacciones.")
                else:
                    interval = result.get("interval") or "servicio seleccionado"
                    messagebox.showwarning(
                        APP_NAME,
                        "No se encontraron filtros/refacciones para esta OT.\n\n"
                        f"Registra partidas en 'Filtros servicio' para el equipo y {interval}.",
                    )
                return None

            self.selected_requisition_id = result["id"]
            self.refresh_requisitions()
            iid = f"req-{result['id']}"
            if hasattr(self, "requisition_tree") and iid in self.requisition_tree.get_children():
                self.requisition_tree.selection_set(iid)
                self.requisition_tree.see(iid)
                self.load_selected_requisition(silent=True)
            self.select_module(self.requisitions_tab_container)

            if result.get("existing"):
                messagebox.showinfo(APP_NAME, f"Ya existe requisicion abierta para esta OT:\n{result['folio']}")
            else:
                extra = "" if result.get("exact") else "\n\nNo habia coincidencia exacta de servicio; se usaron las refacciones registradas del equipo."
                messagebox.showinfo(
                    APP_NAME,
                    f"Requisicion generada desde OT:\n{result['folio']}\n\nPartidas: {result['items']}{extra}",
                )
            return result["id"]
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar requisicion desde OT:\n{exc}")
            return None

    def open_requisition_from_work_order(self) -> int | None:
        work_order_id = self.current_work_order_id()
        if not work_order_id:
            messagebox.showwarning(APP_NAME, "Selecciona una orden de trabajo.")
            return None
        row = self.repo.work_order_by_id(work_order_id)
        if not row:
            messagebox.showwarning(APP_NAME, "No se encontro la OT seleccionada.")
            return None
        requisition = self.repo.open_requisition_for_work_order(work_order_id, row["order_number"], include_closed=True)
        if not requisition:
            messagebox.showwarning(APP_NAME, "Esta OT no tiene requisicion ligada.")
            return None
        if not requisition["work_order_id"]:
            self.repo.link_requisition_to_work_order(requisition["id"], work_order_id)
        return requisition["id"] if self.open_requisition_by_id(requisition["id"], clear_filters=True) else None

    def load_work_order(self, work_order_id: int, sync_tree: bool = True) -> None:
        if self.loading_work_order:
            return
        row = self.repo.work_order_by_id(work_order_id)
        if not row:
            return
        self.loading_work_order = True
        try:
            self.selected_work_order_id = work_order_id
            self.selected_work_order_component_id = row["component_id"] if "component_id" in row.keys() else None
            selected_equipment = next((label for label, value in self.work_order_equipment_map.items() if value == row["equipment_id"]), "")
            for key, var in self.work_order_vars.items():
                if key == "equipment":
                    var.set(selected_equipment)
                else:
                    var.set(str(row[key] if row[key] is not None else ""))
            for key, text in self.work_order_texts.items():
                text.delete("1.0", END)
                text.insert("1.0", row[key] or "")
            if sync_tree and hasattr(self, "work_order_tree"):
                iid = f"wo-{work_order_id}"
                if iid in self.work_order_tree.get_children():
                    if iid not in self.work_order_tree.selection():
                        self.suppress_work_order_select = True
                        self.work_order_tree.selection_set(iid)
                        self.after_idle(lambda: setattr(self, "suppress_work_order_select", False))
                    self.work_order_tree.see(iid)
        finally:
            self.loading_work_order = False

    def select_work_order_from_tree(self) -> None:
        if self.suppress_work_order_select or self.loading_work_order:
            return
        work_order_id = self._selected_record_id(self.work_order_tree, "wo-")
        if work_order_id and work_order_id != self.selected_work_order_id:
            self.load_work_order(work_order_id, sync_tree=False)

    def clear_work_order_filters(self) -> None:
        self.work_order_filter_start.set("")
        self.work_order_filter_end.set("")
        self.work_order_filter_status.set("Todas")
        self.work_order_filter_query.set("")
        self.refresh_work_orders()

    def filtered_work_order_rows(self):
        return self.repo.work_order_rows(
            self.work_order_filter_start.get() if hasattr(self, "work_order_filter_start") else None,
            self.work_order_filter_end.get() if hasattr(self, "work_order_filter_end") else None,
            self.work_order_filter_status.get() if hasattr(self, "work_order_filter_status") else None,
            self.work_order_filter_query.get() if hasattr(self, "work_order_filter_query") else None,
        )

    def export_filtered_work_orders_excel(self) -> Path | None:
        try:
            rows = self.filtered_work_order_rows()
            if not rows:
                messagebox.showwarning(APP_NAME, "No hay ordenes para exportar con los filtros actuales.")
                return None
            filters = {
                "Desde": self.work_order_filter_start.get(),
                "Hasta": self.work_order_filter_end.get(),
                "Estatus": self.work_order_filter_status.get(),
                "Busqueda": self.work_order_filter_query.get(),
            }
            path = work_order_list_file_path(filters["Desde"], filters["Hasta"])
            export_work_order_list_excel(rows, path, filters)
            messagebox.showinfo(APP_NAME, f"Listado de OT exportado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo exportar listado de OT:\n{exc}")
            return None

    def refresh_work_orders(self) -> None:
        if not hasattr(self, "work_order_tree"):
            return
        for item in self.work_order_tree.get_children():
            self.work_order_tree.delete(item)
        rows = self.filtered_work_order_rows()
        totals = {"abiertas": 0, "proceso": 0, "terminadas": 0, "canceladas": 0}
        selected_iid = f"wo-{self.selected_work_order_id}" if self.selected_work_order_id else ""
        for row in rows:
            status_key = normalize_meter_type(row["status"])
            if status_key == "TERMINADA":
                tag = "closed"
                totals["terminadas"] += 1
            elif status_key == "CANCELADA":
                tag = "cancelled"
                totals["canceladas"] += 1
            elif status_key == "EN PROCESO":
                tag = "progress"
                totals["proceso"] += 1
            else:
                tag = "open"
                totals["abiertas"] += 1
            self.work_order_tree.insert(
                "",
                END,
                iid=f"wo-{row['id']}",
                values=(
                    row["order_number"],
                    row["work_date"],
                    row["equipment_code"],
                    row["component_name"],
                    row["mechanic"],
                    row["maintenance_type"],
                    row["status"],
                    row["requisition_count"],
                ),
                tags=(tag,),
            )
        if hasattr(self, "work_order_summary"):
            self.work_order_summary.set(
                f"{len(rows)} OT | abiertas {totals['abiertas']} | proceso {totals['proceso']} | terminadas {totals['terminadas']}"
            )
        if selected_iid and selected_iid in self.work_order_tree.get_children():
            self.suppress_work_order_select = True
            self.work_order_tree.selection_set(selected_iid)
            self.work_order_tree.see(selected_iid)
            self.after_idle(lambda: setattr(self, "suppress_work_order_select", False))

    def filter_part_form_data(self) -> dict:
        equipment_id = self.filter_equipment_map.get(self.filter_vars["equipment"].get())
        if not equipment_id:
            raise ValueError("Selecciona un equipo.")
        existing_url = ""
        if self.selected_filter_part_id:
            row = self.repo.filter_part_by_id(self.selected_filter_part_id)
            existing_url = row["donaldson_url"] if row else ""
        return {
            "equipment_id": equipment_id,
            "service_interval": self.filter_vars["service_interval"].get(),
            "item_type": self.filter_vars["item_type"].get(),
            "part_number": self.filter_vars["part_number"].get(),
            "donaldson_part": self.filter_vars["donaldson_part"].get(),
            "donaldson_url": existing_url,
            "description": self.filter_vars["description"].get(),
            "quantity": self.filter_vars["quantity"].get(),
            "unit": self.filter_vars["unit"].get(),
            "notes": self.filter_vars["notes"].get(),
        }

    def new_filter_part(self) -> None:
        self.selected_filter_part_id = None
        for key, default in (
            ("item_type", "Filtro"),
            ("part_number", ""),
            ("donaldson_part", ""),
            ("description", ""),
            ("quantity", "1"),
            ("unit", "PZA"),
            ("notes", ""),
        ):
            self.filter_vars[key].set(default)
        if hasattr(self, "filter_tree"):
            self.filter_tree.selection_remove(self.filter_tree.selection())

    def save_filter_part(self) -> None:
        try:
            data = self.filter_part_form_data()
            if not data["description"].strip() and not data["part_number"].strip() and not data["donaldson_part"].strip():
                raise ValueError("Captura descripcion, numero de parte o equivalente Donaldson.")
            quantity = parse_float(data.get("quantity"), 0)
            if quantity is None or quantity <= 0:
                raise ValueError("La cantidad debe ser mayor a cero.")
            if not data["part_number"].strip() and not messagebox.askyesno(
                APP_NAME,
                "La refaccion no tiene numero de parte.\n\nDeseas guardarla de todos modos?",
            ):
                return
            if self.selected_filter_part_id:
                self.repo.update_filter_part(self.selected_filter_part_id, data)
            else:
                self.selected_filter_part_id = self.repo.save_filter_part(data)
            self.refresh_filter_parts()
            self.publish_cloud_catalog_async()
            messagebox.showinfo(APP_NAME, "Filtro/refaccion guardado.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def load_selected_filter_part(self, silent: bool = False) -> None:
        filter_id = self._selected_record_id(self.filter_tree, "filterpart-")
        if not filter_id:
            if not silent:
                messagebox.showwarning(APP_NAME, "Selecciona un filtro/refaccion.")
            return
        row = self.repo.filter_part_by_id(filter_id)
        if not row:
            return
        self.selected_filter_part_id = filter_id
        selected_equipment = next((label for label, value in self.filter_equipment_map.items() if value == row["equipment_id"]), "")
        self.filter_vars["equipment"].set(selected_equipment)
        self.filter_vars["service_interval"].set(row["service_interval"])
        self.filter_vars["item_type"].set(row["item_type"])
        self.filter_vars["part_number"].set(row["part_number"])
        self.filter_vars["donaldson_part"].set(row["donaldson_part"])
        self.filter_vars["description"].set(row["description"])
        self.filter_vars["quantity"].set(f"{row['quantity']:g}")
        self.filter_vars["unit"].set(row["unit"])
        self.filter_vars["notes"].set(row["notes"])

    def delete_selected_filter_part(self) -> None:
        if not self.require_role("Administrador"):
            return
        filter_id = self._selected_record_id(self.filter_tree, "filterpart-")
        if not filter_id:
            messagebox.showwarning(APP_NAME, "Selecciona un filtro/refaccion para eliminar.")
            return
        row = self.repo.filter_part_by_id(filter_id)
        if not row:
            return
        confirmed = messagebox.askyesno(
            APP_NAME,
            "Se quitara este renglon de la solicitud.\n\n"
            f"{row['equipment_code']} - {row['service_interval']} - {row['description']}\n\n"
            "Deseas continuar?",
        )
        if not confirmed:
            return
        try:
            self.repo.delete_filter_part(filter_id)
            self.selected_filter_part_id = None
            self.refresh_filter_parts()
            self.new_filter_part()
            self.publish_cloud_catalog_async()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def import_filter_parts_dialog(self) -> None:
        if not self.require_role("Administrador"):
            return
        path = filedialog.askopenfilename(
            title="Importar lista de filtros",
            filetypes=[("Excel o CSV", "*.xls *.xlsx *.xlsm *.csv"), ("Excel", "*.xls *.xlsx *.xlsm"), ("CSV", "*.csv"), ("Todos", "*.*")],
        )
        if not path:
            return
        try:
            result = self.repo.import_filter_parts(Path(path))
            self.refresh_all()
            self.publish_cloud_catalog_async()
            error_text = ""
            if result["errors"]:
                error_text = "\n\nPrimeros avisos:\n" + "\n".join(result["errors"])
            messagebox.showinfo(
                APP_NAME,
                "Importacion de filtros terminada.\n"
                f"Nuevos: {result['imported']}\n"
                f"Actualizados: {result['updated']}\n"
                f"Equipos creados: {result['created_equipment']}\n"
                f"Omitidos: {result['skipped']}"
                f"{error_text}",
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo importar la lista de filtros:\n{exc}")

    def import_filter_inventory_dialog(self) -> None:
        if not self.require_role("Administrador"):
            return
        path = filedialog.askopenfilename(
            title="Importar inventario de filtros de almacen",
            filetypes=[("Excel o CSV", "*.xls *.xlsx *.xlsm *.csv"), ("Excel", "*.xls *.xlsx *.xlsm"), ("CSV", "*.csv"), ("Todos", "*.*")],
        )
        if not path:
            return
        try:
            result = self.repo.import_filter_inventory(Path(path))
            self.refresh_filter_parts()
            self.refresh_requisition_items()
            self.update_requisition_item_inventory_preview()
            self.publish_cloud_catalog_async()
            error_text = ""
            if result["errors"]:
                error_text = "\n\nPrimeros avisos:\n" + "\n".join(result["errors"])
            messagebox.showinfo(
                APP_NAME,
                "Inventario de almacen importado.\n"
                f"Partes en inventario: {result['imported']}\n"
                f"Cantidad total: {result['total_quantity']:g}\n"
                f"Filtros empatados: {result['matched_filters']}\n"
                f"Filtros con faltante: {result['shortage_filters']}\n"
                f"Omitidos: {result['skipped']}"
                f"{error_text}",
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo importar el inventario:\n{exc}")

    def create_requisitions_from_inventory_shortages(self) -> None:
        if not self.require_role("Administrador"):
            return
        selected_ids = self.filter_selected_ids()
        filter_ids = selected_ids or self.visible_filter_part_ids()
        if not filter_ids:
            messagebox.showwarning(APP_NAME, "No hay filtros visibles o seleccionados para revisar.")
            return
        try:
            if not self.repo.filter_inventory_rows():
                messagebox.showwarning(APP_NAME, "Importa primero el inventario de almacen.")
                return
            shortages = self.repo.filter_inventory_shortages(filter_ids)
            if not shortages:
                messagebox.showinfo(APP_NAME, "No se detectaron faltantes contra el inventario importado.")
                return
            equipment_count = len({item["equipment_id"] for item in shortages})
            scope = "seleccionados" if selected_ids else "visibles"
            confirmed = messagebox.askyesno(
                APP_NAME,
                f"Se generaran {equipment_count} requisicion(es) por equipo con {len(shortages)} partida(s) faltante(s).\n\n"
                f"Alcance: filtros {scope}.\n\n"
                "Deseas continuar?",
            )
            if not confirmed:
                return
            result = self.repo.create_requisitions_from_filter_inventory_shortages(filter_ids)
            self.refresh_all()
            if result["ids"]:
                self.open_requisition_by_id(result["ids"][0], clear_filters=True)
            messagebox.showinfo(
                APP_NAME,
                "Requisiciones generadas por faltantes.\n"
                f"Requisiciones: {result['created']}\n"
                f"Partidas: {result['items']}\n"
                f"Folios: {', '.join(result['folios'])}",
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudieron generar las requisiciones:\n{exc}")

    def create_filter_import_template_dialog(self) -> None:
        path = filter_request_output_dir() / "Plantilla_Importar_Filtros.xlsx"
        try:
            create_filter_import_template(path)
            messagebox.showinfo(APP_NAME, f"Plantilla generada:\n{path}")
            try:
                os.startfile(str(path))
            except Exception:
                pass
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar la plantilla:\n{exc}")

    def open_donaldson_lookup(self) -> None:
        row = None
        filter_id = self._selected_record_id(self.filter_tree, "filterpart-") if hasattr(self, "filter_tree") else None
        if filter_id:
            row = self.repo.filter_part_by_id(filter_id)
        direct_url = ""
        query = ""
        if row:
            direct_url = (row["donaldson_url"] or "").strip()
            query = (
                (row["donaldson_part"] or "").strip()
                or (row["part_number"] or "").strip()
                or (row["description"] or "").strip()
                or (row["equipment_description"] or "").strip()
                or (row["equipment_code"] or "").strip()
            )
        else:
            equipment_id = self.filter_equipment_map.get(self.filter_vars["equipment"].get())
            equipment = self.repo.equipment_by_id(equipment_id) if equipment_id else None
            query = (
                self.filter_vars["donaldson_part"].get().strip()
                or self.filter_vars["part_number"].get().strip()
                or self.filter_vars["description"].get().strip()
                or (equipment["description"] if equipment else "")
                or (equipment["code"] if equipment else "")
            )
        url = direct_url if direct_url.lower().startswith(("http://", "https://")) else donaldson_search_url(query)
        try:
            webbrowser.open(url)
        except Exception:
            try:
                os.startfile(url)
            except Exception as exc:
                messagebox.showerror(APP_NAME, f"No se pudo abrir Donaldson:\n{url}\n\n{exc}")

    def current_filter_request_context(self):
        equipment_id = self.filter_equipment_map.get(self.filter_vars["equipment"].get())
        if not equipment_id:
            messagebox.showwarning(APP_NAME, "Selecciona un equipo para generar la solicitud.")
            return None
        service_interval = self.filter_vars["service_interval"].get()
        selected_rows = self.selected_filter_part_rows()
        rows = selected_rows or self.repo.filter_parts(equipment_id, service_interval)
        if not rows:
            messagebox.showwarning(
                APP_NAME,
                "No hay filtros/refacciones para generar.\n\n"
                "Selecciona renglones del equipo o registra partidas para el servicio elegido.",
            )
            return None
        equipment = self.repo.equipment_by_id(equipment_id)
        return {
            "equipment": equipment,
            "service_interval": service_interval,
            "request_date": self.filter_vars["request_date"].get() or today_iso(),
            "requester": self.filter_vars["requester"].get(),
            "rows": rows,
            "selected_only": bool(selected_rows),
        }

    def export_filter_request_pdf_to_folder(self, show_message: bool = True) -> Path | None:
        context = self.current_filter_request_context()
        if not context:
            return None
        path = filter_request_file_path(context, "pdf")
        try:
            export_filter_request_pdf(self.repo, context, path)
            if show_message:
                messagebox.showinfo(APP_NAME, f"Solicitud PDF guardada:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar PDF:\n{exc}")
            return None

    def export_filter_request_excel_to_folder(self, show_message: bool = True) -> Path | None:
        context = self.current_filter_request_context()
        if not context:
            return None
        path = filter_request_file_path(context, "xlsx")
        try:
            export_filter_request_excel(self.repo, context, path)
            if show_message:
                messagebox.showinfo(APP_NAME, f"Solicitud Excel guardada:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar Excel:\n{exc}")
            return None

    def export_filter_request_files_to_folder(self) -> None:
        context = self.current_filter_request_context()
        if not context:
            return
        pdf_path = filter_request_file_path(context, "pdf")
        excel_path = filter_request_file_path(context, "xlsx")
        try:
            export_filter_request_pdf(self.repo, context, pdf_path)
            export_filter_request_excel(self.repo, context, excel_path)
            messagebox.showinfo(APP_NAME, f"Solicitudes generadas:\n{pdf_path}\n{excel_path}")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudieron generar los archivos:\n{exc}")

    def open_filter_request_folder(self) -> None:
        folder = filter_request_output_dir()
        try:
            os.startfile(str(folder))
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo abrir la carpeta:\n{folder}\n\n{exc}")

    def new_requisition(self) -> None:
        self.selected_requisition_id = None
        self.selected_requisition_item_id = None
        defaults = {
            "folio": self.repo.next_requisition_folio(),
            "request_date": today_iso(),
            "authorization_date": today_iso(),
            "equipment": "PARA STOCK",
            "cost_center": "",
            "request_area": "MTTO",
            "location": "PROVIDENCIA",
            "requesting_unit": "TALLER CENTRAL",
            "operating_unit": "PROVIDENCIA",
            "priority": "URGENTE",
            "recommendation": "ORIGINAL",
            "status": "Abierta",
            "notes": "",
        }
        for key, value in defaults.items():
            self.requisition_vars[key].set(value)
        self.new_requisition_item()
        self.refresh_requisition_items()

    def requisition_data_from_form(self) -> dict:
        return {key: var.get() for key, var in self.requisition_vars.items()}

    def save_requisition(self, show_message: bool = True, refresh: bool = True) -> int | None:
        try:
            data = self.requisition_data_from_form()
            if self.selected_requisition_id:
                self.repo.update_requisition(self.selected_requisition_id, data)
                requisition_id = self.selected_requisition_id
            else:
                existing = self.repo.requisition_by_folio(data.get("folio", ""))
                if existing:
                    requisition_id = existing["id"]
                    self.repo.update_requisition(requisition_id, data)
                else:
                    requisition_id = self.repo.save_requisition(data)
                self.selected_requisition_id = requisition_id
            if refresh:
                self.refresh_requisitions()
            if show_message:
                messagebox.showinfo(APP_NAME, "Requisicion guardada.")
            return requisition_id
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return None

    def current_requisition_id(self) -> int | None:
        return self.selected_requisition_id or self._selected_record_id(self.requisition_tree, "req-")

    def change_selected_requisition_status(self, status: str, confirm_message: str | None = None) -> None:
        requisition_id = self.current_requisition_id()
        if not requisition_id:
            messagebox.showwarning(APP_NAME, "Selecciona una requisicion.")
            return
        if confirm_message and not messagebox.askyesno(APP_NAME, confirm_message):
            return
        try:
            if normalize_meter_type(status) == "SURTIDA" and not self.repo.requisition_items(requisition_id):
                messagebox.showwarning(APP_NAME, "No puedes marcar como surtida una requisicion sin partidas.")
                return
            self.repo.update_requisition_status(requisition_id, status)
            self.selected_requisition_id = requisition_id
            self.refresh_requisitions()
            iid = f"req-{requisition_id}"
            if hasattr(self, "requisition_tree") and self.requisition_tree.exists(iid):
                self.requisition_tree.selection_set(iid)
                self.requisition_tree.focus(iid)
                self.requisition_tree.see(iid)
                self.load_selected_requisition(silent=True)
            messagebox.showinfo(APP_NAME, f"Requisicion actualizada a estatus: {status}.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo actualizar la requisicion:\n{exc}")

    def authorize_selected_requisition(self) -> None:
        self.change_selected_requisition_status("Autorizada")

    def mark_selected_requisition_supplied(self) -> None:
        self.change_selected_requisition_status(
            "Surtida",
            "Se marcara la requisicion como Surtida.\n\nDeseas continuar?",
        )

    def cancel_selected_requisition_status(self) -> None:
        self.change_selected_requisition_status(
            "Cancelada",
            "Se marcara la requisicion como Cancelada.\n\nDeseas continuar?",
        )

    def load_selected_requisition(self, silent: bool = False) -> None:
        requisition_id = self._selected_record_id(self.requisition_tree, "req-")
        if not requisition_id:
            if not silent:
                messagebox.showwarning(APP_NAME, "Selecciona una requisicion.")
            return
        row = self.repo.requisition_by_id(requisition_id)
        if not row:
            return
        self.selected_requisition_id = requisition_id
        for key in self.requisition_vars:
            self.requisition_vars[key].set(str(row[key] or ""))
        self.selected_requisition_item_id = None
        self.new_requisition_item()
        self.refresh_requisition_items()

    def delete_selected_requisition(self) -> None:
        if not self.require_role("Administrador"):
            return
        requisition_id = self.selected_requisition_id or self._selected_record_id(self.requisition_tree, "req-")
        if not requisition_id:
            messagebox.showwarning(APP_NAME, "Selecciona una requisicion para eliminar.")
            return
        row = self.repo.requisition_by_id(requisition_id)
        if not row:
            return
        if not messagebox.askyesno(APP_NAME, f"Se eliminara la requisicion {row['folio']} y sus partidas.\n\nDeseas continuar?"):
            return
        try:
            self.repo.delete_requisition(requisition_id)
            self.new_requisition()
            self.refresh_requisitions()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def new_requisition_item(self) -> None:
        self.selected_requisition_item_id = None
        if hasattr(self, "requisition_item_tree"):
            self.requisition_item_tree.selection_remove(self.requisition_item_tree.selection())
        self.requisition_item_vars["quantity"].set("1")
        self.requisition_item_vars["unit"].set("PZA")
        self.requisition_item_vars["part_number"].set("")
        self.requisition_item_vars["description"].set("")
        self.update_requisition_item_inventory_preview()

    def update_requisition_item_inventory_preview(self) -> None:
        if not hasattr(self, "requisition_item_inventory_var") or not hasattr(self, "requisition_item_vars"):
            return
        part_number = self.requisition_item_vars["part_number"].get()
        try:
            existence = self.repo.filter_inventory_quantity_for_part(part_number)
        except Exception:
            existence = 0
        self.requisition_item_inventory_var.set(f"Existencia almacen: {existence:g}")

    def requisition_item_data_from_form(self) -> dict:
        return {key: var.get() for key, var in self.requisition_item_vars.items()}

    def requisition_item_form_has_data(self) -> bool:
        data = self.requisition_item_data_from_form()
        return bool(data["description"].strip() or data["part_number"].strip())

    def save_requisition_item(self, show_message: bool = True, clear_after_insert: bool = True) -> int | None:
        data = self.requisition_item_data_from_form()
        if not data["description"].strip() and not data["part_number"].strip():
            if show_message:
                messagebox.showwarning(APP_NAME, "Captura descripcion o numero de parte para la partida.")
            return None
        requisition_id = self.selected_requisition_id or self._selected_record_id(self.requisition_tree, "req-")
        if not requisition_id:
            requisition_id = self.save_requisition(show_message=False, refresh=False)
        else:
            self.selected_requisition_id = requisition_id
            self.repo.update_requisition(requisition_id, self.requisition_data_from_form())
        if not requisition_id:
            return None
        try:
            was_new = self.selected_requisition_item_id is None
            if self.selected_requisition_item_id:
                self.repo.update_requisition_item(self.selected_requisition_item_id, data)
                item_id = self.selected_requisition_item_id
            else:
                item_id = self.repo.save_requisition_item(requisition_id, data)
                self.selected_requisition_item_id = item_id
            self.refresh_requisitions()
            if clear_after_insert and was_new:
                self.new_requisition_item()
            if show_message:
                messagebox.showinfo(APP_NAME, "Partida guardada.")
            return item_id
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return None

    def load_selected_requisition_item(self, silent: bool = False) -> None:
        item_id = self._selected_record_id(self.requisition_item_tree, "reqitem-")
        if not item_id:
            if not silent:
                messagebox.showwarning(APP_NAME, "Selecciona una partida.")
            return
        row = self.repo.requisition_item_by_id(item_id)
        if not row:
            return
        self.selected_requisition_item_id = item_id
        self.requisition_item_vars["quantity"].set(f"{row['quantity']:g}")
        self.requisition_item_vars["unit"].set(row["unit"])
        self.requisition_item_vars["part_number"].set(row["part_number"])
        self.requisition_item_vars["description"].set(row["description"])
        self.update_requisition_item_inventory_preview()

    def delete_selected_requisition_item(self) -> None:
        if not self.require_role("Administrador"):
            return
        item_id = self.selected_requisition_item_id or self._selected_record_id(self.requisition_item_tree, "reqitem-")
        if not item_id:
            messagebox.showwarning(APP_NAME, "Selecciona una partida para eliminar.")
            return
        row = self.repo.requisition_item_by_id(item_id)
        if not row:
            return
        if not messagebox.askyesno(APP_NAME, f"Se eliminara la partida:\n{row['description']}\n\nDeseas continuar?"):
            return
        try:
            self.repo.delete_requisition_item(item_id)
            self.selected_requisition_item_id = None
            self.new_requisition_item()
            self.refresh_requisition_items()
            self.refresh_requisitions()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def import_requisition_excel_dialog(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecciona archivo modelo de requisiciones",
            filetypes=[("Excel habilitado para macros", "*.xlsm"), ("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")],
            initialfile=DEFAULT_REQUISITION_TEMPLATE if Path(DEFAULT_REQUISITION_TEMPLATE).exists() else "",
        )
        if not path:
            return
        try:
            result = self.repo.import_requisitions_excel(Path(path))
            self.refresh_requisitions()
            messagebox.showinfo(
                APP_NAME,
                f"Importacion terminada.\nRequisiciones importadas: {result['imported']}\nOmitidas por folio existente: {result['skipped']}",
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def current_requisition_row(self):
        requisition_id = self.selected_requisition_id or self._selected_record_id(self.requisition_tree, "req-")
        if not requisition_id:
            messagebox.showwarning(APP_NAME, "Selecciona o guarda una requisicion.")
            return None
        row = self.repo.requisition_by_id(requisition_id)
        if not row:
            messagebox.showwarning(APP_NAME, "No se encontro la requisicion seleccionada.")
            return None
        return row

    def save_requisition_for_output(self) -> int | None:
        requisition_id = self.selected_requisition_id or self._selected_record_id(self.requisition_tree, "req-")
        if requisition_id:
            self.selected_requisition_id = requisition_id
            self.repo.update_requisition(requisition_id, self.requisition_data_from_form())
            return requisition_id
        return self.save_requisition(show_message=False, refresh=False)

    def save_pending_requisition_item_for_output(self) -> None:
        if self.requisition_item_form_has_data():
            self.save_requisition_item(show_message=False, clear_after_insert=True)

    def export_requisition_pdf_to_folder(self) -> Path | None:
        requisition_id = self.save_requisition_for_output()
        if not requisition_id:
            return None
        self.save_pending_requisition_item_for_output()
        row = self.repo.requisition_by_id(requisition_id)
        if not row:
            return None
        items = self.repo.requisition_items(row["id"])
        if not items:
            messagebox.showwarning(APP_NAME, "Agrega al menos una partida antes de generar PDF.")
            return None
        path = requisition_file_path(row, "pdf")
        try:
            export_requisition_pdf(self.repo, row, items, path)
            messagebox.showinfo(APP_NAME, f"Requisicion PDF guardada:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar PDF:\n{exc}")
            return None

    def export_requisition_excel_to_folder(self) -> Path | None:
        requisition_id = self.save_requisition_for_output()
        if not requisition_id:
            return None
        self.save_pending_requisition_item_for_output()
        row = self.repo.requisition_by_id(requisition_id)
        if not row:
            return None
        items = self.repo.requisition_items(row["id"])
        if not items:
            messagebox.showwarning(APP_NAME, "Agrega al menos una partida antes de generar Excel.")
            return None
        path = requisition_file_path(row, "xlsx")
        try:
            export_requisition_excel(self.repo, row, items, path)
            messagebox.showinfo(APP_NAME, f"Requisicion Excel guardada:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar Excel:\n{exc}")
            return None

    def export_requisition_files_to_folder(self) -> None:
        requisition_id = self.save_requisition_for_output()
        if not requisition_id:
            return
        self.save_pending_requisition_item_for_output()
        row = self.repo.requisition_by_id(requisition_id)
        if not row:
            return
        items = self.repo.requisition_items(row["id"])
        if not items:
            messagebox.showwarning(APP_NAME, "Agrega al menos una partida antes de generar archivos.")
            return
        pdf_path = requisition_file_path(row, "pdf")
        excel_path = requisition_file_path(row, "xlsx")
        try:
            export_requisition_pdf(self.repo, row, items, pdf_path)
            export_requisition_excel(self.repo, row, items, excel_path)
            messagebox.showinfo(APP_NAME, f"Archivos guardados:\n{pdf_path}\n{excel_path}")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudieron generar los archivos:\n{exc}")

    def open_requisition_folder(self) -> None:
        folder = requisition_output_dir()
        try:
            os.startfile(str(folder))
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo abrir la carpeta:\n{folder}\n\n{exc}")

    def export_work_order_pdf_dialog(self) -> None:
        work_order_id = self.save_work_order(show_message=False)
        if not work_order_id:
            return
        row = self.repo.work_order_by_id(work_order_id)
        initial = f"Orden_Trabajo_{row['order_number']}.pdf"
        path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")], initialfile=initial)
        if path:
            export_work_order_pdf(self.repo, row, Path(path))
            messagebox.showinfo(APP_NAME, f"Orden de trabajo PDF generada:\n{path}")

    def current_saved_work_order_row(self):
        work_order_id = self.save_work_order(show_message=False)
        if not work_order_id:
            return None
        return self.repo.work_order_by_id(work_order_id)

    def export_work_order_pdf_to_folder(self, show_message: bool = True) -> Path | None:
        row = self.current_saved_work_order_row()
        if not row:
            return None
        path = work_order_file_path(row, "pdf")
        try:
            export_work_order_pdf(self.repo, row, path)
            if show_message:
                messagebox.showinfo(APP_NAME, f"PDF guardado en carpeta:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo guardar el PDF:\n{exc}")
            return None

    def export_work_order_excel_to_folder(self, show_message: bool = True) -> Path | None:
        row = self.current_saved_work_order_row()
        if not row:
            return None
        path = work_order_file_path(row, "xlsx")
        try:
            export_work_order_excel(self.repo, row, path)
            if show_message:
                messagebox.showinfo(APP_NAME, f"Excel guardado en carpeta:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo guardar el Excel:\n{exc}")
            return None

    def export_work_order_files_to_folder(self) -> None:
        row = self.current_saved_work_order_row()
        if not row:
            return
        pdf_path = work_order_file_path(row, "pdf")
        excel_path = work_order_file_path(row, "xlsx")
        try:
            export_work_order_pdf(self.repo, row, pdf_path)
            export_work_order_excel(self.repo, row, excel_path)
            messagebox.showinfo(
                APP_NAME,
                "Archivos guardados:\n"
                f"{pdf_path}\n"
                f"{excel_path}",
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudieron guardar los archivos:\n{exc}")

    def open_work_order_folder(self) -> None:
        folder = work_order_output_dir()
        try:
            os.startfile(str(folder))
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo abrir la carpeta:\n{folder}\n\n{exc}")

    def print_work_order(self) -> None:
        work_order_id = self.save_work_order(show_message=False)
        if not work_order_id:
            return
        row = self.repo.work_order_by_id(work_order_id)
        path = app_dir() / f"Orden_Trabajo_{row['order_number']}.pdf"
        try:
            export_work_order_pdf(self.repo, row, path)
            os.startfile(str(path), "print")
            messagebox.showinfo(APP_NAME, "Orden enviada a la impresora predeterminada.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo imprimir la orden.\nPDF generado: {path}\n\n{exc}")

    def select_tire_from_tree(self) -> None:
        selected = self.tire_tree.selection()
        if not selected:
            return
        tire_id = int(selected[0])
        for label, mapped_id in self.tire_map.items():
            if mapped_id == tire_id:
                self.tire_event_vars["tire"].set(label)
                break
        rows = [row for row in self.repo.tire_rows("Todas") if row.id == tire_id]
        if rows:
            row = rows[0]
            self.tire_event_vars["equipment"].set(next((k for k, v in self.tire_equipment_map.items() if k.startswith(row.equipment_code + " -")), ""))
            self.tire_event_vars["position"].set(row.position)
            self.tire_event_vars["meter"].set(f"{row.current_meter:.1f}")
            self.tire_event_vars["tread_mm"].set(f"{row.tread_current:.1f}")
            self.tire_event_vars["pressure_psi"].set(f"{row.pressure_current:.0f}")
            if hasattr(self, "tire_ppt_equipment") and row.equipment_code:
                selected_equipment = next((k for k in self.tire_equipment_map if k.startswith(row.equipment_code + " -")), "")
                if selected_equipment:
                    self.tire_ppt_equipment.set(selected_equipment)
        self.refresh_tire_events()

    def refresh_kpi_format(self) -> None:
        if not hasattr(self, "kpi_canvas"):
            return
        try:
            group = self.kpi_format_group.get()
            if group == KPI_FORMAT_OIL_GROUP:
                start = self.kpi_format_start.get()
                end = self.kpi_format_end.get()
                month_name, year = kpi_format_month_name_year(start)
                image = build_oil_report_image(self.repo, start, end, month_name, year, (1360, 1020))
                self.draw_kpi_image_canvas(image)
                return
            if group == KPI_FORMAT_TIRE_GROUP:
                month_name, year = kpi_format_month_name_year(self.kpi_format_start.get())
                image = build_tire_kpi_format_image(self.repo, (760, 1020), month_name, year)
                self.draw_kpi_image_canvas(image)
                return
            report = self.repo.kpi_report(group, self.kpi_format_start.get(), self.kpi_format_end.get())
            self.draw_kpi_canvas(report)
        except Exception as exc:
            self.kpi_canvas.delete("all")
            self.kpi_canvas.create_text(24, 24, anchor="nw", text=f"No se pudo calcular el KPI: {exc}", fill="#b00020")

    def draw_kpi_image_canvas(self, image: Image.Image) -> None:
        canvas = self.kpi_canvas
        canvas.delete("all")
        image_width, image_height = image.size
        width = max(1360, image_width)
        height = max(760, image_height)
        canvas.configure(scrollregion=(0, 0, width, height))
        canvas.create_rectangle(0, 0, width, height, fill="#eeeeee", outline="")
        self.kpi_format_preview_image = ImageTk.PhotoImage(image)
        canvas.create_image((width - image_width) // 2, 0, anchor="nw", image=self.kpi_format_preview_image)

    def draw_kpi_canvas(self, report: dict) -> None:
        canvas = self.kpi_canvas
        canvas.delete("all")
        width, height = 1360, 760
        canvas.configure(scrollregion=(0, 0, width, height))
        teal = MGA_TEAL
        teal_dark = "#006f70"
        red = MGA_RED
        grey = "#6b6f76"
        totals = report["totals"]
        rows: list[KpiEquipmentRow] = report["rows"]
        target_availability = parse_float(self.repo.setting("META_DISPONIBILIDAD", "85"), 85) or 85
        target_utilization = parse_float(self.repo.setting("META_UTILIZACION", "75"), 75) or 75
        target_tmef = parse_float(self.repo.setting("META_TMEF", "8"), 8) or 8
        target_tmpr = parse_float(self.repo.setting("META_TMPR", "4"), 4) or 4

        canvas.create_rectangle(0, 0, width, height, fill="#eeeeee", outline="")
        canvas.create_text(width / 2, 24, text=report["group"], font=("Segoe UI", 18, "bold"), fill="#3d3d3d")
        canvas.create_text(18, 18, text="MGA", font=("Segoe UI", 9, "bold"), anchor="nw", fill="#111")
        canvas.create_text(width - 36, 22, text="↻", font=("Segoe UI", 20, "bold"), fill="#5d97c7")

        canvas.create_rectangle(0, 0, width, 40, fill="white", outline="#e0e0e0")
        canvas.create_text(width / 2, 22, text=report["group"], font=("Segoe UI", 18, "bold"), fill=MGA_BLUE)
        canvas.create_text(18, 18, text="MGA", font=("Segoe UI", 11, "bold"), anchor="w", fill=MGA_BLUE)
        canvas.create_rectangle(17, 30, 72, 34, fill=MGA_RED, outline="")
        canvas.create_text(width - 36, 22, text="R", font=("Segoe UI", 16, "bold"), fill=MGA_BLUE)

        self._draw_metric_card(canvas, 0, 38, 200, 130, "% Disponibilidad", totals["availability"], "%", teal, grey, f"Meta {target_availability:.1f}%")
        self._draw_metric_card(canvas, 200, 38, 200, 130, "Meta", target_availability, "%", teal, grey, f"{totals['availability'] - target_availability:+.1f}%")
        self._draw_metric_card(canvas, 0, 168, 200, 130, "% Utilizacion", totals["utilization"], "%", red, grey, f"Meta {target_utilization:.1f}%")
        self._draw_metric_card(canvas, 200, 168, 200, 130, "Meta", target_utilization, "%", red, grey, f"{totals['utilization'] - target_utilization:+.1f}%")
        self._draw_metric_card(canvas, 1010, 38, 190, 130, "TMEF", totals["tmef"], " hrs", teal, grey, f"Meta {target_tmef:.1f} h")
        self._draw_metric_card(canvas, 1200, 38, 160, 130, "Meta", target_tmef, " hrs", "#c00000", grey, f"{totals['tmef'] - target_tmef:+.1f} h")
        self._draw_metric_card(canvas, 1010, 168, 190, 130, "TMPR", totals["tmpr"], " hrs", red, grey, f"Meta {target_tmpr:.1f} h")
        self._draw_metric_card(canvas, 1200, 168, 160, 130, "Meta", target_tmpr, " hrs", "#c00000", grey, f"{target_tmpr - totals['tmpr']:+.1f} h")

        chart_x, chart_y, chart_w, chart_h = 430, 68, 560, 310
        canvas.create_rectangle(chart_x - 26, chart_y - 30, chart_x + chart_w + 26, chart_y + chart_h + 32, fill="white", outline="")
        canvas.create_text(chart_x - 22, chart_y - 18, text="KPI", anchor="w", font=("Segoe UI", 8), fill="#222")
        tab_w = chart_w / 4
        for idx, label in enumerate(["% Disponibilidad", "% Utilizacion", "TMEF", "TMPR"]):
            x = chart_x - 16 + (tab_w * idx)
            fill = teal if idx in (0, 2, 3) else "white"
            canvas.create_rectangle(x, chart_y, x + tab_w - 4, chart_y + 24, fill=fill, outline="black")
            canvas.create_text(x + 8, chart_y + 12, text=label, anchor="w", font=("Segoe UI", 8), fill="#111")
        self._draw_availability_chart(canvas, chart_x, chart_y + 48, chart_w, chart_h - 60, rows, teal, teal_dark)

        table_x, table_y = 110, 500
        canvas.create_text(width / 2, table_y - 46, text="REPORTE SEMANAL DE INDICADORES", font=("Segoe UI", 10, "bold"))
        canvas.create_text(width / 2 - 150, table_y - 22, text="Dia Inicial:", font=("Segoe UI", 9, "bold"), fill=grey)
        canvas.create_rectangle(width / 2 - 90, table_y - 34, width / 2 - 10, table_y - 10, fill="white", outline="")
        canvas.create_text(width / 2 - 50, table_y - 22, text=str(report["start_day"]), font=("Segoe UI", 10, "bold"))
        canvas.create_text(width / 2 + 110, table_y - 22, text="Dia Final:", font=("Segoe UI", 9, "bold"), fill=grey)
        canvas.create_rectangle(width / 2 + 170, table_y - 34, width / 2 + 250, table_y - 10, fill="white", outline="")
        canvas.create_text(width / 2 + 210, table_y - 22, text=str(report["end_day"]), font=("Segoe UI", 10, "bold"))
        self._draw_kpi_table(canvas, table_x, table_y, rows, totals)

    def _draw_metric_card(self, canvas: tk.Canvas, x: int, y: int, w: int, h: int, title: str, value: float, suffix: str, bar_color: str, text_color: str, note: str = "") -> None:
        canvas.create_rectangle(x, y, x + w, y + h, fill="#f9f9f9", outline="#e0e0e0")
        if title:
            canvas.create_text(x + w / 2, y + 22, text=title, font=("Segoe UI", 12, "bold"), fill=text_color)
        canvas.create_text(x + w / 2, y + 60, text=f"{value:.1f}{suffix}", font=("Segoe UI", 22, "bold"), fill=text_color)
        bar_y = y + 88
        bar_w = max(min(value, 100), 3) / 100 * (w - 12)
        canvas.create_rectangle(x + 6, bar_y, x + 6 + bar_w, bar_y + 10, fill=bar_color, outline="")
        canvas.create_text(x + 8, y + h - 18, text="vs Meta", anchor="w", font=("Segoe UI", 7), fill=text_color)
        canvas.create_text(x + w / 2, y + h - 18, text=note, font=("Segoe UI", 9, "bold"), fill=text_color)

    def _draw_availability_chart(self, canvas: tk.Canvas, x: int, y: int, w: int, h: int, rows: list[KpiEquipmentRow], teal: str, teal_dark: str) -> None:
        canvas.create_line(x, y + h, x + w, y + h, fill="#e6e6e6")
        for val in (0, 20, 40, 60, 80, 100):
            gy = y + h - (val / 120 * h)
            canvas.create_line(x, gy, x + w, gy, fill="#eeeeee")
            canvas.create_text(x - 8, gy, text=str(val), anchor="e", font=("Segoe UI", 7), fill="#555")
        for val in (75, 100):
            gy = y + h - (val / 120 * h)
            canvas.create_line(x, gy, x + w, gy, dash=(4, 4), fill="#777")
        chart_rows = rows[:7] if rows else []
        if not chart_rows:
            canvas.create_text(x + w / 2, y + h / 2, text="Sin capturas para el periodo", font=("Segoe UI", 12), fill="#777")
            return
        gap = w / len(chart_rows)
        bar_w = min(44, gap * 0.55)
        for idx, row in enumerate(chart_rows):
            cx = x + gap * idx + gap / 2
            bar_h = max(min(row.availability, 120), 0) / 120 * h
            canvas.create_rectangle(cx - bar_w / 2, y + h - bar_h, cx + bar_w / 2, y + h, fill=teal, outline=teal_dark)
            canvas.create_text(cx, y + h - bar_h - 10, text=f"{row.availability:.1f}", font=("Segoe UI", 8), fill="#333")
            canvas.create_text(cx, y + h - 8, text="0", angle=90, font=("Segoe UI", 9, "bold"), fill="#777")
            canvas.create_text(cx, y + h + 16, text=row.code, font=("Segoe UI", 7), fill="#444")

    def _draw_kpi_table(self, canvas: tk.Canvas, x: int, y: int, rows: list[KpiEquipmentRow], totals: dict) -> None:
        headers = ["# Eco", "Equipo", "Hrs Periodo", "Hrs MP", "Hrs MC", "Hrs Trab", "# Paradas", "% Disp", "% Util", "TMEF", "TMPR", "Confiabilidad", "Estatus"]
        widths = [70, 230, 85, 80, 80, 80, 85, 80, 80, 80, 80, 120, 170]
        row_h = 24
        total_w = sum(widths)
        canvas.create_rectangle(x, y, x + total_w, y + row_h, fill="white", outline="black")
        cx = x
        for head, w in zip(headers, widths):
            canvas.create_rectangle(cx, y, cx + w, y + row_h, outline="black", fill="white")
            canvas.create_text(cx + w / 2, y + row_h / 2, text=head, font=("Segoe UI", 8, "bold"), fill="#666")
            cx += w
        display_rows = rows[:8]
        for idx, row in enumerate(display_rows):
            yy = y + row_h * (idx + 1)
            fill = "#f8f8f8" if idx % 2 == 0 else "#eeeeee"
            values = [
                row.code,
                row.description,
                f"{row.period_hours:.1f}",
                f"{row.mp_hours:.1f}",
                f"{row.mc_hours:.1f}",
                f"{row.worked_hours:.1f}",
                f"{row.stops}",
                f"{row.availability:.1f} %",
                f"{row.utilization:.1f} %",
                f"{row.tmef:.1f}",
                f"{row.tmpr:.1f}",
                f"{row.reliability:.0f}%",
                row.status,
            ]
            self._draw_table_row(canvas, x, yy, widths, values, fill, data_row=True)
        yy = y + row_h * (len(display_rows) + 1)
        total_values = [
            "",
            "Total " + str(len(rows)) + " equipos",
            f"{totals['period']:.1f}",
            f"{totals['mp']:.1f}",
            f"{totals['mc']:.1f}",
            f"{totals['worked']:.1f}",
            f"{totals['stops']}",
            f"{totals['availability']:.1f} %",
            f"{totals['utilization']:.1f} %",
            f"{totals['tmef']:.1f}",
            f"{totals['tmpr']:.1f}",
            f"{totals['reliability']:.0f}%",
            "",
        ]
        self._draw_table_row(canvas, x, yy, widths, total_values, "#d9d9d9", data_row=True, bold=True)

    def _draw_table_row(self, canvas: tk.Canvas, x: int, y: int, widths: list[int], values: list[str], fill: str, data_row: bool = False, bold: bool = False) -> None:
        cx = x
        font = ("Segoe UI", 8, "bold" if bold else "normal")
        for idx, (value, w) in enumerate(zip(values, widths)):
            cell_fill = fill
            if idx == 11 and data_row and value:
                cell_fill = "#ffd966" if not bold else "#d07418"
            canvas.create_rectangle(cx, y, cx + w, y + 24, fill=cell_fill, outline="black")
            color = "#555"
            if idx == 7:
                color = "#009c9a"
            elif idx == 8:
                color = "#d36b73"
            elif idx == 12 and value:
                color = "#009c9a" if "NO" not in value.upper() else "#d36b73"
            canvas.create_text(cx + w / 2, y + 12, text=value, font=font, fill=color, width=w - 8)
            cx += w

    def _selected_record_id(self, tree: ttk.Treeview, prefix: str) -> int | None:
        selected = tree.selection()
        if not selected:
            return None
        item_id = selected[0]
        if not item_id.startswith(prefix):
            return None
        try:
            return int(item_id.removeprefix(prefix))
        except ValueError:
            return None

    def _edit_dialog(self, title: str, fields: list[dict]) -> dict | None:
        dialog = tk.Toplevel(self)
        dialog.title(title)
        dialog.transient(self)
        dialog.grab_set()
        dialog.resizable(True, True)
        dialog.configure(bg=MGA_BG)

        outer = ttk.Frame(dialog, padding=12)
        outer.pack(fill=BOTH, expand=True)
        body = ttk.Frame(outer)
        body.pack(fill=BOTH, expand=True)

        widgets = {}
        compact = len(fields) > 14
        rows_per_column = (len(fields) + 1) // 2 if compact else len(fields)
        entry_width = 30 if compact else 58
        combo_width = 28 if compact else 55
        text_width = 30 if compact else 58
        for field_idx, field in enumerate(fields):
            row_idx = field_idx % rows_per_column
            col_offset = (field_idx // rows_per_column) * 2
            ttk.Label(body, text=field["label"]).grid(row=row_idx, column=col_offset, sticky=W, padx=(0, 8), pady=4)
            value = "" if field.get("value") is None else str(field.get("value"))
            if field.get("multiline"):
                widget = tk.Text(body, width=text_width, height=4 if compact else 5)
                widget.insert("1.0", value)
            elif field.get("values"):
                widget = ttk.Combobox(body, values=field["values"], width=combo_width)
                widget.set(value)
            else:
                widget = ttk.Entry(body, width=entry_width)
                widget.insert(0, value)
            widget.grid(row=row_idx, column=col_offset + 1, sticky="ew", padx=(0, 14 if compact and col_offset == 0 else 0), pady=4)
            widgets[field["key"]] = widget
        result = {"value": None}

        def save() -> None:
            data = {}
            for field in fields:
                widget = widgets[field["key"]]
                data[field["key"]] = widget.get("1.0", END).strip() if field.get("multiline") else widget.get().strip()
            result["value"] = data
            dialog.destroy()

        buttons = ttk.Frame(outer)
        buttons.pack(fill=X, pady=(10, 0))
        ttk.Button(buttons, text="Cancelar", command=dialog.destroy).pack(side=RIGHT, padx=(8, 0))
        ttk.Button(buttons, text="Guardar", command=save).pack(side=RIGHT)
        body.columnconfigure(1, weight=1)
        if compact:
            body.columnconfigure(3, weight=1)
        dialog.update_idletasks()
        screen_w = dialog.winfo_screenwidth()
        screen_h = dialog.winfo_screenheight()
        min_w = 760 if compact else 620
        min_h = 430 if compact else 360
        req_w = min(max(dialog.winfo_reqwidth(), min_w), screen_w - 80)
        req_h = min(max(dialog.winfo_reqheight(), min_h), screen_h - 130)
        pos_x = max((screen_w - req_w) // 2, 20)
        pos_y = max((screen_h - req_h) // 2, 20)
        dialog.geometry(f"{int(req_w)}x{int(req_h)}+{int(pos_x)}+{int(pos_y)}")
        dialog.minsize(720 if compact else 540, 360)
        dialog.bind("<Escape>", lambda _e: dialog.destroy())
        dialog.wait_window()
        return result["value"]

    def edit_selected_equipment(self) -> None:
        equipment_id = self._selected_record_id(self.equipment_tree, "eq-")
        if not equipment_id:
            messagebox.showwarning(APP_NAME, "Selecciona un equipo para editar.")
            return
        row = self.repo.equipment_by_id(equipment_id)
        if not row:
            return
        data = self._edit_dialog(
            "Editar equipo",
            [
                {"label": "No. economico", "key": "code", "value": row["code"]},
                {"label": "Descripcion", "key": "description", "value": row["description"]},
                {"label": "Familia", "key": "family", "value": row["family"]},
                {"label": "Estatus", "key": "status", "value": row["status"], "values": ["DISPONIBLE", "NO DISPONIBLE", "STAND BY", "Disponible", "No Disponible", "Stand By"]},
            ],
        )
        if not data:
            return
        try:
            new_code = data["code"].strip().upper()
            existing = self.repo.equipment_by_code(new_code)
            if existing and existing["id"] != equipment_id:
                confirmed = messagebox.askyesno(
                    APP_NAME,
                    f"Ya existe un equipo con el numero economico {new_code}.\n\n"
                    f"Equipo existente: {existing['code']} - {existing['description']}\n"
                    f"Equipo seleccionado: {row['code']} - {row['description']}\n\n"
                    "Quieres fusionar el equipo seleccionado dentro del equipo existente?\n"
                    "Se conserva el historial y se elimina el duplicado.",
                )
                if not confirmed:
                    return
                self.repo.merge_equipment(equipment_id, existing["id"], data)
            else:
                self.repo.update_equipment(equipment_id, new_code, data["description"], data["family"], data["status"])
            self.refresh_all()
            messagebox.showinfo(APP_NAME, "Equipo actualizado.")
        except sqlite3.IntegrityError:
            messagebox.showerror(APP_NAME, "Ese numero economico ya existe. Usa otro codigo o confirma la fusion del duplicado.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def delete_selected_equipment(self) -> None:
        if not self.require_role("Administrador"):
            return
        equipment_id = self._selected_record_id(self.equipment_tree, "eq-")
        if not equipment_id:
            messagebox.showwarning(APP_NAME, "Selecciona un equipo para eliminar.")
            return
        row = self.repo.equipment_by_id(equipment_id)
        if not row:
            return
        confirmed = messagebox.askyesno(
            APP_NAME,
            "Se quitara este equipo de las listas de captura y preventivos.\n"
            "El historial ya registrado se conserva.\n\n"
            f"Equipo: {row['code']} - {row['description']}\n\n"
            "Deseas continuar?",
        )
        if not confirmed:
            return
        try:
            self.repo.delete_equipment(equipment_id)
            self.refresh_all()
            messagebox.showinfo(APP_NAME, "Equipo eliminado de la lista.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def edit_selected_service_component(self) -> None:
        self._edit_component_from_tree(self.service_tree, "svccomp-")

    def edit_selected_summary_component(self) -> None:
        self._edit_component_from_tree(self.bitacora_summary_tree, "sumcomp-")

    def _edit_component_from_tree(self, tree: ttk.Treeview, prefix: str) -> None:
        component_id = self._selected_record_id(tree, prefix)
        if not component_id:
            messagebox.showwarning(APP_NAME, "Selecciona un componente para editar.")
            return
        row = self.repo.component_by_id(component_id)
        if not row:
            return
        data = self._edit_dialog(
            "Editar componente",
            [
                {"label": "Equipo", "key": "equipment", "value": f"{row['equipment_code']} - {row['equipment_description']}"},
                {"label": "Componente", "key": "name", "value": row["name"]},
                {"label": "Tipo horometro", "key": "meter_type", "value": meter_type_label(row["meter_type"], row["name"]), "values": [item for item in self.repo.service_meter_types() if item != "Todos"]},
                {"label": "Horometro actual", "key": "current_meter", "value": row["current_meter"]},
                {"label": "Ultimo servicio", "key": "last_service_meter", "value": row["last_service_meter"]},
                {"label": "Intervalo PM", "key": "service_interval", "value": row["service_interval"]},
                {"label": "Promedio diario", "key": "daily_average", "value": row["daily_average"]},
            ],
        )
        if not data:
            return
        try:
            self.repo.update_component(
                component_id,
                data["name"],
                data["meter_type"],
                parse_float(data["current_meter"], 0) or 0,
                parse_float(data["last_service_meter"], 0) or 0,
                parse_float(data["service_interval"], 250) or 250,
                parse_float(data["daily_average"], 8) or 8,
            )
            self.refresh_all()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def edit_selected_dashboard_capture(self) -> None:
        self._edit_capture_from_tree(self.capture_tree, "dashcap-")

    def edit_selected_bitacora_capture(self) -> None:
        self._edit_capture_from_tree(self.bitacora_tree, "bitcap-")

    def show_selected_bitacora_evidence(self) -> None:
        self._show_capture_evidence_from_tree(self.bitacora_tree, "bitcap-")

    def show_selected_history_evidence(self) -> None:
        self._show_capture_evidence_from_tree(self.history_capture_tree, "histcap-")

    def delete_selected_dashboard_capture(self) -> None:
        self._delete_capture_from_tree(self.capture_tree, "dashcap-")

    def delete_selected_bitacora_capture(self) -> None:
        self._delete_capture_from_tree(self.bitacora_tree, "bitcap-")

    def _delete_capture_from_tree(self, tree: ttk.Treeview, prefix: str) -> None:
        if not self.require_role("Administrador"):
            return
        capture_id = self._selected_record_id(tree, prefix)
        if not capture_id:
            messagebox.showwarning(APP_NAME, "Selecciona la captura que quieres eliminar.")
            return
        row = self.repo.capture_by_id(capture_id)
        if not row:
            messagebox.showwarning(APP_NAME, "No se encontro la captura seleccionada.")
            return
        detail = (
            f"Fecha: {row['work_date']}\n"
            f"Equipo: {row['code']} - {row['description']}\n"
            f"Componente: {row['component'] or ''}\n"
            f"HF: {row['hf'] if row['hf'] is not None else ''}\n"
            f"Observaciones: {row['observations'] or ''}"
        )
        confirmed = messagebox.askyesno(
            APP_NAME,
            "Se eliminara definitivamente esta captura.\n\n"
            f"{detail}\n\n"
            "Deseas continuar?",
        )
        if not confirmed:
            return
        try:
            self.repo.delete_capture(capture_id)
            self.refresh_all()
            messagebox.showinfo(APP_NAME, "Captura eliminada.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def _show_capture_evidence_from_tree(self, tree: ttk.Treeview, prefix: str) -> None:
        capture_id = self._selected_record_id(tree, prefix)
        if not capture_id:
            messagebox.showwarning(APP_NAME, "Selecciona una captura para ver sus fotos.")
            return
        self.show_capture_evidence(capture_id)

    def show_capture_evidence(self, capture_id: int) -> None:
        rows = self.repo.capture_evidence_rows(capture_id)
        if not rows:
            messagebox.showinfo(APP_NAME, "La captura seleccionada no tiene evidencias fotograficas.")
            return
        win = tk.Toplevel(self)
        win.title(f"Evidencias captura {capture_id}")
        win.geometry("860x560")
        win.configure(bg=MGA_BG)
        win.transient(self)
        win.thumbnail_refs = []

        toolbar = ttk.Frame(win, padding=(12, 10))
        toolbar.pack(fill=X)
        ttk.Label(toolbar, text=f"Evidencias fotograficas: {len(rows)}", font=("Segoe UI", 11, "bold")).pack(side=LEFT)
        first_folder = Path(rows[0]["file_path"]).parent
        ttk.Button(toolbar, text="Abrir carpeta", style="Secondary.TButton", command=lambda: os.startfile(str(first_folder))).pack(side=RIGHT)

        canvas = tk.Canvas(win, bg=MGA_BG, bd=0, highlightthickness=0)
        scroll = ttk.Scrollbar(win, orient="vertical", command=canvas.yview)
        body = ttk.Frame(canvas, padding=12)
        body_id = canvas.create_window((0, 0), window=body, anchor="nw")
        canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side=LEFT, fill=BOTH, expand=True)
        scroll.pack(side=RIGHT, fill=Y)

        def sync_scroll(_event=None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfigure(body_id, width=canvas.winfo_width())

        body.bind("<Configure>", sync_scroll)
        canvas.bind("<Configure>", sync_scroll)

        for idx, row in enumerate(rows):
            path = Path(row["file_path"])
            card = ttk.Frame(body, style="Card.TFrame", padding=10)
            card.grid(row=idx // 2, column=idx % 2, sticky="nsew", padx=6, pady=6)
            body.columnconfigure(idx % 2, weight=1)
            if path.exists():
                try:
                    image = Image.open(path)
                    image.thumbnail((220, 160), Image.LANCZOS)
                    thumb = ImageTk.PhotoImage(image)
                    win.thumbnail_refs.append(thumb)
                    tk.Label(card, image=thumb, bg=MGA_SURFACE, bd=0).pack(anchor=W)
                except Exception:
                    ttk.Label(card, text="No se pudo previsualizar la imagen.", foreground=MGA_MUTED).pack(anchor=W)
            else:
                ttk.Label(card, text="Archivo no encontrado.", foreground=MGA_RED).pack(anchor=W)
            ttk.Label(card, text=path.name, font=("Segoe UI", 9, "bold"), wraplength=320).pack(anchor=W, pady=(8, 2))
            ttk.Label(card, text=row["captured_at"] or row["created_at"], foreground=MGA_MUTED).pack(anchor=W)
            actions = ttk.Frame(card)
            actions.pack(fill=X, pady=(8, 0))
            ttk.Button(
                actions,
                text="Abrir foto",
                style="Secondary.TButton",
                command=lambda p=path: os.startfile(str(p)) if p.exists() else None,
            ).pack(side=LEFT)

    def _edit_capture_from_tree(self, tree: ttk.Treeview, prefix: str) -> None:
        capture_id = self._selected_record_id(tree, prefix)
        if not capture_id:
            messagebox.showwarning(APP_NAME, "Selecciona una captura para editar.")
            return
        row = self.repo.capture_by_id(capture_id)
        if not row:
            return
        equipment_rows = self.repo.equipment()
        equipment_labels = [f"{item['code']} - {item['description']}" for item in equipment_rows]
        equipment_ids = {f"{item['code']} - {item['description']}": item["id"] for item in equipment_rows}
        component_rows = self.repo.components()
        component_labels = [""] + [f"{item['equipment_code']} - {item['name']}" for item in component_rows]
        component_ids = {"": None}
        component_ids.update({f"{item['equipment_code']} - {item['name']}": item["id"] for item in component_rows})
        selected_equipment = f"{row['code']} - {row['description']}"
        selected_component = f"{row['code']} - {row['component']}" if row["component"] else ""
        fields = [
            {"label": "Fecha", "key": "work_date", "value": row["work_date"]},
            {"label": "Turno", "key": "shift", "value": row["shift"], "values": CAPTURE_SHIFTS},
            {"label": "Equipo", "key": "equipment", "value": selected_equipment, "values": equipment_labels},
            {"label": "Componente", "key": "component", "value": selected_component, "values": component_labels},
            {"label": "HI", "key": "hi", "value": row["hi"]},
            {"label": "HF", "key": "hf", "value": row["hf"]},
            {"label": "Hrs trabajadas", "key": "worked_hours", "value": row["worked_hours"]},
            {"label": "Hrs MP", "key": "mp_hours", "value": row["mp_hours"]},
            {"label": "Hrs MC", "key": "mc_hours", "value": row["mc_hours"]},
            {"label": "Stand By", "key": "standby_hours", "value": row["standby_hours"]},
            {"label": "Paradas", "key": "stops", "value": row["stops"]},
            {"label": "Aceite total", "key": "oil_liters", "value": row["oil_liters"]},
        ]
        fields.extend({"label": label, "key": key, "value": row[key]} for label, key in OIL_FIELDS)
        fields.extend([
            {"label": "Estatus", "key": "status", "value": row["status"], "values": ["Disponible", "No Disponible", "Stand By"]},
            {"label": "Falla", "key": "fault", "value": row["fault"]},
            {"label": "Desgaste", "key": "wear", "value": row["wear"]},
            {"label": "Observaciones", "key": "observations", "value": row["observations"], "multiline": True},
        ])
        data = self._edit_dialog("Editar captura", fields)
        if not data:
            return
        try:
            if data["equipment"] not in equipment_ids:
                raise ValueError("Selecciona un equipo valido.")
            if data["component"] not in component_ids:
                raise ValueError("Selecciona un componente valido.")
            data["equipment_id"] = equipment_ids[data["equipment"]]
            data["component_id"] = component_ids[data["component"]]
            self.repo.update_capture(capture_id, data)
            self.refresh_all()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def edit_selected_tire(self) -> None:
        tire_id = self._selected_record_id(self.tire_tree, "")
        if not tire_id:
            messagebox.showwarning(APP_NAME, "Selecciona una llanta para editar.")
            return
        row = self.repo.tire_by_id(tire_id)
        if not row:
            return
        equipment_labels = [""] + list(self.tire_equipment_map.keys())
        selected_equipment = next((label for label, value in self.tire_equipment_map.items() if value == row["equipment_id"]), "")
        data = self._edit_dialog(
            "Editar llanta",
            [
                {"label": "Serie", "key": "tire_code", "value": row["tire_code"]},
                {"label": "Equipo", "key": "equipment", "value": selected_equipment, "values": equipment_labels},
                {"label": "Posicion", "key": "position", "value": row["position"], "values": ["DD", "DI", "TD", "TI", "EJE 1", "EJE 2", "REFACCION"]},
                {"label": "Marca", "key": "brand", "value": row["brand"]},
                {"label": "Modelo", "key": "model", "value": row["model"]},
                {"label": "Medida", "key": "size", "value": row["size"]},
                {"label": "Fecha montaje", "key": "install_date", "value": row["install_date"]},
                {"label": "Hor. montaje", "key": "install_meter", "value": row["install_meter"]},
                {"label": "Hor. actual", "key": "current_meter", "value": row["current_meter"]},
                {"label": "Vida objetivo h", "key": "target_life_hours", "value": row["target_life_hours"]},
                {"label": "Piso inicial mm", "key": "tread_initial", "value": row["tread_initial"]},
                {"label": "Piso actual mm", "key": "tread_current", "value": row["tread_current"]},
                {"label": "Presion PSI", "key": "pressure_current", "value": row["pressure_current"]},
                {"label": "Estatus", "key": "status", "value": row["status"], "values": ["Montada", "Almacen", "Reparacion", "Baja"]},
                {"label": "Notas", "key": "notes", "value": row["notes"]},
            ],
        )
        if not data:
            return
        try:
            if data["equipment"] and data["equipment"] not in self.tire_equipment_map:
                raise ValueError("Selecciona un equipo valido.")
            data["equipment_id"] = self.tire_equipment_map.get(data["equipment"])
            self.repo.update_tire(tire_id, data)
            self.refresh_tires()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def delete_selected_tire(self) -> None:
        if not self.require_role("Administrador"):
            return
        tire_id = self._selected_record_id(self.tire_tree, "")
        if not tire_id:
            messagebox.showwarning(APP_NAME, "Selecciona una llanta para eliminar.")
            return
        row = self.repo.tire_by_id(tire_id)
        if not row:
            messagebox.showwarning(APP_NAME, "No se encontro la llanta seleccionada.")
            return
        events_count = len(self.repo.tire_events(tire_id))
        confirmed = messagebox.askyesno(
            APP_NAME,
            "Se eliminara definitivamente la llanta seleccionada y su historial de movimientos.\n\n"
            f"Serie: {row['tire_code']}\n"
            f"Equipo: {row['equipment_code'] or 'SIN EQUIPO'}\n"
            f"Posicion: {row['position'] or ''}\n"
            f"Eventos ligados: {events_count}\n\n"
            "Deseas continuar?",
        )
        if not confirmed:
            return
        try:
            self.repo.delete_tire(tire_id)
            for key, var in self.tire_vars.items():
                if key in {"target_life_hours"}:
                    var.set("3000")
                elif key in {"install_meter", "current_meter", "tread_initial", "tread_current", "pressure_current"}:
                    var.set("0")
                elif key == "status":
                    var.set("Montada")
                else:
                    var.set("")
            self.tire_event_vars["tire"].set("")
            self.refresh_tires()
            messagebox.showinfo(APP_NAME, "Llanta eliminada.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo eliminar la llanta:\n{exc}")

    def edit_selected_tire_event(self) -> None:
        event_id = self._selected_record_id(self.tire_event_tree, "tireevent-")
        if not event_id:
            messagebox.showwarning(APP_NAME, "Selecciona un evento para editar.")
            return
        row = self.repo.tire_event_by_id(event_id)
        if not row:
            return
        tire_labels = list(self.tire_map.keys())
        selected_tire = next((label for label, value in self.tire_map.items() if value == row["tire_id"]), "")
        equipment_labels = [""] + list(self.tire_equipment_map.keys())
        selected_equipment = next((label for label, value in self.tire_equipment_map.items() if value == row["equipment_id"]), "")
        data = self._edit_dialog(
            "Editar evento de llanta",
            [
                {"label": "Llanta", "key": "tire", "value": selected_tire, "values": tire_labels},
                {"label": "Fecha", "key": "event_date", "value": row["event_date"]},
                {"label": "Evento", "key": "event_type", "value": row["event_type"], "values": ["Montaje", "Inspeccion", "Rotacion", "Reparacion", "Desmontaje", "Baja"]},
                {"label": "Equipo", "key": "equipment", "value": selected_equipment, "values": equipment_labels},
                {"label": "Posicion", "key": "position", "value": row["position"], "values": ["DD", "DI", "TD", "TI", "EJE 1", "EJE 2", "REFACCION"]},
                {"label": "Horometro", "key": "meter", "value": row["meter"]},
                {"label": "Piso mm", "key": "tread_mm", "value": row["tread_mm"]},
                {"label": "Presion PSI", "key": "pressure_psi", "value": row["pressure_psi"]},
                {"label": "Costo", "key": "cost", "value": row["cost"]},
                {"label": "Notas", "key": "notes", "value": row["notes"]},
            ],
        )
        if not data:
            return
        try:
            if data["tire"] not in self.tire_map:
                raise ValueError("Selecciona una llanta valida.")
            if data["equipment"] and data["equipment"] not in self.tire_equipment_map:
                raise ValueError("Selecciona un equipo valido.")
            data["tire_id"] = self.tire_map[data["tire"]]
            data["equipment_id"] = self.tire_equipment_map.get(data["equipment"])
            self.repo.update_tire_event(event_id, data)
            self.refresh_tires()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def delete_selected_tire_event(self) -> None:
        if not self.require_role("Administrador"):
            return
        event_id = self._selected_record_id(self.tire_event_tree, "tireevent-")
        if not event_id:
            messagebox.showwarning(APP_NAME, "Selecciona un evento para eliminar.")
            return
        row = self.repo.tire_event_by_id(event_id)
        if not row:
            messagebox.showwarning(APP_NAME, "No se encontro el evento seleccionado.")
            return
        confirmed = messagebox.askyesno(
            APP_NAME,
            "Se eliminara definitivamente este evento de la llanta.\n\n"
            f"Llanta: {row['tire_code']}\n"
            f"Fecha: {row['event_date']}\n"
            f"Evento: {row['event_type']}\n"
            f"Equipo: {row['equipment_code'] or 'SIN EQUIPO'}\n\n"
            "Deseas continuar?",
        )
        if not confirmed:
            return
        try:
            tire_id = int(row["tire_id"])
            self.repo.delete_tire_event(event_id)
            self.refresh_tires()
            for label, mapped_id in self.tire_map.items():
                if mapped_id == tire_id:
                    self.tire_event_vars["tire"].set(label)
                    break
            self.refresh_tire_events()
            messagebox.showinfo(APP_NAME, "Evento eliminado.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo eliminar el evento:\n{exc}")

    def validate_capture_before_save(self, data: dict) -> bool:
        if not parse_date(data.get("work_date")):
            messagebox.showwarning(APP_NAME, "Selecciona una fecha valida para la captura.")
            return False
        hi = parse_float(data.get("hi"))
        hf = parse_float(data.get("hf"))
        if hi is not None and hf is not None:
            if hf < hi:
                messagebox.showerror(APP_NAME, "HF no puede ser menor que HI. Revisa el horometro antes de guardar.")
                return False
            worked = max(hf - hi, 0)
            data["worked_hours"] = f"{worked:g}"
            if worked > 24 and not messagebox.askyesno(
                APP_NAME,
                f"Las horas trabajadas calculadas son {worked:g} h.\n\nDeseas guardar de todos modos?",
            ):
                return False
        equipment_id = int(data["equipment_id"]) if data.get("equipment_id") else None
        component_id = int(data["component_id"]) if data.get("component_id") else None
        if equipment_id:
            meter_error = self.repo.meter_progression_error(
                equipment_id,
                component_id,
                data.get("work_date") or today_iso(),
                data.get("hi"),
                data.get("hf"),
                data.get("shift"),
            )
            if meter_error:
                messagebox.showerror(APP_NAME, f"{meter_error}\n\nRevisa el horometro antes de guardar.")
                return False
            previous = self.repo.previous_horometer(equipment_id, component_id, data.get("work_date"), data.get("shift"))
            if previous is not None and hi is not None and hi > 0 and hi - previous > 72:
                if not messagebox.askyesno(
                    APP_NAME,
                    f"El HI capturado ({hi:g}) esta {hi - previous:g} h arriba del ultimo registro ({previous:g}).\n\nDeseas guardar de todos modos?",
                ):
                    return False
        for key in ("mp_hours", "mc_hours", "standby_hours", "stops", "oil_liters", *OIL_DB_COLUMNS):
            value = parse_float(data.get(key), 0)
            if value is None or value < 0:
                messagebox.showwarning(APP_NAME, f"Captura un valor numerico valido para {key}.")
                return False
        duplicate = self.repo.conn.execute(
            """
            SELECT id
            FROM capture
            WHERE work_date=? AND COALESCE(shift, 'General')=? AND equipment_id=? AND COALESCE(component_id, 0)=COALESCE(?, 0)
            LIMIT 1
            """,
            (parse_date(data.get("work_date")), normalize_capture_shift(data.get("shift")), data.get("equipment_id"), data.get("component_id")),
        ).fetchone()
        if duplicate and not messagebox.askyesno(
            APP_NAME,
            "Ya existe una captura para el mismo equipo, componente, fecha y turno.\n\nDeseas guardar otra captura de todos modos?",
        ):
            return False
        return True

    def save_capture(self) -> None:
        try:
            equipment_id = self.equipment_map[self.capture_vars["equipment"].get()]
            component_id = self.component_map.get(self.capture_vars["component"].get())
            data = {key: var.get() for key, var in self.capture_vars.items()}
            data["equipment_id"] = equipment_id
            data["component_id"] = component_id
            data["observations"] = self.observations.get("1.0", END)
            if not self.validate_capture_before_save(data):
                return
            self.repo.save_capture(data)
            self.observations.delete("1.0", END)
            for key in ("hi", "hf", "worked_hours", "fault", "wear"):
                self.capture_vars[key].set("")
            for key in ("oil_liters", *OIL_DB_COLUMNS):
                self.capture_vars[key].set("0")
            self.refresh_capture_date_combo()
            self.refresh_all()
            messagebox.showinfo(APP_NAME, "Captura guardada.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def save_equipment(self) -> None:
        try:
            equipment_id = self.repo.add_equipment(self.eq_code.get(), self.eq_desc.get(), self.eq_family.get())
            component_id = self.repo.add_component(
                equipment_id,
                self.eq_component.get(),
                interval=parse_float(self.eq_interval.get(), 250) or 250,
                meter_type=self.eq_meter_type.get(),
            )
            self.selected_catalog_equipment_id = equipment_id
            self.selected_catalog_component_id = component_id
            self.eq_code.set("")
            self.eq_desc.set("")
            self.refresh_all()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def save_tire(self) -> None:
        try:
            data = {key: var.get() for key, var in self.tire_vars.items()}
            equipment_label = self.tire_vars["equipment"].get()
            data["equipment_id"] = self.tire_equipment_map.get(equipment_label)
            tire_id = self.repo.save_tire(data)
            self.repo.save_tire_event(
                {
                    "tire_id": tire_id,
                    "event_date": data["install_date"] or today_iso(),
                    "event_type": "Montaje" if data.get("status", "Montada") == "Montada" else "Inspeccion",
                    "equipment_id": data["equipment_id"],
                    "position": data["position"],
                    "meter": data["current_meter"],
                    "tread_mm": data["tread_current"],
                    "pressure_psi": data["pressure_current"],
                    "cost": 0,
                    "notes": "Alta o actualizacion de llanta. " + data.get("notes", ""),
                }
            )
            if equipment_label in self.tire_equipment_map:
                self.tire_filter_equipment.set(equipment_label)
                self.tire_event_vars["equipment"].set(equipment_label)
            self.refresh_tires()
            self.set_tire_event_selection_by_id(tire_id)
            self.prepare_next_tire_capture(data["equipment_id"], data.get("position", ""))
            messagebox.showinfo(APP_NAME, "Llanta guardada.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def save_tire_event(self) -> None:
        try:
            tire_id = self.tire_map.get(self.tire_event_vars["tire"].get())
            if not tire_id:
                raise ValueError("Selecciona una llanta.")
            data = {key: var.get() for key, var in self.tire_event_vars.items()}
            data["tire_id"] = tire_id
            data["equipment_id"] = self.tire_equipment_map.get(self.tire_event_vars["equipment"].get())
            self.repo.save_tire_event(data)
            self.tire_event_vars["notes"].set("")
            self.tire_event_vars["cost"].set("0")
            self.refresh_tires()
            messagebox.showinfo(APP_NAME, "Evento de llanta guardado.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def import_excel_dialog(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecciona archivo Excel",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")],
            initialfile=DEFAULT_EXCEL if Path(DEFAULT_EXCEL).exists() else "",
        )
        if not path:
            return
        choice = messagebox.askyesnocancel(
            APP_NAME,
            "Para evitar duplicados:\n\n"
            "Si = omitir capturas que ya existan para el mismo equipo y fecha.\n"
            "No = reemplazar solo importaciones previas del Excel y volver a cargar.\n"
            "Cancelar = no importar.",
        )
        if choice is None:
            return
        duplicate_mode = "skip" if choice else "replace_imported"
        try:
            result = self.repo.import_excel(Path(path), duplicate_mode=duplicate_mode)
            self.refresh_all()
            messagebox.showinfo(
                APP_NAME,
                "Importacion terminada.\n"
                f"Equipos: {result['equipment']}\n"
                f"Componentes: {result['components']}\n"
                f"Capturas importadas: {result['captures']}\n"
                f"Capturas omitidas: {result['skipped']}\n"
                f"Importaciones previas reemplazadas: {result['replaced']}",
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def export_excel_dialog(self) -> None:
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Reporte_KPI_{date.today().isoformat()}.xlsx",
        )
        if path:
            service_start, service_end = self.current_service_period()
            export_excel(self.repo, Path(path), self.start_var.get(), self.end_var.get(), service_start, service_end)
            messagebox.showinfo(APP_NAME, f"Excel generado:\n{path}")

    def export_pdf_dialog(self) -> None:
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialfile=f"Reporte_KPI_{date.today().isoformat()}.pdf",
        )
        if path:
            service_start, service_end = self.current_service_period()
            export_pdf(self.repo, Path(path), self.start_var.get(), self.end_var.get(), service_start, service_end)
            messagebox.showinfo(APP_NAME, f"PDF generado:\n{path}")

    def export_services_excel_dialog(self) -> None:
        start, end = self.current_service_period()
        meter_types = self.current_service_meter_types()
        families = self.current_service_families()
        equipment_id = self.current_service_equipment_id()
        equipment_label = self.current_service_equipment_label()
        filter_label = self.current_service_filter_file_label()
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialdir=str(preventive_schedule_output_dir()),
            initialfile=f"Cronograma_Preventivos_{safe_file_part(filter_label)}_{start}_a_{end}.xlsx",
        )
        if path:
            export_preventive_schedule_excel(self.repo, Path(path), start, end, meter_types, families, equipment_id, equipment_label)
            messagebox.showinfo(APP_NAME, f"Cronograma Excel generado:\n{path}")

    def export_services_pdf_dialog(self) -> None:
        start, end = self.current_service_period()
        meter_types = self.current_service_meter_types()
        families = self.current_service_families()
        equipment_id = self.current_service_equipment_id()
        equipment_label = self.current_service_equipment_label()
        filter_label = self.current_service_filter_file_label()
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialdir=str(preventive_schedule_output_dir()),
            initialfile=f"Cronograma_Preventivos_{safe_file_part(filter_label)}_{start}_a_{end}.pdf",
        )
        if path:
            export_preventive_schedule_pdf(self.repo, Path(path), start, end, meter_types, families, equipment_id, equipment_label)
            messagebox.showinfo(APP_NAME, f"Cronograma PDF generado:\n{path}")

    def open_preventive_schedule_folder(self) -> None:
        folder = preventive_schedule_output_dir()
        try:
            os.startfile(str(folder))
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo abrir la carpeta:\n{folder}\n\n{exc}")

    def export_kpi_format_pdf_dialog(self) -> None:
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialfile=f"Formato_KPI_{self.kpi_format_group.get().replace(' ', '_')}_{date.today().isoformat()}.pdf",
        )
        if path:
            export_kpi_format_pdf(
                self.repo,
                Path(path),
                self.kpi_format_group.get(),
                self.kpi_format_start.get(),
                self.kpi_format_end.get(),
            )
            messagebox.showinfo(APP_NAME, f"PDF KPI generado:\n{path}")

    def select_monthly_template(self) -> None:
        default_template = monthly_report_template_path()
        initial_dir = default_template.parent if default_template else app_dir()
        path = filedialog.askopenfilename(
            title="Selecciona plantilla PowerPoint",
            filetypes=[("PowerPoint", "*.pptx"), ("Todos", "*.*")],
            initialdir=str(initial_dir if initial_dir.exists() else app_dir()),
        )
        if path:
            self.monthly_template_path.set(path)

    def export_monthly_report_to_folder(self) -> Path | None:
        try:
            month = MONTH_NAME_TO_NUMBER.get(self.monthly_month.get(), date.today().month)
            year = int(self.monthly_year.get())
        except ValueError:
            messagebox.showerror(APP_NAME, "Selecciona un ano valido.")
            return None
        template = Path(self.monthly_template_path.get().strip()) if self.monthly_template_path.get().strip() else Path()
        if not template.exists():
            bundled_template = monthly_report_template_path()
            if bundled_template:
                template = bundled_template
                self.monthly_template_path.set(str(template))
        if not template.exists():
            messagebox.showwarning(APP_NAME, "Selecciona una plantilla PowerPoint valida.")
            return None
        path = monthly_report_file_path(year, month)
        try:
            export_monthly_report_pptx(self.repo, template, path, year, month)
            messagebox.showinfo(APP_NAME, f"Reporte mensual generado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar el reporte mensual:\n{exc}")
            return None

    def export_executive_monthly_report_to_folder(self) -> Path | None:
        try:
            month = MONTH_NAME_TO_NUMBER.get(self.monthly_month.get(), date.today().month)
            year = int(self.monthly_year.get())
        except ValueError:
            messagebox.showerror(APP_NAME, "Selecciona un ano valido.")
            return None
        path = executive_monthly_report_file_path(year, month)
        try:
            export_executive_monthly_report_pdf(self.repo, path, year, month)
            messagebox.showinfo(APP_NAME, f"Reporte ejecutivo generado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar el reporte ejecutivo:\n{exc}")
            return None

    def export_oil_report_pdf_to_folder(self) -> Path | None:
        try:
            month = MONTH_NAME_TO_NUMBER.get(self.monthly_month.get(), date.today().month)
            year = int(self.monthly_year.get())
        except ValueError:
            messagebox.showerror(APP_NAME, "Selecciona un ano valido.")
            return None
        path = oil_report_file_path(year, month, "pdf")
        try:
            export_oil_report_pdf(self.repo, path, year, month)
            messagebox.showinfo(APP_NAME, f"KPI de aceites generado:\n{path}")
            return path
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo generar el KPI de aceites:\n{exc}")
            return None

    def open_monthly_report_folder(self) -> None:
        folder = monthly_report_output_dir()
        try:
            os.startfile(str(folder))
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo abrir la carpeta:\n{folder}\n\n{exc}")


def export_equipment_history_excel(data: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    equipment = data["equipment"]
    totals = data["totals"]
    ws = wb.active
    ws.title = "Resumen"
    ws["A1"] = "Historial de equipo"
    ws["A1"].font = Font(size=16, bold=True)
    summary_rows = [
        ("Equipo", equipment["code"]),
        ("Descripcion", equipment["description"]),
        ("Familia", equipment["family"]),
        ("Estatus", equipment["status"]),
        ("Capturas", totals["captures"]),
        ("Hrs trabajadas", totals["worked"]),
        ("Hrs MP", totals["mp"]),
        ("Hrs MC", totals["mc"]),
        ("Stand by", totals["standby"]),
        ("Aceite L", totals["oil"]),
        ("OT abiertas", totals["open_orders"]),
        ("Req abiertas", totals["open_requisitions"]),
    ]
    for row in summary_rows:
        ws.append(row)
    for cell in ws[2:14]:
        cell[0].font = Font(bold=True)

    captures = wb.create_sheet("Capturas")
    captures.append(["Fecha", "Turno", "Componente", "HI", "HF", "Trab", "MP", "MC", "Stand by", "Aceite L", "Estatus", "Falla", "Observaciones"])
    for row in data["captures"]:
        captures.append([
            row["work_date"], row["shift"], row["component"], row["hi"], row["hf"], row["worked_hours"],
            row["mp_hours"], row["mc_hours"], row["standby_hours"], row["oil_liters"],
            row["status"], row["fault"], row["observations"],
        ])

    services = wb.create_sheet("Preventivos")
    services.append(["Componente", "Tipo", "Horometro", "Ultimo", "Proximo", "Hrs restantes", "Fecha estimada", "Estatus"])
    for row in data["services"]:
        services.append([
            row.component, row.meter_type, row.current_meter, row.last_service_meter,
            row.next_service_meter, row.hours_remaining, row.projected_date or "", row.status,
        ])

    orders = wb.create_sheet("Ordenes")
    orders.append(["OT", "Fecha", "Tipo", "Prioridad", "Mecanico", "Estatus", "Falla reportada", "Correccion"])
    for row in data["orders"]:
        orders.append([
            row["order_number"], row["work_date"], row["maintenance_type"], row["priority"],
            row["mechanic"], row["status"], row["reported_failure"], row["correction"],
        ])

    reqs = wb.create_sheet("Requisiciones")
    reqs.append(["Folio", "Fecha", "Prioridad", "Estatus", "Partidas", "Notas"])
    for row in data["requisitions"]:
        reqs.append([row["folio"], row["request_date"], row["priority"], row["status"], row["items"], row["notes"]])

    for sheet in wb.worksheets:
        for row in sheet.iter_rows(min_row=1, max_row=1):
            for cell in row:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="0B2F6F")
                cell.alignment = Alignment(horizontal="center")
        for column_cells in sheet.columns:
            max_len = max(len(str(cell.value or "")) for cell in column_cells)
            sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(max(max_len + 2, 12), 45)
    wb.save(path)


def export_equipment_history_pdf(repo: Repository, data: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    equipment = data["equipment"]
    totals = data["totals"]
    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(letter),
        rightMargin=24,
        leftMargin=24,
        topMargin=24,
        bottomMargin=24,
    )
    styles = getSampleStyleSheet()
    styles["Title"].fontName = "Helvetica-Bold"
    styles["Title"].fontSize = 16
    styles["Normal"].fontSize = 7
    styles["Normal"].leading = 9

    def clean(value) -> str:
        text = str(value or "")
        return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    story = []
    logo = resource_path(LOGO_PATH)
    header_rows = []
    if logo.exists():
        header_rows.append([PdfImage(str(logo), width=1.05 * inch, height=0.42 * inch), Paragraph("<b>EXPEDIENTE DE EQUIPO</b>", styles["Title"])])
    else:
        header_rows.append(["", Paragraph("<b>EXPEDIENTE DE EQUIPO</b>", styles["Title"])])
    header = Table(header_rows, colWidths=[1.3 * inch, 8.9 * inch])
    header.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LINEBELOW", (0, 0), (-1, -1), 1, colors.HexColor(MGA_BLUE))]))
    story.append(header)
    story.append(Spacer(1, 8))

    summary = [
        ["Equipo", clean(equipment["code"]), "Descripcion", clean(equipment["description"]), "Periodo", f"{clean(data.get('start', ''))} a {clean(data.get('end', ''))}"],
        ["Familia", clean(equipment["family"]), "Estatus", clean(equipment["status"]), "Unidad", clean(repo.setting("UNIDAD", "Providencia"))],
        ["Capturas", totals["captures"], "Hrs trab.", f"{totals['worked']:.1f}", "Aceite L", f"{totals['oil']:.1f}"],
        ["MP", f"{totals['mp']:.1f}", "MC", f"{totals['mc']:.1f}", "Stand by", f"{totals['standby']:.1f}"],
        ["OT abiertas", totals["open_orders"], "Req abiertas", totals["open_requisitions"], "Generado", datetime.now().strftime("%Y-%m-%d %H:%M")],
    ]
    story.append(Table(summary, colWidths=[0.85 * inch, 1.5 * inch, 0.85 * inch, 2.1 * inch, 0.85 * inch, 2.3 * inch], style=[
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CBD5E1")),
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#E8F0FF")),
        ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#E8F0FF")),
        ("BACKGROUND", (4, 0), (4, -1), colors.HexColor("#E8F0FF")),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
        ("FONTNAME", (4, 0), (4, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    story.append(Spacer(1, 10))

    def section(title: str, table_data: list[list], widths: list[float]) -> None:
        story.append(Paragraph(f"<b>{clean(title)}</b>", styles["Heading3"]))
        table = Table(table_data, colWidths=widths, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(MGA_BLUE)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CBD5E1")),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 6.4),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ]))
        story.append(table)
        story.append(Spacer(1, 8))

    capture_rows = [["Fecha", "Turno", "Componente", "HI", "HF", "Trab", "MP", "MC", "Estatus", "Falla/Obs"]]
    for row in data["captures"][:80]:
        capture_rows.append([
            clean(row["work_date"]),
            clean(row["shift"]),
            clean(row["component"]),
            f"{row['hi'] or 0:g}",
            f"{row['hf'] or 0:g}",
            f"{row['worked_hours'] or 0:g}",
            f"{row['mp_hours'] or 0:g}",
            f"{row['mc_hours'] or 0:g}",
            clean(row["status"]),
            Paragraph(clean(row["fault"] or row["observations"]), styles["Normal"]),
        ])
    section("Capturas recientes", capture_rows, [0.65 * inch, 0.6 * inch, 1.15 * inch, 0.5 * inch, 0.5 * inch, 0.5 * inch, 0.42 * inch, 0.42 * inch, 0.75 * inch, 3.6 * inch])

    service_rows = [["Componente", "Tipo", "Horometro", "Ultimo", "Proximo", "Restan", "Fecha", "Estatus"]]
    for row in data["services"]:
        service_rows.append([
            clean(row.component),
            clean(row.meter_type),
            f"{row.current_meter:.1f}",
            f"{row.last_service_meter:.1f}",
            f"{row.next_service_meter:.1f}",
            f"{row.hours_remaining:.1f}",
            clean(row.projected_date or ""),
            clean(row.status),
        ])
    section("Preventivos programados", service_rows, [1.7 * inch, 1.0 * inch, 0.8 * inch, 0.8 * inch, 0.8 * inch, 0.75 * inch, 0.9 * inch, 0.9 * inch])

    order_rows = [["OT", "Fecha", "Tipo", "Prioridad", "Estatus", "Falla reportada"]]
    for row in data["orders"][:40]:
        order_rows.append([
            clean(row["order_number"]),
            clean(row["work_date"]),
            clean(row["maintenance_type"]),
            clean(row["priority"]),
            clean(row["status"]),
            Paragraph(clean(row["reported_failure"]), styles["Normal"]),
        ])
    section("Ordenes de trabajo", order_rows, [1.0 * inch, 0.8 * inch, 1.0 * inch, 0.8 * inch, 0.9 * inch, 4.5 * inch])

    req_rows = [["Folio", "Fecha", "Prioridad", "Estatus", "Partidas", "Notas"]]
    for row in data["requisitions"][:40]:
        req_rows.append([
            clean(row["folio"]),
            clean(row["request_date"]),
            clean(row["priority"]),
            clean(row["status"]),
            clean(row["items"]),
            Paragraph(clean(row["notes"]), styles["Normal"]),
        ])
    section("Requisiciones", req_rows, [1.0 * inch, 0.8 * inch, 0.9 * inch, 0.9 * inch, 0.65 * inch, 4.8 * inch])

    doc.build(story)


WEEKDAY_SHORT = ["LUN", "MAR", "MIE", "JUE", "VIE", "SAB", "DOM"]


def weekly_plan_dates(plan: dict, limit: int = 31) -> list[date]:
    start = datetime.strptime(plan["start"], "%Y-%m-%d").date()
    end = datetime.strptime(plan["end"], "%Y-%m-%d").date()
    if end < start:
        start, end = end, start
    days = (end - start).days + 1
    return [start + timedelta(days=idx) for idx in range(min(days, limit))]


def weekly_status_excel_fill(status: str) -> str:
    text = normalize_meter_type(status)
    if text in {"VENCIDO", "URGENTE"}:
        return "E11D48"
    if text in {"PROXIMO", "PROXIMA"}:
        return "ED7D31"
    if text == "PROGRAMADO":
        return "0B2F6F"
    return "B7DEE8"


def weekly_status_pdf_color(status: str):
    return colors.HexColor("#" + weekly_status_excel_fill(status))


def weekly_service_interval_text(value) -> str:
    number = parse_float(value, 0) or 0
    return f"{int(number)}" if float(number).is_integer() else f"{number:g}"


def weekly_service_excel_fill(value) -> str:
    text = weekly_service_interval_text(value)
    return {
        "250": "0070C0",
        "500": "7030A0",
        "750": "FFC000",
        "1000": "00B050",
        "5000": "00B0F0",
    }.get(text, "BFBFBF")


def export_weekly_plan_excel(plan: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan semanal"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 5
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    days = weekly_plan_dates(plan)
    day_start_col = 14
    day_end_col = day_start_col + len(days) - 1
    compliance_start = day_end_col + 1
    obs_col = compliance_start + 3
    last_col = obs_col

    thin = Side(style="thin", color="000000")
    hairline = Side(style="hair", color="808080")
    table_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    light_border = Border(left=hairline, right=hairline, top=hairline, bottom=hairline)
    blue_fill = PatternFill("solid", fgColor="0B2F6F")
    header_fill = PatternFill("solid", fgColor="0B2F6F")
    gray_fill = PatternFill("solid", fgColor="D9D9D9")
    green_fill = PatternFill("solid", fgColor="00B050")
    yellow_fill = PatternFill("solid", fgColor="FFF200")
    red_fill = PatternFill("solid", fgColor="E11D48")
    title_font = Font(size=16, bold=True, color="0B2F6F")
    header_font = Font(size=8, bold=True, color="FFFFFF")
    small_font = Font(size=7, color="000000")

    for col in range(1, last_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 4 if day_start_col <= col <= day_end_col else 10
    widths = {
        1: 4,
        2: 18,
        3: 15,
        4: 14,
        5: 13,
        6: 13,
        7: 12,
        8: 13,
        9: 12,
        10: 14,
        11: 11,
        12: 11,
        13: 13,
        obs_col: 28,
    }
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.merge_cells(start_row=1, start_column=1, end_row=4, end_column=3)
    logo_path = resource_path(LOGO_PATH)
    if logo_path.exists():
        try:
            logo = ExcelImage(str(logo_path))
            logo.width = 170
            logo.height = 78
            ws.add_image(logo, "A1")
        except Exception:
            ws["A1"] = "MGA"
    else:
        ws["A1"] = "MGA"
    ws["A1"].font = Font(size=20, bold=True, color="0B2F6F")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(start_row=1, start_column=4, end_row=2, end_column=max(13, compliance_start - 1))
    ws.cell(1, 4).value = "PLAN SEMANAL DE MANTENIMIENTO PREVENTIVO"
    ws.cell(1, 4).font = title_font
    ws.cell(1, 4).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 18
    ws.merge_cells(start_row=3, start_column=4, end_row=3, end_column=max(13, compliance_start - 1))
    ws.cell(3, 4).value = (
        "OBJETIVO GENERAL: Cumplir el programa de mantenimiento preventivo para facilitar la disponibilidad "
        "del equipo en operacion y la logistica operacional del proyecto."
    )
    ws.cell(3, 4).font = small_font
    ws.cell(3, 4).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.merge_cells(start_row=4, start_column=4, end_row=4, end_column=max(13, compliance_start - 1))
    ws.cell(4, 4).value = (
        "OBJETIVO ESPECIFICO: Cumplir al 100 por ciento el programa, buscando alcanzar los objetivos generales "
        "del sistema de gestion integrado."
    )
    ws.cell(4, 4).font = small_font
    ws.cell(4, 4).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    meta_col = max(compliance_start, 14)
    meta_pairs = [
        ("Fecha:", today_iso()),
        ("Elaboro:", "Programador de mantenimiento"),
        ("Reviso:", "Coordinador de mantenimiento"),
        ("Aprobo:", "Gerente de mantenimiento"),
    ]
    for idx, (label, value) in enumerate(meta_pairs, start=1):
        ws.merge_cells(start_row=idx, start_column=meta_col, end_row=idx, end_column=last_col)
        ws.cell(idx, meta_col).value = f"{label} {value}"
        ws.cell(idx, meta_col).font = Font(size=7, bold=idx == 1)
        ws.cell(idx, meta_col).border = table_border
    ws.merge_cells(start_row=5, start_column=meta_col, end_row=5, end_column=max(meta_col, last_col - 2))
    ws.cell(5, meta_col).value = "CODIGO: MGA_0342"
    ws.cell(5, meta_col).font = Font(size=7, bold=True)
    ws.cell(5, meta_col).border = table_border
    if last_col - meta_col >= 2:
        ws.merge_cells(start_row=5, start_column=last_col - 1, end_row=5, end_column=last_col)
        ws.cell(5, last_col - 1).value = "REVISION: 00"
        ws.cell(5, last_col - 1).font = Font(size=7, bold=True)
        ws.cell(5, last_col - 1).border = table_border

    ws.merge_cells(start_row=6, start_column=1, end_row=6, end_column=4)
    ws.cell(6, 1).value = f"Fecha de inicio del plan: {plan['start']}"
    ws.merge_cells(start_row=6, start_column=5, end_row=6, end_column=10)
    ws.cell(6, 5).value = f"Fecha en que debe concluir el plan: {plan['end']}"
    ws.merge_cells(start_row=6, start_column=11, end_row=6, end_column=last_col)
    ws.cell(6, 11).value = f"Proyecto donde se aplica el plan: {plan.get('unit', 'Providencia')}"
    for col in (1, 5, 11):
        ws.cell(6, col).font = Font(size=7)

    legend_row = 8
    legend_blocks = [
        (1, 3, "Actividad propuesta", gray_fill),
        (4, 6, "Actividad ya realizada en tiempo", green_fill),
        (7, 12, "Actividad en proceso, con atraso o reprogramada", yellow_fill),
        (13, max(13, min(last_col, 17)), "Actividad no cumplida o urgente", red_fill),
    ]
    for start_col, end_col, label, fill in legend_blocks:
        end_col = min(end_col, last_col)
        ws.merge_cells(start_row=legend_row, start_column=start_col, end_row=legend_row, end_column=end_col)
        cell = ws.cell(legend_row, start_col)
        cell.value = label
        cell.fill = fill
        cell.font = Font(size=7, bold=True, color="FFFFFF" if fill in (green_fill, red_fill) else "000000")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = table_border
    ws.row_dimensions[legend_row].height = 18

    fixed_headers = [
        "No",
        "EQUIPO",
        "NO. ECONOMICO",
        "SERVICIO",
        "PROMEDIO DE\nHORAS\nTRABAJADAS",
        "SERVICIO\nREALIZADO\n(250, 500,\n750, 1000)",
        "ULTIMO\nSERVICIO\n(HOROMETRO)",
        "ULTIMO SERVICIO\n(FECHA)",
        "HOROMETRO\nACTUAL",
        "HOROMETRO\nPARA EL\nPROXIMO\nSERVICIO",
        "HORAS\nFALTANTES",
        "DIAS\nFALTANTES",
        "FECHA\nAPROXIMADA",
    ]
    header_row = 10
    subheader_row = 11
    for col, header in enumerate(fixed_headers, start=1):
        ws.merge_cells(start_row=header_row, start_column=col, end_row=subheader_row, end_column=col)
        cell = ws.cell(header_row, col)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = table_border
    if days:
        ws.merge_cells(start_row=header_row, start_column=day_start_col, end_row=header_row, end_column=day_end_col)
        ws.cell(header_row, day_start_col).value = f"SEMANA {plan['start']} A {plan['end']}"
        ws.cell(header_row, day_start_col).font = header_font
        ws.cell(header_row, day_start_col).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(header_row, day_start_col).fill = header_fill
        for idx, day_value in enumerate(days):
            col = day_start_col + idx
            cell = ws.cell(subheader_row, col)
            cell.value = f"{day_value.day}\n{WEEKDAY_SHORT[day_value.weekday()]}"
            cell.font = Font(size=6, bold=True)
            cell.fill = header_fill
            cell.font = Font(size=6, bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = table_border
    ws.merge_cells(start_row=header_row, start_column=compliance_start, end_row=header_row, end_column=compliance_start + 2)
    ws.cell(header_row, compliance_start).value = "% DE CUMPLIMIENTO"
    ws.cell(header_row, compliance_start).font = header_font
    ws.cell(header_row, compliance_start).fill = header_fill
    ws.cell(header_row, compliance_start).alignment = Alignment(horizontal="center", vertical="center")
    for idx, label in enumerate(["P", "A", "R"]):
        cell = ws.cell(subheader_row, compliance_start + idx)
        cell.value = label
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = table_border
    ws.merge_cells(start_row=header_row, start_column=obs_col, end_row=subheader_row, end_column=obs_col)
    ws.cell(header_row, obs_col).value = "OBSERVACIONES"
    ws.cell(header_row, obs_col).font = header_font
    ws.cell(header_row, obs_col).fill = header_fill
    ws.cell(header_row, obs_col).alignment = Alignment(horizontal="center", vertical="center")

    services = plan["services"]
    data_start = 12
    if not services:
        ws.merge_cells(start_row=data_start, start_column=1, end_row=data_start, end_column=last_col)
        ws.cell(data_start, 1).value = "Sin servicios programados para este periodo."
        ws.cell(data_start, 1).alignment = Alignment(horizontal="center")
        ws.cell(data_start, 1).border = table_border
    for row_idx, (row, projected_day) in enumerate(services, start=data_start):
        avg = parse_float(row.daily_average, 0) or 0
        days_remaining = (row.hours_remaining / avg) if avg else 0
        fixed_values = [
            row_idx - data_start + 1,
            row.equipment_description or row.component,
            row.equipment_code,
            row.meter_type,
            avg,
            weekly_service_interval_text(row.service_interval),
            row.last_service_meter,
            row.last_service_date,
            row.current_meter,
            row.next_service_meter,
            row.hours_remaining,
            days_remaining,
            projected_day.isoformat(),
        ]
        for col, value in enumerate(fixed_values, start=1):
            cell = ws.cell(row_idx, col)
            cell.value = value
            cell.font = Font(size=8, bold=col in (2, 3, 4, 5))
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = table_border
        interval_cell = ws.cell(row_idx, 6)
        interval_cell.fill = PatternFill("solid", fgColor=weekly_service_excel_fill(row.service_interval))
        interval_cell.font = Font(size=8, bold=True, color="FFFFFF")
        for day_idx, day_value in enumerate(days):
            col = day_start_col + day_idx
            cell = ws.cell(row_idx, col)
            cell.border = light_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if day_value == projected_day or (row.status == "VENCIDO" and day_idx == 0):
                cell.value = "X"
                fill_color = weekly_status_excel_fill(row.status)
                cell.fill = PatternFill("solid", fgColor=fill_color)
                cell.font = Font(size=7, bold=True, color="FFFFFF")
        ws.cell(row_idx, compliance_start).value = "100%"
        ws.cell(row_idx, compliance_start + 1).value = ""
        ws.cell(row_idx, compliance_start + 2).value = ""
        ws.cell(row_idx, obs_col).value = row.status
        for col in range(compliance_start, obs_col + 1):
            ws.cell(row_idx, col).border = table_border
            ws.cell(row_idx, col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[row_idx].height = 30

    summary_row = max(data_start + len(services) + 2, data_start + 4)
    ws.cell(summary_row, 1).value = "RESUMEN"
    ws.cell(summary_row, 1).font = Font(size=9, bold=True, color="FFFFFF")
    ws.cell(summary_row, 1).fill = blue_fill
    summary_headers = ["Servicios", "Vencidos", "Urgentes", "Proximos", "Cumpl. PM", "Cumpl. plan", "Refacciones", "OT abiertas", "Req abiertas"]
    summary_values = [
        plan["totals"]["services"],
        plan["totals"]["vencidos"],
        plan["totals"]["urgentes"],
        plan["totals"]["proximos"],
        f"{plan['totals']['pm_compliance']:.1f}%",
        f"{plan['totals']['schedule_compliance']:.1f}%",
        plan["totals"]["parts"],
        plan["totals"]["open_orders"],
        plan["totals"]["open_requisitions"],
    ]
    for idx, (label, value) in enumerate(zip(summary_headers, summary_values), start=2):
        ws.cell(summary_row, idx).value = label
        ws.cell(summary_row, idx).font = Font(size=8, bold=True, color="FFFFFF")
        ws.cell(summary_row, idx).fill = blue_fill
        ws.cell(summary_row + 1, idx).value = value
        ws.cell(summary_row + 1, idx).font = Font(size=10, bold=True)
        ws.cell(summary_row + 1, idx).alignment = Alignment(horizontal="center")
        ws.cell(summary_row, idx).border = table_border
        ws.cell(summary_row + 1, idx).border = table_border

    for row in ws.iter_rows(min_row=1, max_row=summary_row + 1, max_col=last_col):
        for cell in row:
            cell.alignment = cell.alignment.copy(wrap_text=True, vertical="center") if cell.alignment else Alignment(wrap_text=True, vertical="center")

    ws.freeze_panes = "A12"
    ws.print_title_rows = "10:11"
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(obs_col)}{max(data_start, data_start + len(services) - 1)}"

    parts = wb.create_sheet("Refacciones")
    parts.append(["Equipo", "Servicio", "Fecha", "Estatus", "Tipo", "No. parte", "Donaldson", "Descripcion", "Cantidad", "Unidad", "Notas"])
    for item in plan["parts"]:
        parts.append([
            item["equipment_code"],
            item["service_interval"],
            item["projected_date"],
            item["status"],
            item["item_type"],
            item["part_number"],
            item.get("donaldson_part", ""),
            item["description"],
            item["quantity"],
            item["unit"],
            item["notes"],
        ])
    parts.freeze_panes = "A2"
    for row in parts.iter_rows():
        for cell in row:
            cell.border = Border(left=Side(style="thin", color="D0D5DD"), right=Side(style="thin", color="D0D5DD"), top=Side(style="thin", color="D0D5DD"), bottom=Side(style="thin", color="D0D5DD"))
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for cell in parts[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = blue_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for column_cells in parts.columns:
        max_len = max(len(str(cell.value or "")) for cell in column_cells)
        parts.column_dimensions[get_column_letter(column_cells[0].column)].width = min(max(max_len + 2, 11), 48)
    wb.save(path)


def weekly_paragraph(text, style):
    safe_text = str(text or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return Paragraph(safe_text, style)


def export_weekly_plan_pdf(plan: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(legal),
        rightMargin=0.12 * inch,
        leftMargin=0.12 * inch,
        topMargin=0.14 * inch,
        bottomMargin=0.14 * inch,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "WeeklyTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=16,
        leading=18,
        textColor=colors.HexColor(MGA_BLUE),
        alignment=1,
        spaceAfter=3,
    )
    tiny_style = ParagraphStyle(
        "WeeklyTiny",
        parent=styles["Normal"],
        fontSize=6.6,
        leading=8,
        textColor=colors.black,
    )
    cell_style = ParagraphStyle(
        "WeeklyCell",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=6.0,
        leading=7,
        textColor=colors.HexColor(MGA_TEXT),
    )
    small_center = ParagraphStyle(
        "WeeklySmallCenter",
        parent=cell_style,
        alignment=1,
    )
    bold_center = ParagraphStyle("WeeklyBoldCenter", parent=small_center, fontName="Helvetica-Bold")
    bold_center_white = ParagraphStyle(
        "WeeklyBoldCenterWhite",
        parent=bold_center,
        textColor=colors.white,
    )
    story = []

    logo_path = resource_path(LOGO_PATH)
    if logo_path.exists():
        try:
            logo = PdfImage(str(logo_path), width=1.72 * inch, height=0.78 * inch)
        except Exception:
            logo = Paragraph("MGA", title_style)
    else:
        logo = Paragraph("MGA", title_style)
    objective_text = (
        "OBJETIVO GENERAL: Cumplir el programa de mantenimiento preventivo y correctivo programado para facilitar "
        "la disponibilidad del equipo para las operaciones del proyecto.<br/>"
        "OBJETIVO ESPECIFICO: Cumplir al 100 por ciento el presente programa, buscando alcanzar los objetivos generales "
        "del sistema de gestion integrado."
    )
    meta = Table(
        [
            [weekly_paragraph(f"Fecha: {today_iso()}", tiny_style)],
            [weekly_paragraph("Elaboro: Programador de mantenimiento", tiny_style)],
            [weekly_paragraph("Reviso: Coordinador de mantenimiento", tiny_style)],
            [weekly_paragraph("Aprobo: Gerente de mantenimiento", tiny_style)],
            [weekly_paragraph("CODIGO: MGA_0342   REVISION: 00", tiny_style)],
        ],
        colWidths=[2.62 * inch],
        rowHeights=[0.18 * inch] * 5,
    )
    meta.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.35, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]))
    title_block = [
        Paragraph("PLAN SEMANAL DE MANTENIMIENTO PREVENTIVO", title_style),
        Paragraph(objective_text, tiny_style),
        Paragraph(f"Inicio: {plan['start']} &nbsp;&nbsp; Fin: {plan['end']} &nbsp;&nbsp; Proyecto: {plan.get('unit', 'Providencia')}", tiny_style),
    ]
    header = Table([[logo, title_block, meta]], colWidths=[1.95 * inch, 9.05 * inch, 2.62 * inch], hAlign="CENTER")
    header.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.35, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (0, 0), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(header)
    story.append(Spacer(1, 0.07 * inch))

    legend = Table(
        [[
            "Actividad propuesta",
            "Actividad ya realizada en tiempo",
            "Actividad en proceso, con atraso o reprogramada",
            "Actividad no cumplida o urgente",
        ]],
        colWidths=[2.75 * inch, 3.0 * inch, 4.1 * inch, 3.77 * inch],
        rowHeights=[0.22 * inch],
    )
    legend.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#D9D9D9")),
        ("BACKGROUND", (1, 0), (1, 0), colors.HexColor("#00B050")),
        ("BACKGROUND", (2, 0), (2, 0), colors.HexColor("#FFF200")),
        ("BACKGROUND", (3, 0), (3, 0), colors.HexColor("#E11D48")),
        ("TEXTCOLOR", (1, 0), (1, 0), colors.white),
        ("TEXTCOLOR", (3, 0), (3, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 6.0),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.black),
    ]))
    story.append(legend)
    story.append(Spacer(1, 0.05 * inch))

    days = weekly_plan_dates(plan, limit=7)
    fixed_headers = [
        "No", "Equipo", "No. eco", "Servicio", "Prom.", "Serv.", "Ult hor.", "Ult fecha",
        "Hor. actual", "Prox.", "Hrs falt.", "Dias falt.", "Fecha aprox.",
    ]
    day_headers = [f"{day.day}\n{WEEKDAY_SHORT[day.weekday()]}" for day in days]
    service_data = [fixed_headers + day_headers + ["P", "A", "R", "Observaciones"]]
    for row, projected_day in plan["services"]:
        avg = parse_float(row.daily_average, 0) or 0
        days_remaining = row.hours_remaining / avg if avg else 0
        day_values = []
        for idx, day_value in enumerate(days):
            value = ""
            if day_value == projected_day or (row.status == "VENCIDO" and idx == 0):
                value = "X"
            day_values.append(value)
        service_data.append([
            str(len(service_data)),
            weekly_paragraph(row.equipment_description or row.component, cell_style),
            weekly_paragraph(row.equipment_code, small_center),
            weekly_paragraph(row.meter_type, small_center),
            f"{avg:g}",
            weekly_service_interval_text(row.service_interval),
            f"{row.last_service_meter:.1f}",
            weekly_paragraph(row.last_service_date, small_center),
            f"{row.current_meter:.1f}",
            f"{row.next_service_meter:.1f}",
            f"{row.hours_remaining:.1f}",
            f"{days_remaining:.1f}",
            projected_day.isoformat(),
            *day_values,
            "100%",
            "",
            "",
            weekly_paragraph(row.status, small_center),
        ])
    if len(service_data) == 1:
        service_data.append(["", weekly_paragraph("Sin servicios programados para este periodo.", cell_style), "", "", "", "", "", "", "", "", "", "", "", *["" for _day in days], "", "", "", ""])
    fixed_widths = [0.28, 1.35, 0.72, 0.82, 0.48, 0.50, 0.62, 0.72, 0.68, 0.64, 0.58, 0.58, 0.74]
    fixed_total = sum(fixed_widths)
    compliance_widths = [0.28, 0.28, 0.28]
    observations_width = 1.05
    target_table_width = 13.55
    day_width = 0.38
    if days:
        day_width = max(0.34, (target_table_width - fixed_total - sum(compliance_widths) - observations_width) / len(days))
    col_widths = (
        [item * inch for item in fixed_widths]
        + [day_width * inch] * len(days)
        + [item * inch for item in compliance_widths]
        + [observations_width * inch]
    )
    data_row_height = 0.42 if len(plan["services"]) <= 8 else 0.34 if len(plan["services"]) <= 14 else 0.27
    service_table = Table(
        service_data,
        colWidths=col_widths,
        rowHeights=[0.46 * inch] + [data_row_height * inch] * (len(service_data) - 1),
        repeatRows=1,
        hAlign="CENTER",
    )
    commands = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(MGA_BLUE)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 6.0),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.black),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ("FONTSIZE", (0, 1), (-1, -1), 5.9),
        ("LEFTPADDING", (0, 0), (-1, -1), 2.2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2.2),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]
    day_start_index = len(fixed_headers)
    for table_row, (row, projected_day) in enumerate(plan["services"], start=1):
        interval_color = colors.HexColor("#" + weekly_service_excel_fill(row.service_interval))
        commands.extend([
            ("BACKGROUND", (5, table_row), (5, table_row), interval_color),
            ("TEXTCOLOR", (5, table_row), (5, table_row), colors.white),
            ("FONTNAME", (5, table_row), (5, table_row), "Helvetica-Bold"),
        ])
        for day_idx, day_value in enumerate(days):
            if day_value == projected_day or (row.status == "VENCIDO" and day_idx == 0):
                col = day_start_index + day_idx
                commands.extend([
                    ("BACKGROUND", (col, table_row), (col, table_row), weekly_status_pdf_color(row.status)),
                    ("TEXTCOLOR", (col, table_row), (col, table_row), colors.white),
                    ("FONTNAME", (col, table_row), (col, table_row), "Helvetica-Bold"),
                ])
    service_table.setStyle(TableStyle(commands))
    summary_labels = ["Servicios", "Vencidos", "Urgentes", "Proximos", "Cumpl. PM", "Cumpl. plan", "Refacciones", "OT abiertas", "Req abiertas"]
    summary_values = [
        plan["totals"]["services"],
        plan["totals"]["vencidos"],
        plan["totals"]["urgentes"],
        plan["totals"]["proximos"],
        f"{plan['totals']['pm_compliance']:.1f}%",
        f"{plan['totals']['schedule_compliance']:.1f}%",
        plan["totals"]["parts"],
        plan["totals"]["open_orders"],
        plan["totals"]["open_requisitions"],
    ]
    summary_col_width = (target_table_width - 1.35) / len(summary_labels)
    summary_table = Table(
        [
            [weekly_paragraph("RESUMEN SEMANAL", bold_center_white), *[weekly_paragraph(label, bold_center_white) for label in summary_labels]],
            [weekly_paragraph("Totales", bold_center), *[weekly_paragraph(str(value), bold_center) for value in summary_values]],
            [
                weekly_paragraph("ACCION", bold_center_white),
                weekly_paragraph(
                    "Priorizar equipos urgentes, validar refacciones disponibles y cerrar OT/requisiciones abiertas del periodo.",
                    cell_style,
                ),
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
            ],
        ],
        colWidths=[1.35 * inch] + [summary_col_width * inch] * len(summary_labels),
        rowHeights=[0.24 * inch, 0.26 * inch, 0.34 * inch],
        hAlign="CENTER",
    )
    summary_table.setStyle(TableStyle([
        ("SPAN", (1, 2), (-1, 2)),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(MGA_BLUE)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F8FAFC")),
        ("BACKGROUND", (0, 2), (0, 2), colors.HexColor(MGA_BLUE)),
        ("TEXTCOLOR", (0, 2), (0, 2), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (-1, 1), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.extend([service_table, Spacer(1, 0.16 * inch), summary_table, PageBreak()])

    part_data = [["Equipo", "Servicio", "Fecha", "Estatus", "Tipo", "No. parte", "Donaldson", "Descripcion", "Cant.", "Unidad"]]
    for item in plan["parts"]:
        part_data.append([
            weekly_paragraph(item["equipment_code"], small_center),
            weekly_paragraph(item["service_interval"], small_center),
            item["projected_date"],
            weekly_paragraph(item["status"], small_center),
            weekly_paragraph(item["item_type"], small_center),
            weekly_paragraph(item["part_number"], cell_style),
            weekly_paragraph(item.get("donaldson_part", ""), cell_style),
            weekly_paragraph(item["description"], cell_style),
            f"{parse_float(item['quantity'], 0) or 0:g}",
            weekly_paragraph(item["unit"], small_center),
        ])
    if len(part_data) == 1:
        part_data.append(["", "", "", "", "", "", "", weekly_paragraph("Sin refacciones sugeridas para este periodo.", cell_style), "", ""])
    part_table = Table(
        part_data,
        colWidths=[0.65 * inch, 0.58 * inch, 0.7 * inch, 0.65 * inch, 0.62 * inch, 0.85 * inch, 0.85 * inch, 2.0 * inch, 0.42 * inch, 0.48 * inch],
        repeatRows=1,
    )
    part_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(MGA_BLUE)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 6.6),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor(MGA_BORDER)),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ("FONTSIZE", (0, 1), (-1, -1), 6.4),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    story.extend([Paragraph("Refacciones sugeridas", styles["Heading2"]), part_table])
    doc.build(story)


def style_list_workbook(wb: Workbook, header_fill_color: str = "0B2F6F") -> None:
    header_fill = PatternFill("solid", fgColor=header_fill_color)
    thin_border = Border(
        left=Side(style="thin", color="D0D5DD"),
        right=Side(style="thin", color="D0D5DD"),
        top=Side(style="thin", color="D0D5DD"),
        bottom=Side(style="thin", color="D0D5DD"),
    )
    for sheet in wb.worksheets:
        sheet.freeze_panes = "A5" if sheet.max_row >= 5 else None
        for row in sheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = thin_border
        for cell in sheet[1]:
            cell.font = Font(size=14, bold=True, color=header_fill_color)
            cell.border = Border()
        header_row = 4 if sheet.max_row >= 4 else 1
        for cell in sheet[header_row]:
            if cell.value:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for column_cells in sheet.columns:
            max_len = max(len(str(cell.value or "")) for cell in column_cells)
            sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(max(max_len + 2, 11), 48)


def import_rows_from_table(raw_rows: list[tuple]) -> list[dict]:
    header_index = None
    mapping: dict[int, str] = {}
    for idx, raw in enumerate(raw_rows[:20]):
        candidate: dict[int, str] = {}
        for col_idx, value in enumerate(raw):
            field = filter_import_field_for(value)
            if field:
                candidate[col_idx] = field
        if "equipment" in candidate.values() and ("part_number" in candidate.values() or "description" in candidate.values() or "donaldson_part" in candidate.values()):
            header_index = idx
            mapping = candidate
            break
    if header_index is None:
        raise ValueError(
            "No se encontro encabezado valido. Usa columnas como: Equipo, Servicio, Tipo, No. parte, Donaldson, Descripcion, Cantidad, Unidad, Notas."
        )
    rows: list[dict] = []
    for raw in raw_rows[header_index + 1:]:
        item = {}
        for col_idx, field in mapping.items():
            item[field] = raw[col_idx] if col_idx < len(raw) else ""
        if any(str(value or "").strip() for value in item.values()):
            rows.append(item)
    return rows


def read_tabular_import_rows(path: Path) -> list[tuple]:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.active
            return [tuple(row) for row in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    if suffix == ".xls":
        if xlrd is None:
            raise ValueError("Para leer archivos .xls instala la dependencia xlrd.")
        book = xlrd.open_workbook(str(path))
        sheet = book.sheet_by_index(0)
        return [tuple(sheet.cell_value(row_idx, col_idx) for col_idx in range(sheet.ncols)) for row_idx in range(sheet.nrows)]
    if suffix == ".csv":
        last_error: Exception | None = None
        for encoding in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                with path.open("r", encoding=encoding, newline="") as handle:
                    return [tuple(row) for row in csv.reader(handle)]
            except UnicodeDecodeError as exc:
                last_error = exc
        raise ValueError(f"No se pudo leer el CSV: {last_error}")
    raise ValueError("Formato no soportado. Usa Excel .xls/.xlsx/.xlsm o CSV.")


def read_filter_import_rows(path: Path) -> list[dict]:
    return import_rows_from_table(read_tabular_import_rows(path))


def inventory_rows_from_table(raw_rows: list[tuple]) -> list[dict]:
    header_index = None
    mapping: dict[int, str] = {}
    for idx, raw in enumerate(raw_rows[:25]):
        candidate: dict[int, str] = {}
        for col_idx, value in enumerate(raw):
            field = inventory_import_field_for(value)
            if field:
                candidate[col_idx] = field
        if "part_number" in candidate.values() and "quantity" in candidate.values():
            header_index = idx
            mapping = candidate
            break
    if header_index is None:
        rows: list[dict] = []
        for raw in raw_rows:
            if len(raw) < 2:
                continue
            first = str(raw[0] or "").strip()
            second = str(raw[1] or "").strip()
            if parse_float(first, None) is not None and second:
                rows.append({"quantity": first, "part_number": second, "description": raw[2] if len(raw) > 2 else ""})
        if rows:
            return rows
        raise ValueError("No se encontro encabezado valido. Usa columnas como: Cantidad y Numero de parte.")
    rows: list[dict] = []
    for raw in raw_rows[header_index + 1:]:
        item = {}
        for col_idx, field in mapping.items():
            item[field] = raw[col_idx] if col_idx < len(raw) else ""
        if str(item.get("part_number") or "").strip() or str(item.get("quantity") or "").strip():
            rows.append(item)
    return rows


def read_inventory_import_rows(path: Path) -> list[dict]:
    return inventory_rows_from_table(read_tabular_import_rows(path))


def create_filter_import_template(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Importar filtros"
    ws["A1"] = "Plantilla para importar filtros/refacciones por servicio"
    ws["A1"].font = Font(size=15, bold=True, color="0B2F6F")
    ws["A2"] = "Llena una fila por filtro/refaccion. Si el equipo no existe, se crea automaticamente."
    headers = [
        "Equipo",
        "Descripcion equipo",
        "Familia",
        "Servicio",
        "Tipo",
        "No. parte",
        "Donaldson",
        "Donaldson URL",
        "Descripcion",
        "Cantidad",
        "Unidad",
        "Notas",
    ]
    ws.append([])
    ws.append(headers)
    ws.append([
        "CBP-001",
        "CAMION BAJO PERFIL",
        "UTILITARIO",
        "250H",
        "Filtro",
        "OEM-123",
        "P550008",
        donaldson_search_url("P550008"),
        "FILTRO DE ACEITE MOTOR",
        1,
        "PZA",
        "Ejemplo",
    ])
    style_list_workbook(wb)
    ws.freeze_panes = "A5"
    wb.save(path)


def tire_report_rows(repo: Repository, status_filter: str = "Todas", condition_filter: str = "Todas", equipment_id: int | None = None) -> list[TireRow]:
    return [row for row in repo.tire_rows(status_filter, equipment_id) if tire_condition_matches(row, condition_filter)]


def tire_report_summary(rows: list[TireRow]) -> dict[str, float | int]:
    total = len(rows)
    counts = {"CRITICA": 0, "PROXIMA": 0, "REVISION": 0, "OK": 0, "ALMACEN": 0, "BAJA": 0}
    for row in rows:
        if row.control_status in counts:
            counts[row.control_status] += 1
    avg_life = sum(row.life_percent for row in rows) / total if total else 0
    avg_remaining = sum(row.life_remaining_hours for row in rows) / total if total else 0
    return {
        "total": total,
        "critical": counts["CRITICA"],
        "soon": counts["PROXIMA"],
        "review": counts["REVISION"],
        "ok": counts["OK"],
        "warehouse": counts["ALMACEN"],
        "retired": counts["BAJA"],
        "avg_life": avg_life,
        "avg_remaining": avg_remaining,
    }


def tire_report_filter_label(status_filter: str, condition_filter: str, equipment_label: str | None = None) -> str:
    parts = []
    if equipment_label and normalize_meter_type(equipment_label) != "TODOS LOS EQUIPOS":
        parts.append(equipment_label.split(" - ", 1)[0])
    if status_filter and normalize_meter_type(status_filter) != "TODAS":
        parts.append(status_filter)
    if condition_filter and normalize_meter_type(condition_filter) != "TODAS":
        parts.append(condition_filter)
    return "_".join(parts) if parts else "Todas"


def export_tire_report_excel(
    repo: Repository,
    path: Path,
    status_filter: str = "Todas",
    condition_filter: str = "Todas",
    equipment_id: int | None = None,
    equipment_label: str = "Todos los equipos",
) -> None:
    rows = tire_report_rows(repo, status_filter, condition_filter, equipment_id)
    summary = tire_report_summary(rows)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Control Llantas"
    logo = resource_path(LOGO_PATH)
    if logo.exists():
        image = ExcelImage(str(logo))
        image.width = 96
        image.height = 38
        ws.add_image(image, "A1")
    ws["B1"] = "Reporte de control y vida util de llantas"
    ws["B1"].font = Font(size=16, bold=True, color="0B2F6F")
    ws["B2"] = f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws["B3"] = f"Equipo: {equipment_label or 'Todos los equipos'} | Estatus: {status_filter or 'Todas'} | Condicion: {condition_filter or 'Todas'}"
    headers = [
        "Serie", "Equipo", "Posicion", "Marca", "Modelo", "Medida", "Fecha montaje",
        "Hor. montaje", "Hor. actual", "Horas uso", "Vida objetivo", "Hrs restantes",
        "% vida", "Piso inicial", "Piso actual", "% piso", "Presion PSI",
        "Condicion", "Recomendacion", "Estatus", "Notas",
    ]
    ws.append(headers)
    for row in rows:
        ws.append([
            row.tire_code,
            row.equipment_code,
            row.position,
            row.brand,
            row.model,
            row.size,
            row.install_date,
            row.install_meter,
            row.current_meter,
            row.hours_used,
            row.target_life_hours,
            row.life_remaining_hours,
            row.life_percent,
            row.tread_initial,
            row.tread_current,
            row.tread_remaining_percent if row.tread_initial > 0 and row.tread_current > 0 else "",
            row.pressure_current,
            row.control_status,
            row.recommendation,
            row.status,
            row.notes,
        ])

    metrics = wb.create_sheet("Resumen")
    metrics["A1"] = "Resumen ejecutivo de llantas"
    metrics["A1"].font = Font(size=16, bold=True, color="0B2F6F")
    metrics["A2"] = f"Filtros: {equipment_label or 'Todos los equipos'} / {status_filter or 'Todas'} / {condition_filter or 'Todas'}"
    metrics.append([])
    metrics.append(["Indicador", "Valor"])
    metric_rows = [
        ("Total llantas", summary["total"]),
        ("Criticas", summary["critical"]),
        ("Proximas a cambio", summary["soon"]),
        ("En revision", summary["review"]),
        ("OK", summary["ok"]),
        ("Almacen", summary["warehouse"]),
        ("Baja", summary["retired"]),
        ("Vida promedio %", round(float(summary["avg_life"]), 1)),
        ("Horas restantes promedio", round(float(summary["avg_remaining"]), 1)),
    ]
    for label, value in metric_rows:
        metrics.append([label, value])

    tire_ids = {row.id for row in rows}
    history = wb.create_sheet("Historial")
    history["A1"] = "Historial de inspecciones y movimientos"
    history["A1"].font = Font(size=16, bold=True, color="0B2F6F")
    history.append([])
    history.append([])
    history.append(["Fecha", "Serie", "Evento", "Equipo", "Posicion", "Horometro", "Piso mm", "Presion PSI", "Costo", "Notas"])
    for event in repo.tire_events():
        if not tire_ids or int(event["tire_id"]) not in tire_ids:
            continue
        history.append([
            event["event_date"],
            event["tire_code"],
            event["event_type"],
            event["equipment_code"],
            event["position"],
            event["meter"],
            event["tread_mm"],
            event["pressure_psi"],
            event["cost"],
            event["notes"],
        ])

    style_list_workbook(wb)
    condition_fills = {
        "CRITICA": "FFE4E6",
        "PROXIMA": "FFF7D6",
        "REVISION": "FFF7D6",
        "OK": "DCFCE7",
        "ALMACEN": "E8F0FF",
        "BAJA": "F1F5F9",
    }
    for row_idx in range(5, ws.max_row + 1):
        condition = str(ws.cell(row_idx, 18).value or "")
        fill_color = condition_fills.get(condition)
        if fill_color:
            for cell in ws[row_idx]:
                cell.fill = PatternFill("solid", fgColor=fill_color)
    wb.save(path)


def export_tire_report_pdf(
    repo: Repository,
    path: Path,
    status_filter: str = "Todas",
    condition_filter: str = "Todas",
    equipment_id: int | None = None,
    equipment_label: str = "Todos los equipos",
) -> None:
    rows = tire_report_rows(repo, status_filter, condition_filter, equipment_id)
    summary = tire_report_summary(rows)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(letter),
        rightMargin=22,
        leftMargin=22,
        topMargin=22,
        bottomMargin=22,
    )
    styles = getSampleStyleSheet()
    styles["Normal"].fontSize = 6.4
    styles["Normal"].leading = 7.5
    title_style = ParagraphStyle("TireTitle", parent=styles["Title"], fontSize=15, textColor=colors.HexColor(MGA_BLUE), spaceAfter=4)
    small_style = ParagraphStyle("TireSmall", parent=styles["Normal"], fontSize=7, leading=8, textColor=colors.HexColor(MGA_TEXT))
    cell_style = ParagraphStyle("TireCell", parent=styles["Normal"], fontSize=5.8, leading=6.7)
    story = []
    logo = resource_path(LOGO_PATH)
    header_left = PdfImage(str(logo), width=1.0 * inch, height=0.42 * inch) if logo.exists() else ""
    header = Table(
        [[header_left, Paragraph("<b>REPORTE DE CONTROL Y VIDA UTIL DE LLANTAS</b>", title_style)]],
        colWidths=[1.25 * inch, 9.0 * inch],
    )
    header.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LINEBELOW", (0, 0), (-1, -1), 1, colors.HexColor(MGA_BLUE)),
    ]))
    story.append(header)
    story.append(Spacer(1, 6))
    story.append(Paragraph(
        f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')} | "
        f"Equipo: {pdf_escape(equipment_label or 'Todos los equipos')} | "
        f"Estatus: {pdf_escape(status_filter or 'Todas')} | Condicion: {pdf_escape(condition_filter or 'Todas')}",
        small_style,
    ))
    story.append(Spacer(1, 7))

    metrics = [
        ["Total", summary["total"], "Criticas", summary["critical"], "Proximas", summary["soon"], "Revision", summary["review"], "Vida prom.", f"{float(summary['avg_life']):.1f}%"],
        ["OK", summary["ok"], "Almacen", summary["warehouse"], "Baja", summary["retired"], "Hrs rest. prom.", f"{float(summary['avg_remaining']):.1f}", "", ""],
    ]
    metric_table = Table(metrics, colWidths=[0.8 * inch, 0.55 * inch, 0.8 * inch, 0.55 * inch, 0.9 * inch, 0.55 * inch, 0.9 * inch, 0.7 * inch, 0.9 * inch, 0.7 * inch])
    metric_table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CBD5E1")),
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8FAFC")),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
        ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor(MGA_TEXT)),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("ALIGN", (1, 0), (1, -1), "CENTER"),
        ("ALIGN", (3, 0), (3, -1), "CENTER"),
        ("ALIGN", (5, 0), (5, -1), "CENTER"),
        ("ALIGN", (7, 0), (7, -1), "CENTER"),
        ("ALIGN", (9, 0), (9, -1), "CENTER"),
    ]))
    story.append(metric_table)
    story.append(Spacer(1, 8))

    table_rows = [[
        "Serie", "Equipo", "Pos.", "Marca", "Medida", "Montaje", "Hrs uso",
        "Restan", "% vida", "Piso", "Cond.", "Accion", "Notas",
    ]]
    for row in rows:
        table_rows.append([
            pdf_escape(row.tire_code),
            pdf_escape(row.equipment_code),
            pdf_escape(row.position),
            pdf_escape(row.brand),
            pdf_escape(row.size),
            pdf_escape(row.install_date),
            f"{row.hours_used:.1f}",
            f"{row.life_remaining_hours:.1f}",
            f"{row.life_percent:.0f}%",
            f"{row.tread_current:.1f}",
            pdf_escape(row.control_status),
            pdf_escape(row.recommendation),
            Paragraph(pdf_escape(row.notes), cell_style),
        ])
    if len(table_rows) == 1:
        table_rows.append(["Sin registros", "", "", "", "", "", "", "", "", "", "", "", ""])
    table = Table(
        table_rows,
        colWidths=[0.85 * inch, 0.72 * inch, 0.42 * inch, 0.72 * inch, 0.72 * inch, 0.68 * inch, 0.6 * inch, 0.62 * inch, 0.52 * inch, 0.5 * inch, 0.65 * inch, 1.0 * inch, 2.15 * inch],
        repeatRows=1,
    )
    table_style = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(MGA_BLUE)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CBD5E1")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 5.8),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
    ]
    status_colors = {
        "CRITICA": "#FFE4E6",
        "PROXIMA": "#FFF7D6",
        "REVISION": "#FFF7D6",
        "OK": "#DCFCE7",
        "ALMACEN": "#E8F0FF",
        "BAJA": "#F1F5F9",
    }
    for idx, row in enumerate(rows, 1):
        color = status_colors.get(row.control_status)
        if color:
            table_style.append(("BACKGROUND", (0, idx), (-1, idx), colors.HexColor(color)))
    table.setStyle(TableStyle(table_style))
    story.append(table)
    doc.build(story)


def tire_report_template_path() -> Path | None:
    bundled = resource_path(TIRE_REPORT_TEMPLATE_PATH)
    if bundled.exists():
        return bundled
    external = app_dir() / TIRE_REPORT_TEMPLATE_PATH
    if external.exists():
        return external
    desktop_template = Path(DEFAULT_TIRE_PPT_TEMPLATE)
    if desktop_template.exists():
        return desktop_template
    return None


def monthly_report_template_path() -> Path | None:
    bundled = resource_path(MONTHLY_REPORT_TEMPLATE_ASSET)
    if bundled.exists():
        return bundled
    external = app_dir() / MONTHLY_REPORT_TEMPLATE_ASSET
    if external.exists():
        return external
    desktop_template = Path(DEFAULT_MONTHLY_TEMPLATE)
    if desktop_template.exists():
        return desktop_template
    return None


def tire_equipment_report_data(repo: Repository, equipment_id: int) -> dict:
    equipment = repo.equipment_by_id(equipment_id)
    if not equipment:
        raise ValueError("No se encontro el equipo seleccionado.")
    code = str(equipment["code"] or "").strip().upper()
    description = equipment_description_for(code, equipment["description"])
    rows = [row for row in repo.tire_rows("Todas") if row.equipment_code == code]
    summary = tire_report_summary(rows)
    tire_ids = {row.id for row in rows}
    events = [event for event in repo.tire_events() if int(event["tire_id"]) in tire_ids]
    return {
        "equipment": equipment,
        "code": code,
        "description": description,
        "rows": rows,
        "summary": summary,
        "events": events,
    }


def tire_equipment_ppt_notes(data: dict) -> str:
    rows: list[TireRow] = data["rows"]
    summary = data["summary"]
    events = data["events"]
    tread_values = [row.tread_current for row in rows if row.tread_current > 0]
    pressure_values = [row.pressure_current for row in rows if row.pressure_current > 0]
    avg_tread = sum(tread_values) / len(tread_values) if tread_values else 0
    avg_pressure = sum(pressure_values) / len(pressure_values) if pressure_values else 0
    total_cost = sum(parse_float(event["cost"], 0) or 0 for event in events)
    lines = [
        "KPI LLANTAS",
        f"Registradas: {summary['total']} | Criticas: {summary['critical']} | Proximas: {summary['soon']} | Revision: {summary['review']} | OK: {summary['ok']}",
        f"Vida promedio: {float(summary['avg_life']):.1f}% | Horas restantes prom.: {float(summary['avg_remaining']):.1f}",
        f"Piso promedio: {avg_tread:.1f} mm | Presion promedio: {avg_pressure:.0f} PSI | Costo eventos: ${total_cost:,.2f}",
        "",
        "DETALLE CAPTURADO",
    ]
    severity = {"CRITICA": 0, "PROXIMA": 1, "REVISION": 2, "OK": 3, "ALMACEN": 4, "BAJA": 5}
    detail_rows = sorted(rows, key=lambda row: (severity.get(row.control_status, 9), row.position, row.tire_code))[:6]
    if detail_rows:
        for row in detail_rows:
            lines.append(
                f"{row.position or '-'} {row.tire_code}: H{row.install_meter:.1f}->{row.current_meter:.1f}, "
                f"uso {row.hours_used:.1f}h, vida {row.life_percent:.0f}%, piso {row.tread_current:.1f}mm, "
                f"{row.control_status}."
            )
    else:
        lines.append("Sin llantas capturadas para este equipo.")
    recent_events = events[:3]
    if recent_events:
        lines.extend(["", "ULTIMOS MOVIMIENTOS"])
        for event in recent_events:
            lines.append(
                f"{event['event_date']} {event['event_type']} {event['position'] or ''} "
                f"H{parse_float(event['meter'], 0) or 0:.1f} piso {parse_float(event['tread_mm'], 0) or 0:.1f}mm. "
                f"{str(event['notes'] or '')[:80]}"
            )
    return "\n".join(lines)


def set_ppt_text(shape, text: str, font_size: float | None = None, bold: bool | None = None, color: str | None = None) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    text_frame = shape.text_frame
    text_frame.clear()
    for idx, line in enumerate(str(text).splitlines() or [""]):
        paragraph = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        run = paragraph.add_run()
        run.text = line
        if font_size is not None:
            run.font.size = Pt(font_size)
        if bold is not None:
            run.font.bold = bold
        if color:
            clean = color.strip().lstrip("#")
            run.font.color.rgb = RGBColor(int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16))


def set_first_ppt_text_containing(slide, needle: str, text: str, font_size: float | None = None, bold: bool | None = None, color: str | None = None) -> bool:
    needle_key = normalize_import_key(needle)
    for shape in iter_ppt_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and needle_key in normalize_import_key(shape.text):
            set_ppt_text(shape, text, font_size, bold, color)
            return True
    return False


def remove_ppt_shape(shape) -> None:
    element = shape._element
    element.getparent().remove(element)


def create_tire_ppt_fallback(data: dict) -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    cover_bar = cover.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, 0, Inches(2.0), Inches(8.2), Inches(1.55))
    cover_bar.fill.solid()
    cover_bar.fill.fore_color.rgb = RGBColor(11, 47, 111)
    title = cover.shapes.add_textbox(0, Inches(2.0), Inches(8.3), Inches(1.2))
    set_ppt_text(title, "Llantas providencia", 34, True, "FFFFFF")
    subtitle = cover.shapes.add_textbox(Inches(2.2), Inches(4.28), Inches(7.5), Inches(0.75))
    set_ppt_text(subtitle, f"{data['description'] or data['code']}", 28, True, "FFFFFF")
    logo = resource_path(LOGO_PATH)
    if logo.exists():
        cover.shapes.add_picture(str(logo), Inches(6.58), Inches(0.16), width=Inches(3.0))

    detail = prs.slides.add_slide(blank)
    header = detail.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.33), 0, Inches(9.67), Inches(0.67))
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(229, 231, 235)
    set_ppt_text(header, f"{MONTH_NAMES[date.today().month - 1].upper()} {date.today().year}", 20, True, "111827")
    side = detail.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, 0, 0, Inches(0.58), Inches(7.5))
    side.fill.solid()
    side.fill.fore_color.rgb = RGBColor(11, 47, 111)
    code_box = detail.shapes.add_textbox(Inches(3.0), Inches(0.72), Inches(4.7), Inches(0.6))
    set_ppt_text(code_box, f"{data['code']}\n{data['description']}", 20, True, "0B2F6F")
    note_box = detail.shapes.add_textbox(Inches(5.0), Inches(1.25), Inches(4.8), Inches(2.2))
    set_ppt_text(note_box, tire_equipment_ppt_notes(data), 11, False, "111827")
    if logo.exists():
        detail.shapes.add_picture(str(logo), Inches(0.66), Inches(0.68), width=Inches(1.95))
    return prs


def tire_photo_boxes(slide) -> list[tuple[int, int, int, int]]:
    boxes: list[tuple[int, int, int, int]] = []
    for shape in list(slide.shapes):
        if shape.top < 1_000_000:
            continue
        if shape.shape_type in {MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP}:
            boxes.append((shape.left, shape.top, shape.width, shape.height))
            remove_ppt_shape(shape)
    boxes.sort(key=lambda item: (item[1], item[0]))
    return boxes


def cover_image_for_ppt(source: Path, box: tuple[int, int, int, int], tmp_dir: Path, index: int) -> Path:
    _left, _top, width, height = box
    target_ratio = max(width, 1) / max(height, 1)
    with Image.open(source) as original:
        image = ImageOps.exif_transpose(original).convert("RGB")
        source_ratio = image.width / max(image.height, 1)
        if source_ratio > target_ratio:
            new_width = int(image.height * target_ratio)
            left = max((image.width - new_width) // 2, 0)
            image = image.crop((left, 0, left + new_width, image.height))
        elif source_ratio < target_ratio:
            new_height = int(image.width / target_ratio)
            top = max((image.height - new_height) // 2, 0)
            image = image.crop((0, top, image.width, top + new_height))
        output = tmp_dir / f"llanta_foto_{index}.jpg"
        image.save(output, "JPEG", quality=92)
    return output


def add_ppt_photo_or_placeholder(slide, photo_path: Path | None, box: tuple[int, int, int, int], tmp_dir: Path, index: int) -> None:
    left, top, width, height = box
    if photo_path and photo_path.exists():
        prepared = cover_image_for_ppt(photo_path, box, tmp_dir, index)
        slide.shapes.add_picture(str(prepared), left, top, width=width, height=height)
        return
    placeholder = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, top, width, height)
    placeholder.fill.solid()
    placeholder.fill.fore_color.rgb = RGBColor(241, 245, 249)
    placeholder.line.color.rgb = RGBColor(148, 163, 184)
    label = slide.shapes.add_textbox(left, top + int(height * 0.42), width, int(height * 0.2))
    set_ppt_text(label, f"Foto {index}", 16, True, "64748B")


def export_tire_equipment_report_pptx(repo: Repository, path: Path, equipment_id: int, photo_paths: list[Path] | None = None) -> None:
    data = tire_equipment_report_data(repo, equipment_id)
    template = tire_report_template_path()
    prs = Presentation(str(template)) if template else create_tire_ppt_fallback(data)
    if len(prs.slides) < 2:
        prs = create_tire_ppt_fallback(data)

    month_label = f"{MONTH_NAMES[date.today().month - 1].upper()} {date.today().year}"
    cover_title = "Llantas providencia"
    equipment_title = data["description"] or data["code"]
    detail_title = f"{data['code']}\n{data['description']}"
    set_first_ppt_text_containing(prs.slides[0], "Llantas providencia", cover_title, 36, True, "FFFFFF")
    set_first_ppt_text_containing(prs.slides[0], "RETROEXCAVADORA 009", equipment_title, 28, True, "FFFFFF")
    set_first_ppt_text_containing(prs.slides[1], "FEBRERO 2025", month_label, 20, True, "111827")
    set_first_ppt_text_containing(prs.slides[1], "RE-009", detail_title, 22, True, "0B2F6F")
    if not set_first_ppt_text_containing(prs.slides[1], "Llega con llantas", tire_equipment_ppt_notes(data), 11, False, "111827"):
        note_box = prs.slides[1].shapes.add_textbox(4_514_849, 1_091_489, 4_505_325, 2_031_325)
        set_ppt_text(note_box, tire_equipment_ppt_notes(data), 11, False, "111827")

    boxes = tire_photo_boxes(prs.slides[1])
    if not boxes:
        boxes = [
            (647701, 1295400, 3390899, 1734031),
            (647701, 3066569, 3390899, 1734031),
            (4791075, 3142769, 4010025, 1734031),
            (661108, 4853836, 3377492, 1699364),
            (4772025, 5000483, 3990975, 1781317),
        ]
    path.parent.mkdir(parents=True, exist_ok=True)
    photos = [Path(item) for item in (photo_paths or [])]
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        for idx, box in enumerate(boxes[:5], 1):
            photo = photos[idx - 1] if idx - 1 < len(photos) else None
            add_ppt_photo_or_placeholder(prs.slides[1], photo, box, tmp_dir, idx)
        prs.save(str(path))


def export_work_order_list_excel(rows, path: Path, filters: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Ordenes"
    ws["A1"] = "Listado filtrado de ordenes de trabajo"
    ws["A2"] = f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws["A3"] = " | ".join(f"{key}: {value or 'Todos'}" for key, value in filters.items())
    headers = [
        "OT",
        "Fecha",
        "Equipo",
        "Descripcion",
        "Componente",
        "Mecanico",
        "Ayudante",
        "Prioridad",
        "Tipo",
        "Atributo",
        "Servicio maq.",
        "Servicio tractos",
        "Estatus",
        "Req. ligadas",
        "Falla reportada",
        "Correccion",
    ]
    ws.append(headers)
    for row in rows:
        ws.append(
            [
                row["order_number"],
                row["work_date"],
                row["equipment_code"],
                row["equipment_description"],
                row["component_name"],
                row["mechanic"],
                row["assistant"],
                row["priority"],
                row["maintenance_type"],
                row["attribute"],
                row["service_machinery"],
                row["service_tractos"],
                row["status"],
                row["requisition_count"],
                row["reported_failure"],
                row["correction"],
            ]
        )
    status = wb.create_sheet("Resumen")
    status["A1"] = "Resumen de ordenes"
    status["A2"] = f"Total: {len(rows)}"
    status.append([])
    status.append(["Estatus", "Cantidad"])
    totals: dict[str, int] = {}
    for row in rows:
        key = row["status"] or "Sin estatus"
        totals[key] = totals.get(key, 0) + 1
    for key, value in sorted(totals.items()):
        status.append([key, value])
    style_list_workbook(wb)
    wb.save(path)


def export_requisition_list_excel(repo: Repository, rows, path: Path, filters: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Requisiciones"
    ws["A1"] = "Listado filtrado de requisiciones"
    ws["A2"] = f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws["A3"] = " | ".join(f"{key}: {value or 'Todos'}" for key, value in filters.items())
    ws.append(["Folio", "Fecha", "OT", "Equipo", "Area", "Prioridad", "Estatus", "Partidas", "Notas"])
    for row in rows:
        ws.append(
            [
                row["folio"],
                row["request_date"],
                row["work_order_number"],
                row["equipment"],
                row["request_area"],
                row["priority"],
                row["status"],
                row["items"],
                row["notes"],
            ]
        )

    parts = wb.create_sheet("Partidas")
    parts["A1"] = "Partidas de requisiciones filtradas"
    parts["A2"] = f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    parts["A3"] = f"Folios: {len(rows)}"
    parts.append(["Folio", "Cantidad", "Unidad", "No. parte", "Descripcion"])
    for row in rows:
        for item in repo.requisition_items(row["id"]):
            parts.append(
                [
                    row["folio"],
                    item["quantity"],
                    item["unit"],
                    item["part_number"],
                    item["description"],
                ]
            )

    summary = wb.create_sheet("Resumen")
    summary["A1"] = "Resumen de requisiciones"
    summary["A2"] = f"Total: {len(rows)}"
    summary.append([])
    summary.append(["Estatus", "Cantidad"])
    totals: dict[str, int] = {}
    empty_count = 0
    for row in rows:
        key = row["status"] or "Sin estatus"
        totals[key] = totals.get(key, 0) + 1
        if int(row["items"] or 0) == 0:
            empty_count += 1
    for key, value in sorted(totals.items()):
        summary.append([key, value])
    summary.append(["Sin partidas", empty_count])
    style_list_workbook(wb)
    wb.save(path)


def export_inconsistency_report_excel(repo: Repository, path: Path, start: str, end: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    details = repo.system_inconsistency_details(start, end)
    wb = Workbook()
    summary = wb.active
    summary.title = "Resumen"
    summary["A1"] = "Revision de inconsistencias"
    summary["A2"] = f"Periodo: {parse_date(start) or start} a {parse_date(end) or end}"
    summary["A3"] = f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    summary.append(["Nivel", "Modulo", "Hallazgos"])
    counts: dict[tuple[str, str], int] = {}
    for item in details:
        key = (item["level"], item["module"])
        counts[key] = counts.get(key, 0) + 1
    for (level, module), total in sorted(counts.items(), key=lambda item: (item[0][0], item[0][1])):
        summary.append([level, module, total])

    detail_sheet = wb.create_sheet("Detalle")
    detail_sheet["A1"] = "Detalle de inconsistencias"
    detail_sheet["A2"] = f"Periodo: {parse_date(start) or start} a {parse_date(end) or end}"
    detail_sheet["A3"] = "Usa el modulo indicado para corregir cada registro."
    detail_sheet.append(["Nivel", "Modulo", "Registro", "Detalle", "Accion sugerida", "Destino", "Id destino"])
    for item in details:
        detail_sheet.append(
            [
                item["level"],
                item["module"],
                item["record"],
                item["detail"],
                item["action"],
                item["target_type"],
                item["target_id"],
            ]
        )
    style_list_workbook(wb, "9F1239")
    wb.save(path)


def availability_condition_fill(condition: str) -> str:
    text = normalize_meter_type(condition)
    if "FUERA" in text or "NO DISPONIBLE" in text:
        return "FF0000"
    if "OPERATIVA" in text or "STAND BY" in text or "REPARACION" in text:
        return "FFFF00"
    if "DISPONIBLE" in text:
        return "28F22A"
    return "FFFFFF"


def availability_condition_pdf_color(condition: str):
    return colors.HexColor(f"#{availability_condition_fill(condition)}")


def availability_rows_grouped(rows) -> list[tuple[str, list]]:
    grouped: list[tuple[str, list]] = []
    current_category = None
    current_rows: list = []
    for row in rows:
        category = str(row["category"] or "").strip().upper()
        if category != current_category:
            if current_category is not None:
                grouped.append((current_category, current_rows))
            current_category = category
            current_rows = []
        current_rows.append(row)
    if current_category is not None:
        grouped.append((current_category, current_rows))
    return grouped


def export_availability_report_excel(
    repo: Repository,
    path: Path,
    project_title: str | None = None,
    left_title: str | None = None,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    rows = repo.availability_rows()
    wb = Workbook()
    ws = wb.active
    ws.title = "Disponibilidad"
    ws.sheet_view.view = "pageBreakPreview"
    ws.freeze_panes = "A3"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_LEGAL
    ws.page_setup.fitToWidth = 2
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.15
    ws.page_margins.right = 0.15
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25
    ws.col_breaks.append(Break(id=4))

    blue_fill = PatternFill("solid", fgColor="1F4E78")
    title_fill = PatternFill("solid", fgColor="2F5597")
    green_fill = PatternFill("solid", fgColor="28F22A")
    yellow_fill = PatternFill("solid", fgColor="FFF79A")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    title_font = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
    header_font = Font(name="Segoe UI", size=10, color="FFFFFF")
    category_font = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF")
    cell_font = Font(name="Segoe UI", size=10, color="000000")

    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 20
    for column, width in {"A": 31, "B": 11, "C": 27, "D": 102}.items():
        ws.column_dimensions[column].width = width

    for cell in ws[1]:
        cell.fill = title_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.font = title_font
    ws["B1"] = left_title or repo.setting("DISPONIBILIDAD_LEFT_TITLE", AVAILABILITY_REPORT_LEFT_TITLE)
    ws["C1"] = project_title or repo.setting("DISPONIBILIDAD_PROJECT", AVAILABILITY_REPORT_PROJECT)
    ws.merge_cells("C1:D1")
    logo = resource_path(LOGO_PATH)
    if logo.exists():
        try:
            image = ExcelImage(str(logo))
            image.width = 106
            image.height = 32
            ws.add_image(image, "A1")
        except Exception:
            ws["A1"] = "MGA"
    else:
        ws["A1"] = "MGA"

    headers = ["EQUIPO", "No ECO", "CONDICION", "OBSERVACIONES"]
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col_idx, value=header)
        cell.fill = blue_fill
        cell.font = header_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    row_idx = 3
    for category, category_rows in availability_rows_grouped(rows):
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=4)
        category_cell = ws.cell(row=row_idx, column=1, value=category)
        category_cell.fill = blue_fill
        category_cell.font = category_font
        category_cell.border = border
        category_cell.alignment = Alignment(horizontal="center", vertical="center")
        for col_idx in range(1, 5):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = blue_fill
            cell.border = border
        ws.row_dimensions[row_idx].height = 18
        row_idx += 1
        for item in category_rows:
            values = [item["equipment"], item["eco"], item["condition"], item["observations"]]
            obs_len = len(str(item["observations"] or ""))
            ws.row_dimensions[row_idx].height = 17 if obs_len <= 72 else 31
            for col_idx, value in enumerate(values, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = border
                cell.font = cell_font
                cell.alignment = Alignment(
                    horizontal="center" if col_idx in (2, 3) else "left",
                    vertical="center",
                    wrap_text=True,
                )
                if col_idx == 3:
                    cell.fill = PatternFill("solid", fgColor=availability_condition_fill(str(item["condition"] or "")))
                elif col_idx == 4 and int(item["highlight_observation"] or 0):
                    cell.fill = yellow_fill
                else:
                    cell.fill = white_fill if col_idx != 3 else green_fill
            row_idx += 1

    for row in ws.iter_rows(min_row=1, max_row=max(row_idx - 1, 2), min_col=1, max_col=4):
        for cell in row:
            cell.border = border
    ws.print_area = f"A1:D{max(row_idx - 1, 2)}"
    wb.save(path)


def pdf_wrap_lines(c: pdf_canvas.Canvas, text: str, width: float, font_name: str, font_size: float) -> list[str]:
    raw = str(text or "")
    if not raw:
        return [""]
    lines: list[str] = []
    for paragraph in raw.splitlines() or [""]:
        words = paragraph.split()
        if not words:
            lines.append("")
            continue
        current = words[0]
        for word in words[1:]:
            candidate = f"{current} {word}"
            if c.stringWidth(candidate, font_name, font_size) <= width:
                current = candidate
            else:
                lines.append(current)
                current = word
        lines.append(current)
    return lines


def draw_availability_pdf_cell(
    c: pdf_canvas.Canvas,
    text: str,
    x: float,
    top: float,
    width: float,
    height: float,
    fill,
    font_size: float = 7.2,
    bold: bool = False,
    align: str = "left",
    text_color=colors.black,
) -> None:
    y = top - height
    c.setFillColor(fill)
    c.setStrokeColor(colors.black)
    c.rect(x, y, width, height, fill=1, stroke=1)
    font_name = "Helvetica-Bold" if bold else "Helvetica"
    c.setFont(font_name, font_size)
    c.setFillColor(text_color)
    if align == "center":
        lines = pdf_wrap_lines(c, text, width - 6, font_name, font_size)
        line_height = font_size + 1.2
        start_y = y + (height + (len(lines) - 1) * line_height) / 2 - font_size * 0.35
        for line_idx, line in enumerate(lines[: max(1, int(height // line_height) + 1)]):
            c.drawCentredString(x + width / 2, start_y - (line_idx * line_height), line)
    else:
        lines = pdf_wrap_lines(c, text, width - 6, font_name, font_size)
        line_height = font_size + 1.2
        start_y = top - 4 - font_size
        for line_idx, line in enumerate(lines[: max(1, int((height - 4) // line_height))]):
            c.drawString(x + 3, start_y - (line_idx * line_height), line)


def export_availability_report_pdf(
    repo: Repository,
    path: Path,
    project_title: str | None = None,
    left_title: str | None = None,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    rows = repo.availability_rows()
    page_size = landscape(legal)
    width, height = page_size
    c = pdf_canvas.Canvas(str(path), pagesize=page_size)
    margin_x = 14
    top_margin = 14
    table_width = width - (margin_x * 2)
    col_widths = [table_width * 0.18, table_width * 0.06, table_width * 0.17, table_width * 0.59]
    blue = colors.HexColor("#1F4E78")
    title_blue = colors.HexColor("#2F5597")
    yellow = colors.HexColor("#FFF79A")
    white = colors.white
    project = project_title or repo.setting("DISPONIBILIDAD_PROJECT", AVAILABILITY_REPORT_PROJECT)
    left = left_title or repo.setting("DISPONIBILIDAD_LEFT_TITLE", AVAILABILITY_REPORT_LEFT_TITLE)
    logo = resource_path(LOGO_PATH)
    page_no = 1

    def draw_page_header() -> float:
        top = height - top_margin
        title_height = 32
        draw_availability_pdf_cell(c, "", margin_x, top, table_width, title_height, title_blue)
        if logo.exists():
            try:
                c.drawImage(str(logo), margin_x + 4, top - 30, width=96, height=28, preserveAspectRatio=True, mask="auto")
            except Exception:
                c.setFont("Helvetica-Bold", 10)
                c.setFillColor(colors.white)
                c.drawString(margin_x + 5, top - 20, "MGA")
        c.setFont("Helvetica-Bold", 15)
        c.setFillColor(colors.white)
        c.drawCentredString(margin_x + table_width / 2, top - 21, project)
        c.setFont("Helvetica-Bold", 13)
        c.drawCentredString(margin_x + col_widths[0] + (col_widths[1] / 2), top - 21, left)
        top -= title_height
        x = margin_x
        for header, col_w in zip(["EQUIPO", "No ECO", "CONDICION", "OBSERVACIONES"], col_widths):
            draw_availability_pdf_cell(c, header, x, top, col_w, 18, blue, font_size=8.5, bold=False, align="center", text_color=colors.white)
            x += col_w
        return top - 18

    top = draw_page_header()
    bottom_limit = 16
    for category, category_rows in availability_rows_grouped(rows):
        needed = 18
        if top - needed < bottom_limit:
            c.setFont("Helvetica", 7)
            c.setFillColor(colors.HexColor("#808080"))
            c.drawRightString(width - margin_x, 7, f"Pagina {page_no}")
            c.showPage()
            page_no += 1
            top = draw_page_header()
        draw_availability_pdf_cell(c, category, margin_x, top, table_width, 18, blue, font_size=8.5, bold=True, align="center", text_color=colors.white)
        top -= 18
        for item in category_rows:
            obs = str(item["observations"] or "")
            obs_lines = pdf_wrap_lines(c, obs, col_widths[3] - 6, "Helvetica", 7.1)
            row_height = max(16, min(34, 9 + (len(obs_lines) * 8.2)))
            if top - row_height < bottom_limit:
                c.setFont("Helvetica", 7)
                c.setFillColor(colors.HexColor("#808080"))
                c.drawRightString(width - margin_x, 7, f"Pagina {page_no}")
                c.showPage()
                page_no += 1
                top = draw_page_header()
                draw_availability_pdf_cell(c, category, margin_x, top, table_width, 18, blue, font_size=8.5, bold=True, align="center", text_color=colors.white)
                top -= 18
            x = margin_x
            draw_availability_pdf_cell(c, item["equipment"], x, top, col_widths[0], row_height, white, font_size=7.5)
            x += col_widths[0]
            draw_availability_pdf_cell(c, item["eco"], x, top, col_widths[1], row_height, white, font_size=7.5, align="center")
            x += col_widths[1]
            draw_availability_pdf_cell(
                c,
                item["condition"],
                x,
                top,
                col_widths[2],
                row_height,
                availability_condition_pdf_color(str(item["condition"] or "")),
                font_size=7.3,
                align="center",
            )
            x += col_widths[2]
            obs_fill = yellow if int(item["highlight_observation"] or 0) else white
            draw_availability_pdf_cell(c, obs, x, top, col_widths[3], row_height, obs_fill, font_size=7.1)
            top -= row_height
    c.setFont("Helvetica", 7)
    c.setFillColor(colors.HexColor("#808080"))
    c.drawRightString(width - margin_x, 7, f"Pagina {page_no}")
    c.save()


def export_excel(repo: Repository, path: Path, start: str, end: str, preventive_start: str | None = None, preventive_end: str | None = None) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "KPI"
    data = repo.dashboard(start, end)
    ws["A1"] = f"Reporte KPI Mantenimiento {repo.setting('UNIDAD', 'Providencia')}"
    ws["A1"].font = Font(size=16, bold=True)
    ws["A2"] = f"Periodo: {start} a {end}"
    rows = [
        ("Disponibilidad", data["availability"], "%"),
        ("Utilizacion", data["utilization"], "%"),
        ("TMEF / MTBF", data["tmef"], "h"),
        ("TMPR / MTTR", data["tmpr"], "h"),
        ("Cumplimiento PM", data["pm_compliance"], "%"),
        ("Cumplimiento plan", data["schedule_compliance"], "%"),
        ("Horas trabajadas", data["worked"], "h"),
        ("Horas MP", data["mp"], "h"),
        ("Horas MC", data["mc"], "h"),
        ("Aceite", data["oil"], "L"),
    ]
    ws.append([])
    ws.append(["Indicador", "Valor", "Unidad"])
    for item in rows:
        ws.append(item)
    for cell in ws[4]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")

    captures = wb.create_sheet("Capturas")
    headers = [
        "Fecha", "Turno", "Equipo", "Descripcion", "Componente", "HI", "HF", "Trabajadas",
        "MP", "MC", "Stand By", "Paradas", "Aceite total", "15W40", "HCO ISO 68",
        "SAE 30", "SAE 50", "85W140", "ALMO", "Refrigerante",
        "Falla", "Desgaste", "Estatus", "Observaciones",
    ]
    captures.append(headers)
    for row in repo.capture_rows(start, end):
        captures.append([
            row["work_date"], row["shift"], row["code"], row["description"], row["component"],
            row["hi"], row["hf"], row["worked_hours"], row["mp_hours"], row["mc_hours"],
            row["standby_hours"], row["stops"], row["oil_liters"],
            row["oil_motor_15w40"], row["oil_hco_iso68"], row["oil_trans_sae30"],
            row["oil_sae50"], row["oil_85w140"], row["almo_liters"], row["coolant_liters"],
            row["fault"], row["wear"], row["status"], row["observations"],
        ])
    for cell in captures[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")

    services = wb.create_sheet("Preventivos")
    service_start = preventive_start or start
    service_end = preventive_end or end
    build_preventive_schedule_sheet(services, repo.service_rows(), service_start, service_end, repo.setting("UNIDAD", "Providencia"))
    for group in ("Equipos de Barrenacion", "Equipos de Rezagado"):
        report = repo.kpi_report(group, start, end)
        sheet = wb.create_sheet(group.replace("Equipos de ", "KPI "))
        sheet.append([group])
        sheet.append([f"Periodo: {start} a {end}", "", "", "", "", "", "", "", "", "", "", "", ""])
        sheet.append(["# Eco", "Equipo", "Hrs Periodo", "Hrs MP", "Hrs MC", "Hrs Trab", "# Paradas", "% Disp", "% Util", "TMEF", "TMPR", "Confiabilidad", "Estatus"])
        for row in report["rows"]:
            sheet.append([
                row.code,
                row.description,
                row.period_hours,
                row.mp_hours,
                row.mc_hours,
                row.worked_hours,
                row.stops,
                row.availability,
                row.utilization,
                row.tmef,
                row.tmpr,
                row.reliability,
                row.status,
            ])
        totals = report["totals"]
        sheet.append([
            "",
            f"Total {len(report['rows'])} equipos",
            totals["period"],
            totals["mp"],
            totals["mc"],
            totals["worked"],
            totals["stops"],
            totals["availability"],
            totals["utilization"],
            totals["tmef"],
            totals["tmpr"],
            totals["reliability"],
            "",
        ])
        sheet["A1"].font = Font(size=16, bold=True)
        for cell in sheet[3]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="D9EAF7")

    tires = wb.create_sheet("Llantas")
    tires.append(["Control y vida util de llantas"])
    tires["A1"].font = Font(size=16, bold=True)
    tires.append([])
    tires.append([
        "Serie", "Equipo", "Posicion", "Marca", "Modelo", "Medida", "Fecha montaje",
        "Hor. montaje", "Hor. actual", "Horas uso", "Vida objetivo", "Hrs restantes", "% vida",
        "Piso inicial", "Piso actual", "% piso", "Presion PSI", "Condicion", "Recomendacion", "Estatus", "Notas",
    ])
    for row in repo.tire_rows("Todas"):
        tires.append([
            row.tire_code,
            row.equipment_code,
            row.position,
            row.brand,
            row.model,
            row.size,
            row.install_date,
            row.install_meter,
            row.current_meter,
            row.hours_used,
            row.target_life_hours,
            row.life_remaining_hours,
            row.life_percent,
            row.tread_initial,
            row.tread_current,
            row.tread_remaining_percent if row.tread_initial > 0 and row.tread_current > 0 else "",
            row.pressure_current,
            row.control_status,
            row.recommendation,
            row.status,
            row.notes,
        ])
    for cell in tires[3]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")

    tire_history = wb.create_sheet("Historial Llantas")
    tire_history.append(["Fecha", "Serie", "Evento", "Equipo", "Posicion", "Horometro", "Piso mm", "Presion PSI", "Costo", "Notas"])
    for row in repo.tire_events():
        tire_history.append([
            row["event_date"],
            row["tire_code"],
            row["event_type"],
            row["equipment_code"],
            row["position"],
            row["meter"],
            row["tread_mm"],
            row["pressure_psi"],
            row["cost"],
            row["notes"],
        ])
    for cell in tire_history[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")

    work_orders = wb.create_sheet("Ordenes Trabajo")
    work_orders.append([
        "No. OT", "Fecha", "Equipo", "Modelo", "Supervisor", "Mecanico",
        "Ayudante", "Inicio", "Termino", "Tiempo est.", "Turno", "Ubicacion",
        "Prioridad", "Tipo mantenimiento", "Atributo", "Estatus", "Falla reportada",
    ])
    for row in repo.work_order_rows(start, end):
        work_orders.append([
            row["order_number"],
            row["work_date"],
            row["equipment_code"],
            row["equipment_model"],
            row["supervisor"],
            row["mechanic"],
            row["assistant"],
            row["start_time"],
            row["end_time"],
            row["estimated_time"],
            row["shift"],
            row["location"],
            row["priority"],
            row["maintenance_type"],
            row["attribute"],
            row["status"],
            row["reported_failure"],
        ])
    for cell in work_orders[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")

    filters = wb.create_sheet("Filtros Servicio")
    filters.append(["Equipo", "Descripcion equipo", "Servicio", "Tipo", "No. parte", "Donaldson", "Descripcion", "Cantidad", "Unidad", "Notas"])
    for row in repo.filter_parts():
        filters.append([
            row["equipment_code"],
            row["equipment_description"],
            row["service_interval"],
            row["item_type"],
            row["part_number"],
            row["donaldson_part"],
            row["description"],
            row["quantity"],
            row["unit"],
            row["notes"],
        ])
    for cell in filters[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
    for sheet in wb.worksheets:
        for col in sheet.columns:
            if sheet.title == "Preventivos" and col[0].column >= 5:
                width = 12 if sheet.max_column <= 16 else 4.2
            else:
                width = min(max(len(str(cell.value or "")) for cell in col) + 2, 45)
            sheet.column_dimensions[get_column_letter(col[0].column)].width = width
            for cell in col:
                if sheet.title == "Preventivos" and cell.row == 3 and cell.column >= 5:
                    continue
                cell.alignment = Alignment(vertical="top", wrap_text=True)
    wb.save(path)


def export_preventive_schedule_excel(
    repo: Repository,
    path: Path,
    start: str,
    end: str,
    meter_type: str | list[str] | tuple[str, ...] | set[str] | None = None,
    families: str | list[str] | tuple[str, ...] | set[str] | None = None,
    equipment_id: int | None = None,
    equipment_label: str | None = None,
) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Preventivos"
    build_preventive_schedule_sheet(
        ws,
        repo.service_rows(meter_type, families, equipment_id),
        start,
        end,
        repo.setting("UNIDAD", "Providencia"),
        meter_type,
        families,
        equipment_label,
    )
    for col in ws.columns:
        width = 12 if col[0].column >= 5 and ws.max_column <= 16 else 4.2 if col[0].column >= 5 else min(max(len(str(cell.value or "")) for cell in col) + 2, 45)
        ws.column_dimensions[get_column_letter(col[0].column)].width = width
        for cell in col:
            if cell.row == 3 and cell.column >= 5:
                continue
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    wb.save(path)


def build_preventive_schedule_sheet(
    ws,
    rows: list[ServiceRow],
    start: str,
    end: str,
    unit: str,
    meter_type: str | list[str] | tuple[str, ...] | set[str] | None = None,
    families: str | list[str] | tuple[str, ...] | set[str] | None = None,
    equipment_label: str | None = None,
) -> None:
    mode, slots = schedule_slots(start, end)
    planned_rows = planned_service_rows(rows, start, end)
    last_col = 4 + len(slots)
    period_label = schedule_period_label(start, end)
    blue = PatternFill("solid", fgColor="9CC2E5")
    dark_blue = PatternFill("solid", fgColor="5B9BD5")
    weekend = PatternFill("solid", fgColor="FCE4D6")
    urgent = PatternFill("solid", fgColor="F4B183")
    done = PatternFill("solid", fgColor="C6E0B4")
    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(4, last_col))
    ws.cell(1, 1, unit.upper()).font = Font(bold=True, size=12)
    ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
    if last_col >= 5:
        ws.merge_cells(start_row=1, start_column=5, end_row=1, end_column=last_col)
        ws.cell(1, 5, period_label).fill = dark_blue
        ws.cell(1, 5).font = Font(bold=True)
        ws.cell(1, 5).alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    filter_text = service_filter_summary(meter_type, families, equipment_label)
    filter_label = "" if not filter_text else f" | {filter_text}"
    ws.cell(2, 1, f"Programador De Mantenimiento Preventivo | {start} a {end}{filter_label}")
    ws.cell(2, 1).font = Font(bold=True, size=13)
    ws.cell(2, 1).alignment = Alignment(horizontal="center", vertical="center")

    headers = ["MAQUINA", "ACTIVIDAD", "FRECUENCIA", "FECHA INICIO"]
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(3, col_idx, header)
        cell.fill = blue
        cell.font = Font(bold=True, size=9)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    for offset, (_slot_day, label, is_weekend) in enumerate(slots, 5):
        cell = ws.cell(3, offset, label)
        cell.fill = weekend if is_weekend else blue
        cell.font = Font(bold=True, size=7, color="C00000" if is_weekend else "000000")
        cell.alignment = Alignment(text_rotation=90 if mode == "day" else 0, horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[3].height = 78
    ws.freeze_panes = "E4"
    ws.auto_filter.ref = f"A3:{get_column_letter(last_col)}3"
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 13

    if not planned_rows:
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=last_col)
        cell = ws.cell(4, 1, "Sin preventivos programados en el periodo seleccionado.")
        cell.font = Font(italic=True, color="666666")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
        return

    for row_idx, (row, projected_day) in enumerate(planned_rows, 4):
        values = [row.equipment_code, service_activity(row), service_frequency(row), row.projected_date or ""]
        for col_idx, value in enumerate(values, 1):
            cell = ws.cell(row_idx, col_idx, value)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.font = Font(size=8)
        for col_idx, (slot_day, _label, is_weekend) in enumerate(slots, 5):
            cell = ws.cell(row_idx, col_idx, "")
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if is_weekend:
                cell.fill = PatternFill("solid", fgColor="FFF2CC")
            if slot_matches(mode, projected_day, slot_day):
                cell.value = "X"
                cell.fill = urgent if row.status in ("VENCIDO", "URGENTE") else done
                cell.font = Font(bold=True, size=9)

def pdf_escape(value) -> str:
    return (
        str(value if value is not None else "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("\n", "<br/>")
    )


def executive_status_counts(rows, value_getter) -> dict[str, int]:
    counts: dict[str, int] = {}
    for row in rows:
        status = normalize_meter_type(value_getter(row)) or "SIN ESTATUS"
        counts[status] = counts.get(status, 0) + 1
    return counts


def executive_table(rows: list[list], col_widths: list[float], styles, header_bg: str = MGA_BLUE) -> Table:
    formatted = []
    for row_idx, row in enumerate(rows):
        style = styles["ExecTableHeader"] if row_idx == 0 else styles["ExecTableCell"]
        formatted.append([Paragraph(pdf_escape(cell), style) for cell in row])
    table = Table(formatted, colWidths=col_widths, repeatRows=1, hAlign="LEFT")
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(header_bg)),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CBD5E1")),
                ("BOX", (0, 0), (-1, -1), 0.45, colors.HexColor("#94A3B8")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    return table


def executive_metric_cards(metrics: list[dict], page_width: float, styles) -> Table:
    columns = 4
    col_width = page_width / columns
    rows = []
    for start_idx in range(0, len(metrics), columns):
        chunk = metrics[start_idx : start_idx + columns]
        while len(chunk) < columns:
            chunk.append({"label": "", "value": "", "note": "", "bg": "#FFFFFF"})
        rows.append(
            [
                Paragraph(
                    (
                        f"<b>{pdf_escape(item['label'])}</b><br/>"
                        f"<font size='15'>{pdf_escape(item['value'])}</font><br/>"
                        f"<font size='7'>{pdf_escape(item.get('note', ''))}</font>"
                    ),
                    styles["ExecMetric"],
                )
                for item in chunk
            ]
        )
    table = Table(rows, colWidths=[col_width] * columns, hAlign="LEFT")
    table_style = [
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]
    for row_idx, row in enumerate(rows):
        for col_idx, _cell in enumerate(row):
            bg = metrics[row_idx * columns + col_idx].get("bg", "#FFFFFF") if row_idx * columns + col_idx < len(metrics) else "#FFFFFF"
            table_style.append(("BACKGROUND", (col_idx, row_idx), (col_idx, row_idx), colors.HexColor(bg)))
    table.setStyle(TableStyle(table_style))
    return table


def executive_monthly_data(repo: Repository, year: int, month: int) -> dict:
    start, end = month_bounds_for(year, month)
    dashboard = repo.dashboard(start, end)
    barrenacion = repo.kpi_report("Equipos de Barrenacion", start, end)
    rezagado = repo.kpi_report("Equipos de Rezagado", start, end)
    oil = repo.oil_report(start, end)
    alerts = repo.system_alerts(start, end)
    service_rows = repo.service_rows()
    planned_services = planned_service_rows(service_rows, start, end)
    work_orders = repo.work_order_rows(start, end)
    requisitions = repo.requisition_rows(start, end)
    service_counts = executive_status_counts(service_rows, lambda row: row.status)
    planned_counts = executive_status_counts((row for row, _day in planned_services), lambda row: row.status)
    work_order_counts = executive_status_counts(work_orders, lambda row: row["status"])
    requisition_counts = executive_status_counts(requisitions, lambda row: row["status"])
    alert_counts = executive_status_counts(alerts, lambda row: row[0])
    oil_rows: list[OilEquipmentRow] = []
    for group_rows in oil["groups"].values():
        oil_rows.extend(group_rows)
    focus_rows = sorted(
        list(barrenacion["rows"]) + list(rezagado["rows"]),
        key=lambda row: (row.availability, row.utilization, -row.mc_hours),
    )[:10]
    top_oil_rows = sorted(oil_rows, key=oil_report_row_total, reverse=True)[:10]
    return {
        "start": start,
        "end": end,
        "dashboard": dashboard,
        "barrenacion": barrenacion,
        "rezagado": rezagado,
        "oil": oil,
        "alerts": alerts,
        "service_rows": service_rows,
        "planned_services": planned_services,
        "work_orders": work_orders,
        "requisitions": requisitions,
        "service_counts": service_counts,
        "planned_counts": planned_counts,
        "work_order_counts": work_order_counts,
        "requisition_counts": requisition_counts,
        "alert_counts": alert_counts,
        "focus_rows": focus_rows,
        "top_oil_rows": top_oil_rows,
    }


def executive_recommendations(repo: Repository, data: dict) -> list[str]:
    dashboard = data["dashboard"]
    target_availability = parse_float(repo.setting("META_DISPONIBILIDAD", "85"), 85) or 85
    target_utilization = parse_float(repo.setting("META_UTILIZACION", "75"), 75) or 75
    target_tmef = parse_float(repo.setting("META_TMEF", "8"), 8) or 8
    target_tmpr = parse_float(repo.setting("META_TMPR", "4"), 4) or 4
    target_pm_compliance = parse_float(repo.setting("META_CUMPLIMIENTO_PM", "90"), 90) or 90
    target_schedule_compliance = parse_float(repo.setting("META_CUMPLIMIENTO_PLAN", "90"), 90) or 90
    recommendations = []
    if dashboard["availability"] < target_availability:
        recommendations.append("Priorizar equipos con mayor MC para recuperar disponibilidad contra meta.")
    if dashboard["utilization"] < target_utilization:
        recommendations.append("Validar horas trabajadas y stand by; la utilizacion esta por debajo de meta.")
    if dashboard["tmef"] < target_tmef:
        recommendations.append("Revisar fallas repetitivas: el TMEF esta por debajo de la meta configurada.")
    if dashboard["tmpr"] > target_tmpr:
        recommendations.append("Reducir tiempos de reparacion revisando refacciones criticas y tiempos de diagnostico.")
    if dashboard["pm_compliance"] < target_pm_compliance:
        recommendations.append("Cerrar preventivos dentro de su fecha objetivo para recuperar el cumplimiento PM.")
    if dashboard["schedule_compliance"] < target_schedule_compliance:
        recommendations.append("Alinear el plan semanal con OT terminadas y responsables antes del cierre del periodo.")
    if data["service_counts"].get("VENCIDO", 0):
        recommendations.append("Atender preventivos vencidos antes de programar nuevos trabajos no criticos.")
    if data["planned_counts"].get("URGENTE", 0):
        recommendations.append("Programar preventivos urgentes dentro del mes y confirmar OT/requisiciones ligadas.")
    without_items = sum(1 for row in data["requisitions"] if int(row["items"] or 0) == 0)
    if without_items:
        recommendations.append("Completar partidas de requisiciones sin detalle antes de imprimir o surtir.")
    if data["alert_counts"].get("ALTA", 0):
        recommendations.append("Cerrar las alertas altas desde el tablero KPI usando el boton Atender alerta.")
    if not recommendations:
        recommendations.append("Sin desviaciones criticas; mantener captura diaria y seguimiento semanal.")
    return recommendations[:6]


def executive_pdf_footer(title: str, period: str):
    def draw_footer(c: pdf_canvas.Canvas, doc) -> None:
        c.saveState()
        c.setStrokeColor(colors.HexColor("#CBD5E1"))
        c.line(doc.leftMargin, 0.45 * inch, landscape(letter)[0] - doc.rightMargin, 0.45 * inch)
        c.setFont("Helvetica", 7)
        c.setFillColor(colors.HexColor("#64748B"))
        c.drawString(doc.leftMargin, 0.30 * inch, f"{title} | {period}")
        c.drawRightString(landscape(letter)[0] - doc.rightMargin, 0.30 * inch, f"Pagina {doc.page}")
        c.restoreState()

    return draw_footer


def export_executive_monthly_report_pdf(repo: Repository, path: Path, year: int, month: int) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    month_name = MONTH_NAMES[month - 1]
    data = executive_monthly_data(repo, year, month)
    start, end = data["start"], data["end"]
    dashboard = data["dashboard"]
    page_width = landscape(letter)[0] - (0.7 * inch)
    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(letter),
        rightMargin=0.35 * inch,
        leftMargin=0.35 * inch,
        topMargin=0.35 * inch,
        bottomMargin=0.55 * inch,
    )
    styles = getSampleStyleSheet()
    styles.add(
        ParagraphStyle(
            "ExecTitle",
            parent=styles["Title"],
            fontName="Helvetica-Bold",
            fontSize=18,
            leading=21,
            textColor=colors.HexColor(MGA_BLUE),
            alignment=1,
            spaceAfter=4,
        )
    )
    styles.add(
        ParagraphStyle(
            "ExecSubtitle",
            parent=styles["Normal"],
            fontSize=9,
            leading=11,
            textColor=colors.HexColor("#475569"),
            alignment=1,
            spaceAfter=10,
        )
    )
    styles.add(
        ParagraphStyle(
            "ExecSection",
            parent=styles["Heading2"],
            fontName="Helvetica-Bold",
            fontSize=11,
            leading=13,
            textColor=colors.HexColor(MGA_BLUE),
            spaceBefore=8,
            spaceAfter=5,
        )
    )
    styles.add(
        ParagraphStyle(
            "ExecTableHeader",
            parent=styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=7,
            leading=8,
            textColor=colors.white,
            alignment=1,
        )
    )
    styles.add(
        ParagraphStyle(
            "ExecTableCell",
            parent=styles["Normal"],
            fontSize=7,
            leading=8.5,
            textColor=colors.HexColor("#243244"),
        )
    )
    styles.add(
        ParagraphStyle(
            "ExecMetric",
            parent=styles["Normal"],
            fontSize=8,
            leading=12,
            textColor=colors.HexColor("#243244"),
            alignment=1,
        )
    )
    styles.add(
        ParagraphStyle(
            "ExecNote",
            parent=styles["Normal"],
            fontSize=8,
            leading=10,
            textColor=colors.HexColor("#475569"),
        )
    )

    target_availability = parse_float(repo.setting("META_DISPONIBILIDAD", "85"), 85) or 85
    target_utilization = parse_float(repo.setting("META_UTILIZACION", "75"), 75) or 75
    target_tmef = parse_float(repo.setting("META_TMEF", "8"), 8) or 8
    target_tmpr = parse_float(repo.setting("META_TMPR", "4"), 4) or 4
    target_pm_compliance = parse_float(repo.setting("META_CUMPLIMIENTO_PM", "90"), 90) or 90
    target_schedule_compliance = parse_float(repo.setting("META_CUMPLIMIENTO_PLAN", "90"), 90) or 90
    oil_total = oil_report_total(data["oil"]["totals"])
    req_without_items = sum(1 for row in data["requisitions"] if int(row["items"] or 0) == 0)

    story = [
        Paragraph(f"Reporte Ejecutivo Mensual - {pdf_escape(repo.setting('UNIDAD', 'Providencia'))}", styles["ExecTitle"]),
        Paragraph(
            f"{month_name} {year} | Periodo {start} a {end} | Generado {datetime.now().strftime('%Y-%m-%d %H:%M')}",
            styles["ExecSubtitle"],
        ),
    ]
    metrics = [
        {
            "label": "Disponibilidad",
            "value": f"{dashboard['availability']:.1f}%",
            "note": f"Meta {target_availability:.1f}%",
            "bg": "#EAFBF9" if dashboard["availability"] >= target_availability else "#FFE4E6",
        },
        {
            "label": "Utilizacion",
            "value": f"{dashboard['utilization']:.1f}%",
            "note": f"Meta {target_utilization:.1f}%",
            "bg": "#EAFBF9" if dashboard["utilization"] >= target_utilization else "#FFF7ED",
        },
        {
            "label": "TMEF / MTBF",
            "value": f"{dashboard['tmef']:.1f} h",
            "note": f"Meta {target_tmef:.1f} h",
            "bg": "#EAFBF9" if dashboard["tmef"] >= target_tmef else "#FFF7ED",
        },
        {
            "label": "TMPR / MTTR",
            "value": f"{dashboard['tmpr']:.1f} h",
            "note": f"Meta {target_tmpr:.1f} h",
            "bg": "#EAFBF9" if dashboard["tmpr"] <= target_tmpr else "#FFE4E6",
        },
        {
            "label": "Cumplimiento PM",
            "value": f"{dashboard['pm_compliance']:.1f}%",
            "note": f"Meta {target_pm_compliance:.1f}% | {dashboard['completed_pm_on_time']}/{dashboard['planned_pm']} a tiempo",
            "bg": "#EAFBF9" if dashboard["pm_compliance"] >= target_pm_compliance else "#FFF7ED",
        },
        {
            "label": "Cumpl. plan",
            "value": f"{dashboard['schedule_compliance']:.1f}%",
            "note": f"Meta {target_schedule_compliance:.1f}%",
            "bg": "#EAFBF9" if dashboard["schedule_compliance"] >= target_schedule_compliance else "#FFF7ED",
        },
        {"label": "Horas trabajadas", "value": f"{dashboard['worked']:.1f}", "note": f"Capturas {dashboard['captures']}", "bg": "#EEF2FF"},
        {"label": "Horas MP", "value": f"{dashboard['mp']:.1f}", "note": "Mantenimiento programado", "bg": "#F8FAFC"},
        {"label": "Horas MC", "value": f"{dashboard['mc']:.1f}", "note": "Mantenimiento correctivo", "bg": "#FFF7ED" if dashboard["mc"] else "#F8FAFC"},
        {"label": "Aceites", "value": f"{oil_total:.1f} L", "note": "Motor / HCO / SAE", "bg": "#ECFEFF"},
    ]
    story.append(executive_metric_cards(metrics, page_width, styles))

    story.append(Paragraph("Resumen ejecutivo", styles["ExecSection"]))
    summary_rows = [
        ["Modulo", "Indicador", "Resultado", "Observacion"],
        ["Alertas", "Altas / medias / bajas", f"{data['alert_counts'].get('ALTA', 0)} / {data['alert_counts'].get('MEDIA', 0)} / {data['alert_counts'].get('BAJA', 0)}", "Atender primero alertas altas del tablero KPI."],
        ["Preventivos", "Cumpl. PM / vencidos / urgentes", f"{dashboard['pm_compliance']:.1f}% / {data['service_counts'].get('VENCIDO', 0)} / {data['service_counts'].get('URGENTE', 0)}", f"{dashboard['completed_pm']} de {dashboard['planned_pm']} preventivo(s) ejecutado(s) en el periodo."],
        ["Plan semanal", "Cumplimiento del plan", f"{dashboard['schedule_compliance']:.1f}%", "Se basa en OT preventivas terminadas contra las planificadas; si no hay OT, usa preventivos ejecutados."],
        ["Ordenes de trabajo", "Total / abiertas / terminadas", f"{len(data['work_orders'])} / {data['work_order_counts'].get('ABIERTA', 0) + data['work_order_counts'].get('EN PROCESO', 0)} / {data['work_order_counts'].get('TERMINADA', 0)}", "Incluye OT del periodo seleccionado."],
        ["Requisiciones", "Total / abiertas / sin partidas", f"{len(data['requisitions'])} / {data['requisition_counts'].get('ABIERTA', 0) + data['requisition_counts'].get('AUTORIZADA', 0)} / {req_without_items}", "Dar seguimiento a surtido y partidas pendientes."],
        ["Aceites", "Total mensual", f"{oil_total:.1f} L", "Consumo agrupado por equipos de barrenacion, rezagado y utilitario."],
    ]
    story.append(executive_table(summary_rows, [1.35 * inch, 2.05 * inch, 1.95 * inch, 4.95 * inch], styles))

    story.append(Paragraph("Acciones recomendadas", styles["ExecSection"]))
    rec_rows = [["#", "Accion"]]
    for idx, item in enumerate(executive_recommendations(repo, data), 1):
        rec_rows.append([idx, item])
    story.append(executive_table(rec_rows, [0.35 * inch, 9.95 * inch], styles, "#0F766E"))

    story.append(Paragraph("KPI por familia", styles["ExecSection"]))
    kpi_rows = [["Familia", "Equipos", "Hrs periodo", "Hrs trab.", "MP", "MC", "Disp.", "Util.", "TMEF", "TMPR", "Conf."]]
    for label, report in (("Barrenacion", data["barrenacion"]), ("Rezagado", data["rezagado"])):
        totals = report["totals"]
        kpi_rows.append(
            [
                label,
                len(report["rows"]),
                f"{totals['period']:.1f}",
                f"{totals['worked']:.1f}",
                f"{totals['mp']:.1f}",
                f"{totals['mc']:.1f}",
                f"{totals['availability']:.1f}%",
                f"{totals['utilization']:.1f}%",
                f"{totals['tmef']:.1f}",
                f"{totals['tmpr']:.1f}",
                f"{totals['reliability']:.0f}%",
            ]
        )
    story.append(executive_table(kpi_rows, [1.15 * inch, 0.55 * inch, 0.85 * inch, 0.85 * inch, 0.65 * inch, 0.65 * inch, 0.72 * inch, 0.72 * inch, 0.65 * inch, 0.65 * inch, 0.65 * inch], styles))

    story.append(Paragraph("Alertas principales", styles["ExecSection"]))
    alert_rows = [["Nivel", "Modulo", "Detalle", "Accion sugerida"]]
    for alert in data["alerts"][:8]:
        alert_rows.append([alert[0], alert[1], alert[2], alert[3]])
    story.append(executive_table(alert_rows, [0.75 * inch, 1.35 * inch, 4.45 * inch, 3.75 * inch], styles, "#9F1239"))

    story.append(PageBreak())
    story.append(Paragraph("Equipos a revisar por KPI", styles["ExecSection"]))
    focus_rows = [["Equipo", "Descripcion", "Disp.", "Util.", "MP", "MC", "Paradas", "Estatus"]]
    for row in data["focus_rows"]:
        focus_rows.append(
            [
                row.code,
                row.description,
                f"{row.availability:.1f}%",
                f"{row.utilization:.1f}%",
                f"{row.mp_hours:.1f}",
                f"{row.mc_hours:.1f}",
                row.stops,
                row.status,
            ]
        )
    if len(focus_rows) == 1:
        focus_rows.append(["-", "Sin equipos con datos KPI en el periodo.", "", "", "", "", "", ""])
    story.append(executive_table(focus_rows, [0.8 * inch, 2.65 * inch, 0.65 * inch, 0.65 * inch, 0.6 * inch, 0.6 * inch, 0.65 * inch, 1.05 * inch], styles))

    story.append(Paragraph("Preventivos del mes", styles["ExecSection"]))
    service_rows = [["Equipo", "Componente", "Tipo", "Actual", "Proximo", "Restan", "Fecha", "Estatus"]]
    for row, projected_day in data["planned_services"][:12]:
        service_rows.append(
            [
                row.equipment_code,
                row.component,
                row.meter_type,
                f"{row.current_meter:.1f}",
                f"{row.next_service_meter:.1f}",
                f"{row.hours_remaining:.1f}",
                projected_day.isoformat(),
                row.status,
            ]
        )
    if len(service_rows) == 1:
        service_rows.append(["-", "Sin preventivos proyectados dentro del mes.", "", "", "", "", "", ""])
    story.append(executive_table(service_rows, [0.8 * inch, 1.55 * inch, 1.05 * inch, 0.75 * inch, 0.75 * inch, 0.65 * inch, 0.75 * inch, 0.75 * inch], styles, "#B45309"))

    story.append(Paragraph("Ordenes y requisiciones", styles["ExecSection"]))
    order_rows = [["OT", "Fecha", "Equipo", "Tipo", "Mecanico", "Estatus", "Req."]]
    for row in data["work_orders"][:10]:
        order_rows.append(
            [
                row["order_number"],
                row["work_date"],
                row["equipment_code"],
                row["maintenance_type"],
                row["mechanic"],
                row["status"],
                row["requisition_count"],
            ]
        )
    if len(order_rows) == 1:
        order_rows.append(["-", "Sin OT del mes.", "", "", "", "", ""])
    story.append(executive_table(order_rows, [1.15 * inch, 0.78 * inch, 0.85 * inch, 1.1 * inch, 1.3 * inch, 1.0 * inch, 0.5 * inch], styles))

    req_rows = [["Folio", "Fecha", "Equipo", "Area", "Prioridad", "Estatus", "Partidas"]]
    for row in data["requisitions"][:10]:
        req_rows.append([row["folio"], row["request_date"], row["equipment"], row["request_area"], row["priority"], row["status"], row["items"]])
    if len(req_rows) == 1:
        req_rows.append(["-", "Sin requisiciones del mes.", "", "", "", "", ""])
    story.append(Spacer(1, 0.08 * inch))
    story.append(executive_table(req_rows, [1.05 * inch, 0.78 * inch, 1.25 * inch, 1.15 * inch, 0.95 * inch, 0.95 * inch, 0.6 * inch], styles, "#475569"))

    story.append(Paragraph("Consumo de aceites", styles["ExecSection"]))
    oil_rows = [["Grupo / equipo", "Motor 15W40", "ISO 68", "SAE 30", "SAE 50", "85W140", "Total"]]
    for group_name in OIL_REPORT_GROUPS:
        totals = data["oil"]["group_totals"].get(group_name, {})
        if totals:
            oil_rows.append(
                [
                    group_name,
                    f"{totals['oil_motor_15w40']:.1f}",
                    f"{totals['oil_hco_iso68']:.1f}",
                    f"{totals['oil_trans_sae30']:.1f}",
                    f"{totals['oil_sae50']:.1f}",
                    f"{totals['oil_85w140']:.1f}",
                    f"{oil_report_total(totals):.1f}",
                ]
            )
    for row in data["top_oil_rows"][:5]:
        oil_rows.append(
            [
                f"{row.code} - {row.description}",
                f"{row.oil_motor_15w40:.1f}",
                f"{row.oil_hco_iso68:.1f}",
                f"{row.oil_trans_sae30:.1f}",
                f"{row.oil_sae50:.1f}",
                f"{row.oil_85w140:.1f}",
                f"{oil_report_row_total(row):.1f}",
            ]
        )
    story.append(executive_table(oil_rows, [2.6 * inch, 1.0 * inch, 0.8 * inch, 0.8 * inch, 0.8 * inch, 0.8 * inch, 0.8 * inch], styles, "#0F766E"))

    title = "Reporte ejecutivo mensual"
    period = f"{month_name} {year}"
    footer = executive_pdf_footer(title, period)
    doc.build(story, onFirstPage=footer, onLaterPages=footer)


def export_pdf(repo: Repository, path: Path, start: str, end: str, preventive_start: str | None = None, preventive_end: str | None = None) -> None:
    doc = SimpleDocTemplate(str(path), pagesize=landscape(letter), rightMargin=0.35 * inch, leftMargin=0.35 * inch, topMargin=0.35 * inch, bottomMargin=0.35 * inch)
    styles = getSampleStyleSheet()
    data = repo.dashboard(start, end)
    story = [
        Paragraph(f"Reporte KPI Mantenimiento {repo.setting('UNIDAD', 'Providencia')}", styles["Title"]),
        Paragraph(f"Periodo: {start} a {end}", styles["Normal"]),
        Spacer(1, 0.15 * inch),
    ]
    kpi_col_width = (landscape(letter)[0] - (0.7 * inch)) / 10
    kpi_table = Table(
        [
            ["Disp.", "Util.", "TMEF/MTBF", "TMPR/MTTR", "Cumpl. PM", "Cumpl. plan", "Horas Trab.", "MP", "MC", "Aceite L"],
            [
                f"{data['availability']:.1f}%",
                f"{data['utilization']:.1f}%",
                f"{data['tmef']:.1f}",
                f"{data['tmpr']:.1f}",
                f"{data['pm_compliance']:.1f}%",
                f"{data['schedule_compliance']:.1f}%",
                f"{data['worked']:.1f}",
                f"{data['mp']:.1f}",
                f"{data['mc']:.1f}",
                f"{data['oil']:.1f}",
            ],
        ],
        colWidths=[kpi_col_width] * 10,
    )
    kpi_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9EAF7")),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
    ]))
    service_start = preventive_start or start
    service_end = preventive_end or end
    story.extend([kpi_table, PageBreak()])
    story.extend(build_preventive_schedule_pdf(repo.service_rows(), service_start, service_end, styles, repo.setting("UNIDAD", "Providencia")))
    doc.build(story)


def export_preventive_schedule_pdf(
    repo: Repository,
    path: Path,
    start: str,
    end: str,
    meter_type: str | list[str] | tuple[str, ...] | set[str] | None = None,
    families: str | list[str] | tuple[str, ...] | set[str] | None = None,
    equipment_id: int | None = None,
    equipment_label: str | None = None,
) -> None:
    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(letter),
        rightMargin=0.35 * inch,
        leftMargin=0.35 * inch,
        topMargin=0.35 * inch,
        bottomMargin=0.35 * inch,
    )
    styles = getSampleStyleSheet()
    doc.build(
        build_preventive_schedule_pdf(
            repo.service_rows(meter_type, families, equipment_id),
            start,
            end,
            styles,
            repo.setting("UNIDAD", "Providencia"),
            meter_type,
            families,
            equipment_label,
        )
    )


def normalize_choice(value: str) -> str:
    return "".join(ch for ch in (value or "").upper() if ch.isalnum())


def work_order_value(row, key: str) -> str:
    value = row[key]
    if value is None:
        return ""
    if isinstance(value, float):
        return "" if value == 0 else f"{value:g}"
    return str(value)


def safe_file_part(value: str) -> str:
    text = (value or "").strip()
    cleaned = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in text)
    while "__" in cleaned:
        cleaned = cleaned.replace("__", "_")
    return cleaned.strip("_") or "archivo"


def work_order_output_dir() -> Path:
    folder = app_dir() / "Ordenes_trabajo"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def work_order_file_path(row, extension: str) -> Path:
    order_number = safe_file_part(work_order_value(row, "order_number"))
    work_date = safe_file_part(work_order_value(row, "work_date"))
    equipment = safe_file_part(work_order_value(row, "equipment_number") or row["equipment_code"])
    parts = [part for part in (order_number, work_date, equipment) if part]
    return work_order_output_dir() / f"{'_'.join(parts)}.{extension.lstrip('.')}"


def work_order_list_file_path(start: str | None, end: str | None) -> Path:
    start_part = safe_file_part(parse_date(start) or "todo")
    end_part = safe_file_part(parse_date(end) or "todo")
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    return work_order_output_dir() / f"Listado_OT_{start_part}_{end_part}_{stamp}.xlsx"


def filter_request_output_dir() -> Path:
    folder = app_dir() / "Solicitudes_refacciones"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def filter_request_file_path(context: dict, extension: str) -> Path:
    equipment = context["equipment"]
    request_date = safe_file_part(context.get("request_date", today_iso()))
    code = safe_file_part(equipment["code"] if equipment else "SIN_EQUIPO")
    service = safe_file_part(context.get("service_interval", "SERVICIO"))
    return filter_request_output_dir() / f"Solicitud_Refacciones_{code}_{service}_{request_date}.{extension.lstrip('.')}"


def requisition_output_dir() -> Path:
    folder = app_dir() / "Requisiciones"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def requisition_file_path(row, extension: str) -> Path:
    folio = safe_file_part(row["folio"])
    equipment = safe_file_part(row["equipment"] or "SIN_EQUIPO")
    request_date = safe_file_part(row["request_date"] or today_iso())
    return requisition_output_dir() / f"Requisicion_{folio}_{equipment}_{request_date}.{extension.lstrip('.')}"


def requisition_list_file_path(start: str | None, end: str | None) -> Path:
    start_part = safe_file_part(parse_date(start) or "todo")
    end_part = safe_file_part(parse_date(end) or "todo")
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    return requisition_output_dir() / f"Listado_Requisiciones_{start_part}_{end_part}_{stamp}.xlsx"


def requisition_pdf_template_path() -> Path | None:
    asset_name = Path(REQUISITION_PDF_TEMPLATE_ASSET).name
    candidates = [
        resource_path(REQUISITION_PDF_TEMPLATE_ASSET),
        app_dir() / REQUISITION_PDF_TEMPLATE_ASSET,
        app_dir() / "assets" / asset_name,
        Path(__file__).resolve().parent / REQUISITION_PDF_TEMPLATE_ASSET,
        Path(DEFAULT_REQUISITION_PDF_TEMPLATE),
    ]
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


def monthly_report_output_dir() -> Path:
    folder = app_dir() / "Reportes_mensuales"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def availability_report_output_dir() -> Path:
    folder = app_dir() / "Disponibilidad"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def inconsistency_report_output_dir() -> Path:
    folder = app_dir() / "Revision_inconsistencias"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def equipment_history_output_dir() -> Path:
    folder = app_dir() / "Historiales_equipo"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def equipment_history_file_path(equipment, start: str, end: str, extension: str = "xlsx") -> Path:
    code = safe_file_part(equipment["code"] if equipment else "SIN_EQUIPO")
    suffix = extension.lstrip(".")
    return equipment_history_output_dir() / f"Historial_{code}_{safe_file_part(start)}_{safe_file_part(end)}.{suffix}"


def preventive_schedule_output_dir() -> Path:
    folder = app_dir() / "Cronogramas_preventivos"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def weekly_plan_output_dir() -> Path:
    folder = app_dir() / "Planes_semanales"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def weekly_plan_file_path(start: str, end: str, extension: str = "xlsx") -> Path:
    return weekly_plan_output_dir() / f"Plan_Semanal_{safe_file_part(start)}_{safe_file_part(end)}.{extension.lstrip('.')}"


def tire_report_output_dir() -> Path:
    folder = app_dir() / "Reportes_llantas"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def tire_report_file_path(extension: str = "xlsx", filter_label: str = "Todas") -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    return tire_report_output_dir() / f"Reporte_Llantas_{safe_file_part(filter_label)}_{stamp}.{extension.lstrip('.')}"


def tire_equipment_report_file_path(equipment_code: str, extension: str = "pptx") -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    return tire_report_output_dir() / f"Reporte_Llantas_{safe_file_part(equipment_code or 'Equipo')}_{stamp}.{extension.lstrip('.')}"


def monthly_report_file_path(year: int, month: int) -> Path:
    month_name = MONTH_NAMES[month - 1]
    return monthly_report_output_dir() / f"Reporte_Mensual_{safe_file_part(month_name)}_{year}.pptx"


def executive_monthly_report_file_path(year: int, month: int) -> Path:
    month_name = MONTH_NAMES[month - 1]
    return monthly_report_output_dir() / f"Reporte_Ejecutivo_{safe_file_part(month_name)}_{year}.pdf"


def oil_report_file_path(year: int, month: int, extension: str) -> Path:
    month_name = MONTH_NAMES[month - 1]
    return monthly_report_output_dir() / f"KPI_Aceites_{safe_file_part(month_name)}_{year}.{extension.lstrip('.')}"


def availability_report_file_path(extension: str) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    return availability_report_output_dir() / f"Disponibilidad_Equipos_{stamp}.{extension.lstrip('.')}"


def inconsistency_report_file_path(start: str, end: str) -> Path:
    start_part = safe_file_part(parse_date(start) or "inicio")
    end_part = safe_file_part(parse_date(end) or "fin")
    return inconsistency_report_output_dir() / f"Revision_Inconsistencias_{start_part}_a_{end_part}.xlsx"


def backup_output_dir() -> Path:
    folder = app_dir() / "Backups"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def backup_files(repo: Repository, limit: int | None = None) -> list[Path]:
    files = sorted(
        backup_output_dir().glob(f"{repo.path.stem}_*.db"),
        key=lambda item: item.stat().st_mtime,
        reverse=True,
    )
    return files[:limit] if limit else files


def create_database_backup(repo: Repository, reason: str = "manual", once_per_day: bool = False) -> Path:
    folder = backup_output_dir()
    now = datetime.now()
    reason_part = safe_file_part(reason)
    prefix = f"{repo.path.stem}_{reason_part}_{now.strftime('%Y%m%d')}"
    if once_per_day:
        existing = sorted(folder.glob(f"{prefix}_*.db"), key=lambda item: item.stat().st_mtime, reverse=True)
        if existing:
            return existing[0]
    path = folder / f"{prefix}_{now.strftime('%H%M%S')}.db"
    backup_conn = sqlite3.connect(path)
    try:
        repo.conn.backup(backup_conn)
        integrity = backup_conn.execute("PRAGMA integrity_check").fetchone()[0]
        if str(integrity).lower() != "ok":
            raise sqlite3.DatabaseError(f"Respaldo con integridad invalida: {integrity}")
    finally:
        backup_conn.close()
    backups = backup_files(repo)
    for old_backup in backups[30:]:
        try:
            old_backup.unlink()
        except OSError:
            pass
    return path


def draw_box(c: pdf_canvas.Canvas, x: float, top: float, w: float, h: float, fill=None, stroke=1) -> None:
    y = landscape(letter)[1] - top - h
    if fill:
        c.setFillColor(fill)
        c.rect(x, y, w, h, fill=1, stroke=stroke)
        c.setFillColor(colors.black)
    else:
        c.rect(x, y, w, h, fill=0, stroke=stroke)


def draw_text(c: pdf_canvas.Canvas, text: str, x: float, top: float, size: float = 6.2, bold: bool = False, align: str = "left") -> None:
    c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
    y = landscape(letter)[1] - top - size
    if align == "center":
        c.drawCentredString(x, y, text)
    elif align == "right":
        c.drawRightString(x, y, text)
    else:
        c.drawString(x, y, text)


def draw_wrapped(c: pdf_canvas.Canvas, text: str, x: float, top: float, w: float, h: float, size: float = 6.2) -> None:
    c.setFont("Helvetica", size)
    words = (text or "").replace("\n", " \n ").split()
    lines: list[str] = []
    current = ""
    for word in words:
        if word == "\n":
            lines.append(current)
            current = ""
            continue
        candidate = f"{current} {word}".strip()
        if c.stringWidth(candidate, "Helvetica", size) <= w - 8:
            current = candidate
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    max_lines = max(int((h - 4) // (size + 2)), 1)
    y = landscape(letter)[1] - top - size - 4
    for line in lines[:max_lines]:
        c.drawString(x + 4, y, line)
        y -= size + 2


def draw_wrapped_center(c: pdf_canvas.Canvas, text: str, x: float, top: float, w: float, h: float, size: float = 6.2, bold: bool = False, color=colors.black) -> None:
    c.setFillColor(color)
    c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
    words = (text or "").split()
    lines: list[str] = []
    current = ""
    for word in words:
        candidate = f"{current} {word}".strip()
        if c.stringWidth(candidate, "Helvetica-Bold" if bold else "Helvetica", size) <= w - 4:
            current = candidate
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    if not lines:
        return
    line_h = size + 2
    y = landscape(letter)[1] - top - (h - len(lines) * line_h) / 2 - size
    for line in lines[: max(int(h // line_h), 1)]:
        c.drawCentredString(x + w / 2, y, line)
        y -= line_h
    c.setFillColor(colors.black)


def draw_field(c: pdf_canvas.Canvas, label: str, value: str, x: float, top: float, label_w: float, value_w: float, h: float = 15, fill=False) -> None:
    draw_text(c, label, x + label_w - 3, top + 4, 5.6, bold=True, align="right")
    draw_box(c, x + label_w, top, value_w, h, colors.lightgrey if fill else None)
    draw_wrapped(c, value, x + label_w + 2, top + 2, value_w - 4, h - 2, 6.2)


def draw_option_row(c: pdf_canvas.Canvas, label: str, options: list[str], selected: str, x: float, top: float, w: float, h: float = 15, label_x: float = 52) -> None:
    draw_text(c, label, label_x + 95, top + 5, 5.8, bold=True, align="right")
    option_w = w / len(options)
    selected_key = normalize_choice(selected)
    for idx, option in enumerate(options):
        ox = x + option_w * idx
        draw_box(c, ox, top, option_w, h)
        draw_text(c, option.upper(), ox + option_w / 2, top + 5, 5.1, align="center")
        if normalize_choice(option) == selected_key:
            draw_text(c, "X", ox + option_w - 9, top + 5, 7, bold=True, align="center")


def export_filter_request_excel(repo: Repository, context: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    equipment = context["equipment"]
    rows = context["rows"]
    wb = Workbook()
    ws = wb.active
    ws.title = "Solicitud"

    blue = "0B2E83"
    red = "D71920"
    light = "E8EEF8"
    border = Border(
        left=Side(style="thin", color="A6A6A6"),
        right=Side(style="thin", color="A6A6A6"),
        top=Side(style="thin", color="A6A6A6"),
        bottom=Side(style="thin", color="A6A6A6"),
    )
    for col, width in enumerate([14, 15, 16, 22, 22, 42, 10, 10, 32], start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 40
    logo = resource_path(LOGO_PATH)
    if logo.exists():
        image = ExcelImage(str(logo))
        image.width = 95
        image.height = 42
        ws.add_image(image, "A1")

    ws.merge_cells("B1:I1")
    ws["B1"] = "SOLICITUD DE REFACCIONES A ALMACEN"
    ws["B1"].font = Font(size=16, bold=True, color=blue)
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("A2:I2")
    ws["A2"] = f"MGA Mantenimiento - {repo.setting('UNIDAD', 'Providencia')}"
    ws["A2"].font = Font(bold=True, color=red)
    ws["A2"].alignment = Alignment(horizontal="center")

    info = [
        ("Fecha solicitud", context.get("request_date", "")),
        ("Solicitante", context.get("requester", "")),
        ("Equipo", equipment["code"]),
        ("Descripcion", equipment["description"]),
        ("Servicio", context.get("service_interval", "")),
        ("Estatus", "Solicitud para almacen"),
    ]
    start_row = 4
    for idx, (label, value) in enumerate(info):
        row_idx = start_row + idx // 2
        col = 1 if idx % 2 == 0 else 5
        ws.cell(row_idx, col, label).font = Font(bold=True, color=blue)
        ws.cell(row_idx, col + 1, value)
        for cidx in (col, col + 1):
            ws.cell(row_idx, cidx).border = border
            ws.cell(row_idx, cidx).alignment = Alignment(vertical="center")
        ws.cell(row_idx, col).fill = PatternFill("solid", fgColor=light)

    header_row = 9
    headers = ["Equipo", "Servicio", "Tipo", "No. parte", "Donaldson", "Descripcion", "Cantidad", "Unidad", "Notas"]
    ws.append([])
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(header_row, col, header)
        cell.fill = PatternFill("solid", fgColor=blue)
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    for idx, row in enumerate(rows, start=header_row + 1):
        values = [
            row["equipment_code"],
            row["service_interval"],
            row["item_type"],
            row["part_number"],
            row["donaldson_part"],
            row["description"],
            row["quantity"],
            row["unit"],
            row["notes"],
        ]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(idx, col, value)
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.row_dimensions[idx].height = 28

    footer_row = header_row + len(rows) + 3
    for col, label in zip((2, 4, 6), ("SOLICITA", "REVISA", "AUTORIZA ALMACEN")):
        ws.cell(footer_row, col, "____________________________")
        ws.cell(footer_row + 1, col, label)
        ws.cell(footer_row + 1, col).font = Font(bold=True, color=blue)
        ws.cell(footer_row + 1, col).alignment = Alignment(horizontal="center")
    wb.save(path)


def export_filter_request_pdf(repo: Repository, context: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    equipment = context["equipment"]
    rows = context["rows"]
    width, height = landscape(letter)
    c = pdf_canvas.Canvas(str(path), pagesize=landscape(letter))

    c.setFillColor(colors.white)
    c.rect(0, 0, width, height, fill=1, stroke=0)
    c.setFillColor(colors.HexColor("#F2F4F7"))
    c.rect(24, 24, width - 48, height - 48, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.rect(34, height - 96, width - 68, 62, fill=1, stroke=0)

    logo = resource_path(LOGO_PATH)
    if logo.exists():
        c.drawImage(str(logo), 46, height - 82, width=90, height=38, preserveAspectRatio=True, mask="auto")
    c.setFillColor(colors.HexColor(MGA_BLUE))
    c.setFont("Helvetica-Bold", 16)
    c.drawCentredString(width / 2, height - 58, "SOLICITUD DE REFACCIONES A ALMACEN")
    c.setFillColor(colors.HexColor(MGA_RED))
    c.setFont("Helvetica-Bold", 9)
    c.drawCentredString(width / 2, height - 75, f"MGA Mantenimiento - {repo.setting('UNIDAD', 'Providencia')}")

    top = 112
    draw_box(c, 34, top, width - 68, 70, colors.white)
    metadata = [
        ("Fecha solicitud", context.get("request_date", "")),
        ("Solicitante", context.get("requester", "")),
        ("Equipo", equipment["code"]),
        ("Descripcion", equipment["description"]),
        ("Servicio", context.get("service_interval", "")),
        ("Estatus", "Solicitud para almacen"),
    ]
    for idx, (label, value) in enumerate(metadata):
        col = idx % 3
        row = idx // 3
        x = 48 + col * 245
        y = top + 16 + row * 28
        draw_text(c, label, x, y, 7, bold=True)
        draw_text(c, str(value), x + 82, y, 8)

    table_top = 205
    x = 34
    col_widths = [58, 52, 62, 78, 78, 222, 44, 44, 102]
    headers = ["Equipo", "Servicio", "Tipo", "No. parte", "Donaldson", "Descripcion", "Cant.", "Unidad", "Notas"]
    c.setFillColor(colors.HexColor(MGA_BLUE))
    c.rect(x, height - table_top - 20, sum(col_widths), 20, fill=1, stroke=0)
    cx = x
    for header, col_w in zip(headers, col_widths):
        c.setFillColor(colors.white)
        c.setFont("Helvetica-Bold", 6.8)
        c.drawCentredString(cx + col_w / 2, height - table_top - 13, header)
        cx += col_w

    row_h = 34
    y_top = table_top + 20
    for idx, row in enumerate(rows, start=1):
        fill = colors.white if idx % 2 else colors.HexColor("#F8FAFC")
        draw_box(c, x, y_top, sum(col_widths), row_h, fill)
        values = [
            row["equipment_code"],
            row["service_interval"],
            row["item_type"],
            row["part_number"],
            row["donaldson_part"],
            row["description"],
            f"{row['quantity']:g}",
            row["unit"],
            row["notes"],
        ]
        cx = x
        for value, col_w in zip(values, col_widths):
            text_value = str(value)
            if col_w >= 100 or c.stringWidth(text_value, "Helvetica", 6.2) > col_w - 6:
                draw_wrapped(c, text_value, cx + 3, y_top + 5, col_w - 6, row_h - 8, 6.2)
            else:
                draw_text(c, text_value, cx + col_w / 2, y_top + 12, 6.4, align="center")
            c.setStrokeColor(colors.HexColor("#D1D5DB"))
            c.rect(cx, height - y_top - row_h, col_w, row_h, fill=0, stroke=1)
            cx += col_w
        y_top += row_h
        if y_top > 500:
            break

    sig_top = 540
    for x_sig, label in ((150, "SOLICITA"), (395, "REVISA"), (640, "AUTORIZA ALMACEN")):
        c.setStrokeColor(colors.black)
        c.line(x_sig - 70, height - sig_top, x_sig + 70, height - sig_top)
        draw_text(c, label, x_sig, sig_top + 8, 7, bold=True, align="center")
    c.save()


def export_requisition_excel(repo: Repository, row, items, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = safe_file_part(row["folio"])[:31]
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.35
    ws.page_margins.bottom = 0.35

    blue = "0B2E83"
    red = "D71920"
    light = "E8EEF8"
    header_fill = PatternFill("solid", fgColor=blue)
    light_fill = PatternFill("solid", fgColor=light)
    white_font = Font(color="FFFFFF", bold=True)
    title_font = Font(size=15, bold=True, color=blue)
    subtitle_font = Font(size=13, bold=True, color=blue)
    label_font = Font(size=9, bold=True, color=blue)
    normal_font = Font(size=9)
    centered = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    border = Border(
        left=Side(style="thin", color="A6A6A6"),
        right=Side(style="thin", color="A6A6A6"),
        top=Side(style="thin", color="A6A6A6"),
        bottom=Side(style="thin", color="A6A6A6"),
    )

    for idx, width_value in enumerate([9, 13, 14, 14, 15, 15, 14, 14, 15, 15, 17], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width_value
    for row_idx in range(1, 11):
        ws.row_dimensions[row_idx].height = 22

    def style_range(cell_range: str, fill=None, font=None, alignment=None) -> None:
        for row_cells in ws[cell_range]:
            for cell in row_cells:
                cell.border = border
                if fill is not None:
                    cell.fill = fill
                if font is not None:
                    cell.font = font
                if alignment is not None:
                    cell.alignment = alignment

    def merged(cell_range: str, value: str, fill=None, font=None, alignment=None) -> None:
        ws.merge_cells(cell_range)
        top_left = ws[cell_range.split(":")[0]]
        top_left.value = value
        style_range(cell_range, fill, font, alignment or left_align)

    logo = resource_path(LOGO_PATH)
    if logo.exists():
        image = ExcelImage(str(logo))
        image.width = 95
        image.height = 42
        ws.add_image(image, "A1")
    merged("A1:B3", "", None, normal_font, centered)
    merged("C1:H2", "MGA CONTRATISTA MINERA S.A. DE C.V.", None, title_font, centered)
    merged("C3:H4", "REQUISICION DE INSUMOS", None, subtitle_font, centered)
    merged("I1:J1", "Fecha", light_fill, label_font, centered)
    ws["K1"] = row["request_date"]
    style_range("K1:K1", None, normal_font, centered)
    merged("I2:J2", "Elaboro", light_fill, label_font, centered)
    ws["K2"] = "Aux De Compras"
    style_range("K2:K2", None, normal_font, centered)
    merged("I3:J3", "Codigo", light_fill, label_font, centered)
    ws["K3"] = "MGA_0016 Rev:00"
    style_range("K3:K3", None, normal_font, centered)
    merged("I4:J4", "Folio", light_fill, label_font, centered)
    ws["K4"] = row["folio"]
    style_range("K4:K4", None, Font(size=10, bold=True, color=red), centered)

    merged("A6:C6", "UNIDAD OPERATIVA QUE SOLICITA EL INSUMO", light_fill, label_font, centered)
    merged("D6:E6", row["requesting_unit"], None, normal_font, centered)
    merged("F6:G6", "UNIDAD OPERATIVA", light_fill, label_font, centered)
    merged("H6:I6", row["operating_unit"], None, normal_font, centered)
    merged("J6:J6", "FECHA AUT.", light_fill, label_font, centered)
    ws["K6"] = row["authorization_date"]
    style_range("K6:K6", None, normal_font, centered)

    merged("A7:C7", "CENTRO DE COSTOS", light_fill, label_font, centered)
    merged("D7:E7", row["cost_center"], None, normal_font, centered)
    merged("F7:G7", "FECHA SOLICITADA", light_fill, label_font, centered)
    merged("H7:K7", row["request_date"], None, normal_font, centered)

    merged("A8:D8", "EQUIPO QUE REQUIERE LA PARTE O PIEZA SOLICITADA", light_fill, label_font, centered)
    merged("E8:F8", row["equipment"], None, Font(size=10, bold=True), centered)
    merged("G8:H8", "PRIORIDAD EN SU ADQUISICION", light_fill, label_font, centered)
    ws["I8"] = "URGENTE"
    ws["J8"] = "X" if normalize_choice(row["priority"]) == "URGENTE" else ""
    ws["K8"] = "ORDINARIA" if normalize_choice(row["priority"]) != "URGENTE" else ""
    style_range("I8:K8", None, normal_font, centered)

    merged("A9:B9", "FOLIO CONSECUTIVO", light_fill, label_font, centered)
    merged("C9:D9", row["folio"], None, Font(size=10, bold=True, color=red), centered)
    merged("E9:F9", "AREA QUE SOLICITA", light_fill, label_font, centered)
    merged("G9:H9", row["request_area"], None, normal_font, centered)
    merged("I9:J9", "UBICACION", light_fill, label_font, centered)
    ws["K9"] = row["location"]
    style_range("K9:K9", None, normal_font, centered)

    merged("A10:F10", "RECOMENDACION PARA LA OBTENCION DE LA PARTE O PIEZA SOLICITADA", light_fill, label_font, centered)
    merged("G10:H10", "ORIGINAL", None, normal_font, centered)
    ws["I10"] = "X" if normalize_choice(row["recommendation"]) == "ORIGINAL" else ""
    merged("J10:J10", "FAB. LOCAL", None, normal_font, centered)
    ws["K10"] = "X" if normalize_choice(row["recommendation"]) != "ORIGINAL" else ""
    style_range("I10:I10", None, normal_font, centered)
    style_range("K10:K10", None, normal_font, centered)

    header_row = 12
    merged("A12:A12", "Cant.", header_fill, white_font, centered)
    merged("B12:C12", "Unidad o Medida", header_fill, white_font, centered)
    merged("D12:E12", "No de Parte", header_fill, white_font, centered)
    merged("F12:K12", "Material Requerido (refaccion o insumos)", header_fill, white_font, centered)

    min_rows = max(len(items), 12)
    for idx in range(min_rows):
        excel_row = header_row + 1 + idx
        item = items[idx] if idx < len(items) else None
        values = [
            f"{item['quantity']:g}" if item else "",
            item["unit"] if item else "",
            item["part_number"] if item else "",
            item["description"] if item else "",
        ]
        ws.row_dimensions[excel_row].height = 30
        merged(f"A{excel_row}:A{excel_row}", values[0], None, normal_font, centered)
        merged(f"B{excel_row}:C{excel_row}", values[1], None, normal_font, centered)
        merged(f"D{excel_row}:E{excel_row}", values[2], None, normal_font, centered)
        merged(f"F{excel_row}:K{excel_row}", values[3], None, normal_font, left_align)

    notes_row = header_row + 1 + min_rows
    if row["notes"]:
        ws.row_dimensions[notes_row].height = 28
        merged(f"A{notes_row}:B{notes_row}", "Notas", light_fill, label_font, centered)
        merged(f"C{notes_row}:K{notes_row}", row["notes"], None, normal_font, left_align)
    else:
        notes_row -= 1

    footer_row = notes_row + 4
    for start_col, end_col, label in (("B", "D", "SOLICITA"), ("E", "G", "REVISA"), ("H", "J", "AUTORIZA")):
        merged(f"{start_col}{footer_row}:{end_col}{footer_row}", "____________________________", None, normal_font, centered)
        merged(f"{start_col}{footer_row + 1}:{end_col}{footer_row + 1}", label, None, label_font, centered)

    ws.print_area = f"A1:K{footer_row + 1}"
    ws.freeze_panes = "A13"
    wb.save(path)


def requisition_pdf_header_date(value: str | None) -> str:
    parsed = parse_date(value)
    if not parsed:
        return value or ""
    parsed_date = date.fromisoformat(parsed)
    return f"{parsed_date.day:02d}-{MONTH_ABBR[parsed_date.month - 1].lower()}-{str(parsed_date.year)[-2:]}"


def requisition_pdf_cell_date(value: str | None) -> str:
    parsed = parse_date(value)
    if not parsed:
        return value or ""
    parsed_date = date.fromisoformat(parsed)
    return f"{parsed_date.day:02d}/{parsed_date.month:02d}/{parsed_date.year}"


def export_requisition_pdf_from_template(row, items, path: Path, template_path: Path) -> None:
    if fitz is None:
        raise RuntimeError("PyMuPDF no esta disponible para usar la plantilla PDF.")
    path.parent.mkdir(parents=True, exist_ok=True)
    template = fitz.open(str(template_path))
    output = fitz.open()
    rows_per_page = 14
    chunks = [items[idx:idx + rows_per_page] for idx in range(0, len(items), rows_per_page)] or [[]]

    def clear(page, rect) -> None:
        page.draw_rect(fitz.Rect(*rect), color=None, fill=(1, 1, 1), overlay=True)

    def text(page, rect, value: str, size: float = 7.2, align: int | None = None) -> None:
        page.insert_textbox(
            fitz.Rect(*rect),
            str(value or ""),
            fontsize=size,
            fontname="helv",
            color=(0, 0, 0),
            align=fitz.TEXT_ALIGN_CENTER if align is None else align,
            overlay=True,
        )

    def centered_line(page, rect, value: str, size: float = 7.0) -> None:
        value = str(value or "")
        if not value:
            return
        x0, y0, x1, y1 = rect
        while size > 4.8 and fitz.get_text_length(value, fontname="helv", fontsize=size) > (x1 - x0 - 2):
            size -= 0.3
        text_width = fitz.get_text_length(value, fontname="helv", fontsize=size)
        x = x0 + max((x1 - x0 - text_width) / 2, 0)
        y = y0 + ((y1 - y0 + size) / 2) - 1
        page.insert_text((x, y), value, fontsize=size, fontname="helv", color=(0, 0, 0), overlay=True)

    def line_text(page, rect, value: str, size: float = 7.0, align: int = 1) -> None:
        value = str(value or "")
        if not value:
            return
        x0, y0, x1, y1 = rect
        while size > 4.8 and fitz.get_text_length(value, fontname="helv", fontsize=size) > (x1 - x0 - 2):
            size -= 0.3
        text_width = fitz.get_text_length(value, fontname="helv", fontsize=size)
        if align == 0:
            x = x0
        elif align == 2:
            x = x1 - text_width
        else:
            x = x0 + max((x1 - x0 - text_width) / 2, 0)
        y = y0 + ((y1 - y0 + size) / 2) - 1
        page.insert_text((x, y), value, fontsize=size, fontname="helv", color=(0, 0, 0), overlay=True)

    def field_line(page, rect, value: str, size: float = 7.0, align: int = 1) -> None:
        clear(page, rect)
        line_text(page, rect, value, size, align)

    def split_two_lines(value: str) -> tuple[str, str]:
        words = str(value or "").split()
        if len(words) <= 1:
            return str(value or ""), ""
        if len(words) == 2:
            return words[0], words[1]
        split_at = max(1, len(words) // 2)
        return " ".join(words[:split_at]), " ".join(words[split_at:])

    def two_line_value(page, rect_top, rect_bottom, value: str, size: float = 7.0) -> None:
        first, second = split_two_lines(value)
        line_text(page, rect_top, first, size)
        if second:
            line_text(page, rect_bottom, second, size)

    def field(page, rect, value: str, size: float = 7.2, align: int | None = None) -> None:
        clear(page, rect)
        text(page, rect, value, size, align)

    def clear_template_values(page) -> None:
        rects = [
            (452, 89, 482, 98),
            (141, 165, 180, 185),
            (312, 169, 366, 181),
            (462, 168, 503, 181),
            (558, 168, 600, 181),
            (145, 208, 196, 221),
            (395, 208, 434, 221),
            (102, 234, 141, 245),
            (326, 230, 365, 242),
            (529, 230, 582, 242),
            (29, 294, 38, 305),
            (69, 294, 86, 305),
            (342, 294, 455, 305),
            (29, 310, 38, 321),
            (69, 310, 86, 321),
            (340, 310, 488, 321),
        ]
        for rect in rects:
            clear(page, rect)

    for chunk in chunks:
        output.insert_pdf(template, from_page=0, to_page=0)
        page = output[-1]
        clear_template_values(page)

        line_text(page, (453, 91, 486, 97), requisition_pdf_header_date(row["request_date"]), 5.3, 0)
        two_line_value(page, (140, 166, 181, 174), (140, 175, 181, 183), row["requesting_unit"], 7.2)
        line_text(page, (303, 168, 373, 183), row["operating_unit"], 8.0)
        line_text(page, (456, 169, 509, 181), requisition_pdf_cell_date(row["authorization_date"]), 8.0)
        line_text(page, (562, 169, 607, 181), requisition_pdf_cell_date(row["request_date"]), 7.1)
        line_text(page, (95, 193, 593, 201), row["cost_center"], 8.0)
        line_text(page, (107, 211, 238, 220), row["equipment"], 8.2)
        line_text(page, (378, 211, 450, 220), row["priority"], 8.2)
        line_text(page, (105, 236, 149, 243), row["folio"], 7.1)
        line_text(page, (227, 235, 450, 243), row["request_area"], 7.8)
        line_text(page, (514, 235, 593, 243), row["location"], 7.6)

        if row["notes"]:
            line_text(page, (80, 540, 594, 548), row["notes"], 7.0, 0)
        else:
            clear(page, (80, 540, 594, 548))

        row_top = 292.0
        row_h = 16.2
        for idx in range(rows_per_page):
            y = row_top + idx * row_h
            clear(page, (18, y + 2.0, 49, y + 14.0))
            clear(page, (54, y + 2.0, 101, y + 14.0))
            clear(page, (106, y + 2.0, 237, y + 14.0))
            clear(page, (241, y + 2.0, 595, y + 14.0))
            if idx >= len(chunk):
                continue
            item = chunk[idx]
            centered_line(page, (18, y + 1.4, 49, y + 15.0), f"{item['quantity']:g}", 7.0)
            centered_line(page, (54, y + 1.4, 101, y + 15.0), item["unit"], 7.0)
            centered_line(page, (106, y + 1.4, 237, y + 15.0), item["part_number"], 6.8)
            centered_line(page, (241, y + 1.2, 595, y + 15.2), item["description"], 6.8)

    template.close()
    output.save(str(path), garbage=4, deflate=True)
    output.close()


def export_requisition_pdf(repo: Repository, row, items, path: Path) -> None:
    template_path = requisition_pdf_template_path()
    if fitz is not None and template_path:
        export_requisition_pdf_from_template(row, items, path, template_path)
        return

    path.parent.mkdir(parents=True, exist_ok=True)
    width, height = landscape(letter)
    c = pdf_canvas.Canvas(str(path), pagesize=landscape(letter))
    c.setLineWidth(0.75)

    def cell(x: float, top: float, w: float, h: float, text: str = "", size: float = 6.2, bold: bool = False, fill=None, align: str = "left") -> None:
        draw_box(c, x, top, w, h, fill=fill)
        if text:
            if align == "center":
                draw_wrapped_center(c, text, x + 2, top + 2, w - 4, h - 4, size, bold=bold)
            else:
                draw_wrapped(c, text, x + 3, top + 3, w - 6, h - 6, size)

    def check_option(label: str, selected: str, x: float, top: float, w: float) -> None:
        cell(x, top, w, 18, label, 5.8, align="center")
        cell(x + w, top, 18, 18, "X" if normalize_choice(label) in normalize_choice(selected) else "", 8, bold=True, align="center")

    def header(page_number: int, total_pages: int) -> None:
        c.setFillColor(colors.white)
        c.rect(0, 0, width, height, fill=1, stroke=0)
        logo = resource_path(LOGO_PATH)
        if logo.exists():
            c.drawImage(str(logo), 28, height - 54, width=68, height=28, preserveAspectRatio=True, mask="auto")
        draw_text(c, "MGA CONTRATISTA MINERA S.A. DE C.V.", width / 2, 25, 10, bold=True, align="center")
        draw_text(c, "REQUISICION DE INSUMOS", width / 2, 78, 12, bold=True, align="center")
        draw_text(c, "Fecha:", 590, 25, 6.4, bold=True)
        draw_text(c, row["request_date"], 640, 25, 7)
        draw_text(c, "Elaboro:", 590, 42, 6.4, bold=True)
        draw_text(c, "Aux De Compras", 640, 42, 7)
        draw_text(c, "Reviso:", 590, 59, 6.4, bold=True)
        draw_text(c, "Coord De Compras", 640, 59, 7)
        draw_text(c, "Aprobo:", 590, 76, 6.4, bold=True)
        draw_text(c, "Director Administrativo", 640, 76, 7)
        draw_text(c, "Codigo:", 590, 93, 6.4, bold=True)
        draw_text(c, "MGA_0016    Rev:00", 640, 93, 7)
        draw_text(c, f"Pagina {page_number} de {total_pages}", 760, 93, 6.3, align="right")

        top = 118
        cell(28, top, 230, 24, "UNIDAD OPERATIVA QUE SOLICITA EL INSUMO:", 5.8, bold=True)
        cell(258, top, 118, 24, row["requesting_unit"], 6.4, align="center")
        cell(376, top, 92, 24, "UNIDAD OPERATIVA", 5.8, bold=True)
        cell(468, top, 95, 24, row["operating_unit"], 6.4, align="center")
        cell(563, top, 100, 24, "FECHA DE AUTORIZACION:", 5.4, bold=True)
        cell(663, top, 96, 24, row["authorization_date"], 6.2, align="center")
        cell(28, top + 30, 160, 24, "CENTRO DE COSTOS:", 5.8, bold=True)
        cell(188, top + 30, 185, 24, row["cost_center"], 6.4, align="center")
        cell(373, top + 30, 116, 24, "FECHA SOLICITADA:", 5.8, bold=True)
        cell(489, top + 30, 100, 24, row["request_date"], 6.4, align="center")
        cell(28, top + 60, 262, 24, "EQUIPO QUE REQUIERE LA PARTE O PIEZA SOLICITADA:", 5.5, bold=True)
        cell(290, top + 60, 160, 24, row["equipment"], 7.2, bold=True, align="center")
        cell(470, top + 60, 165, 24, "PRIORIDAD EN SU ADQUISICION:", 5.5, bold=True)
        check_option("URGENTE", row["priority"], 635, top + 60, 70)
        check_option("ORDINARIA", row["priority"], 723, top + 60, 48)
        cell(28, top + 90, 125, 24, "FOLIO CONSECUTIVO:", 5.8, bold=True)
        cell(153, top + 90, 100, 24, row["folio"], 7.2, bold=True, align="center")
        cell(253, top + 90, 110, 24, "AREA QUE SOLICITA:", 5.8, bold=True)
        cell(363, top + 90, 150, 24, row["request_area"], 6.4, align="center")
        cell(513, top + 90, 80, 24, "UBICACION:", 5.8, bold=True)
        cell(593, top + 90, 178, 24, row["location"], 6.4, align="center")
        cell(28, top + 120, 345, 24, "RECOMENDACION PARA LA OBTENCION DE LA PARTE O PIEZA SOLICITADA:", 5.4, bold=True)
        check_option("ORIGINAL", row["recommendation"], 373, top + 120, 78)
        check_option("FABRICACION LOCAL", row["recommendation"], 469, top + 120, 116)

    def draw_table(items_chunk, start_index: int) -> None:
        table_top = 278
        headers = ["Cant.", "Unidad o Medida", "No de Parte", "Material Requerido (refaccion o insumos)"]
        widths = [64, 112, 142, 445]
        x = 28
        cx = x
        for head, w in zip(headers, widths):
            cell(cx, table_top, w, 24, head, 6.4, bold=True, fill=colors.HexColor("#E5E7EB"), align="center")
            cx += w
        row_h = 28
        for offset, item in enumerate(items_chunk):
            top = table_top + 24 + offset * row_h
            fill = colors.white if offset % 2 == 0 else colors.HexColor("#F8FAFC")
            values = [
                f"{item['quantity']:g}",
                item["unit"],
                item["part_number"],
                item["description"],
            ]
            cx = x
            for value, w in zip(values, widths):
                cell(cx, top, w, row_h, str(value), 6.1, fill=fill, align="center" if w < 150 else "left")
                cx += w
        footer_top = 540
        for sig_x, label in ((155, "SOLICITA"), (390, "REVISA"), (625, "AUTORIZA")):
            c.setStrokeColor(colors.black)
            c.line(sig_x - 80, height - footer_top, sig_x + 80, height - footer_top)
            draw_text(c, label, sig_x, footer_top + 8, 7, bold=True, align="center")

    chunks = [items[idx:idx + 8] for idx in range(0, len(items), 8)] or [[]]
    total_pages = len(chunks)
    for page_idx, chunk in enumerate(chunks, start=1):
        header(page_idx, total_pages)
        draw_table(chunk, (page_idx - 1) * 8)
        if page_idx < total_pages:
            c.showPage()
    c.save()


def export_work_order_excel(repo: Repository, row, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Orden de trabajo"

    blue_fill = PatternFill("solid", fgColor="0B2E83")
    light_fill = PatternFill("solid", fgColor="E8EEF8")
    white_font = Font(color="FFFFFF", bold=True)
    title_font = Font(size=15, bold=True, color="0B2E83")
    label_font = Font(bold=True, color="0B2E83")
    border = Border(
        left=Side(style="thin", color="A6A6A6"),
        right=Side(style="thin", color="A6A6A6"),
        top=Side(style="thin", color="A6A6A6"),
        bottom=Side(style="thin", color="A6A6A6"),
    )

    widths = [18, 28, 18, 28, 18, 28]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    ws.merge_cells("A1:F1")
    ws["A1"] = "ORDEN DE TRABAJO MANTENIMIENTO"
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal="center")

    def section(row_idx: int, title: str) -> int:
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=6)
        cell = ws.cell(row_idx, 1, title)
        cell.fill = blue_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center")
        return row_idx + 1

    def pair(row_idx: int, col: int, label: str, value: str) -> None:
        label_cell = ws.cell(row_idx, col, label)
        value_cell = ws.cell(row_idx, col + 1, value)
        label_cell.fill = light_fill
        label_cell.font = label_font
        for cell in (label_cell, value_cell):
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    r = 3
    r = section(r, "Datos generales")
    pair(r, 1, "No. OT", work_order_value(row, "order_number"))
    pair(r, 3, "Fecha", work_order_value(row, "work_date"))
    pair(r, 5, "Estatus", work_order_value(row, "status"))
    r += 1
    pair(r, 1, "Supervisor", work_order_value(row, "supervisor"))
    pair(r, 3, "Mecanico", work_order_value(row, "mechanic"))
    pair(r, 5, "Ayudante", work_order_value(row, "assistant"))
    r += 1
    pair(r, 1, "Inicio", work_order_value(row, "start_time"))
    pair(r, 3, "Termino", work_order_value(row, "end_time"))
    pair(r, 5, "Tiempo est.", work_order_value(row, "estimated_time"))
    r += 1
    pair(r, 1, "Turno", work_order_value(row, "shift"))
    pair(r, 3, "Ubicacion", work_order_value(row, "location"))
    pair(r, 5, "Estado orden", work_order_value(row, "priority"))

    r += 2
    r = section(r, "Equipo")
    pair(r, 1, "Equipo", work_order_value(row, "equipment_number") or row["equipment_code"])
    pair(r, 3, "Modelo", work_order_value(row, "equipment_model") or row["equipment_description"])
    pair(r, 5, "No. serie", work_order_value(row, "serial_number"))
    r += 1
    pair(r, 1, "Motor", work_order_value(row, "motor"))
    pair(r, 3, "Hor. diesel", work_order_value(row, "diesel_meter"))
    pair(r, 5, "Hor. electrico", work_order_value(row, "electric_meter"))
    r += 1
    pair(r, 1, "H. percusion", work_order_value(row, "percussion_hours"))
    pair(r, 3, "H. compresor", work_order_value(row, "compressor_hours"))
    pair(r, 5, "Tipo mtto.", work_order_value(row, "maintenance_type"))

    r += 2
    r = section(r, "Servicio y consumos")
    pair(r, 1, "Atributo", work_order_value(row, "attribute"))
    pair(r, 3, "Servicio maq.", work_order_value(row, "service_machinery"))
    pair(r, 5, "Servicio tractos", work_order_value(row, "service_tractos"))
    r += 1
    pair(r, 1, "15W40 L", work_order_value(row, "oil_motor_15w40"))
    pair(r, 3, "Hidraulico L", work_order_value(row, "oil_hydraulic"))
    pair(r, 5, "Transmision L", work_order_value(row, "oil_transmission"))
    r += 1
    pair(r, 1, "Diferencial L", work_order_value(row, "oil_differential"))
    pair(r, 3, "Anticongelante L", work_order_value(row, "coolant_liters"))
    pair(r, 5, "ATF L", work_order_value(row, "atf_liters"))

    r += 2
    r = section(r, "Detalles para ejecucion")
    text_fields = [
        ("Instrucciones del supervisor o mecanico", "instructions"),
        ("Falla reportada", "reported_failure"),
        ("Como se corrigio la falla", "correction"),
        ("Otras fallas encontradas", "other_failures"),
    ]
    for label, key in text_fields:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        label_cell = ws.cell(r, 1, label)
        label_cell.fill = light_fill
        label_cell.font = label_font
        label_cell.border = border
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        value_cell = ws.cell(r, 1, work_order_value(row, key))
        value_cell.alignment = Alignment(vertical="top", wrap_text=True)
        value_cell.border = border
        ws.row_dimensions[r].height = 45
        r += 1

    wb.save(path)


def export_work_order_pdf(repo: Repository, row, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    width, height = landscape(letter)
    c = pdf_canvas.Canvas(str(path), pagesize=landscape(letter))
    c.setLineWidth(0.75)

    logo = resource_path(LOGO_PATH)
    if logo.exists():
        c.drawImage(str(logo), 45, height - 58, width=58, height=26, preserveAspectRatio=True, mask="auto")
    draw_text(c, "REPORTE DE SERVICIO", width / 2, 43, 12, bold=True, align="center")
    draw_text(c, "MANTENIMIENTO", width / 2, 60, 9, align="center")
    draw_text(c, "FECHA:", 625, 48, 6, bold=True, align="right")
    draw_box(c, 648, 35, 116, 25, colors.lightgrey)
    draw_text(c, work_order_value(row, "work_date"), 706, 50, 8, bold=True, align="center")

    draw_box(c, 22, 75, 748, 490)

    draw_field(c, "SUPERVISOR DE MANTENIMIENTO", work_order_value(row, "supervisor"), 38, 96, 105, 210, fill=True)
    draw_field(c, "MECANICO ASIGNADO", work_order_value(row, "mechanic"), 38, 111, 105, 210)
    draw_field(c, "AYUDANTE ASIGNADO", work_order_value(row, "assistant"), 38, 126, 105, 210)

    draw_field(c, "No. ORDEN DE TRABAJO", work_order_value(row, "order_number"), 458, 82, 80, 110)
    draw_field(c, "DIA DE PROGRAMACION", work_order_value(row, "work_date"), 458, 97, 80, 110)
    draw_field(c, "TIEMPO ESTIMADO", work_order_value(row, "estimated_time"), 458, 112, 80, 110)
    draw_field(c, "UBICACION DEL EQUIPO", work_order_value(row, "location"), 458, 127, 80, 110)
    draw_field(c, "HORA DE INICIO", work_order_value(row, "start_time"), 625, 82, 82, 50, fill=True)
    draw_field(c, "TERMINO", work_order_value(row, "end_time"), 625, 97, 82, 50, fill=True)
    draw_field(c, "TURNO", work_order_value(row, "shift"), 625, 112, 82, 50, fill=True)

    draw_field(c, "MODELO DEL EQUIPO", work_order_value(row, "equipment_model"), 70, 156, 73, 210, fill=True)
    draw_field(c, "NUMERO DE SERIE", work_order_value(row, "serial_number"), 70, 171, 73, 210)
    draw_field(c, "MOTOR", work_order_value(row, "motor"), 70, 186, 73, 210)
    draw_field(c, "NUMERO ECONOMICO", work_order_value(row, "equipment_number"), 70, 201, 73, 210)
    draw_field(c, "HOROMETRO DIESEL", work_order_value(row, "diesel_meter"), 70, 216, 73, 101, fill=True)
    draw_field(c, "H. PERCUSION", work_order_value(row, "percussion_hours"), 245, 216, 62, 108, fill=True)
    draw_field(c, "HOROMETRO ELECTRICO", work_order_value(row, "electric_meter"), 70, 231, 73, 101, fill=True)
    draw_field(c, "H. COMPRESOR", work_order_value(row, "compressor_hours"), 245, 231, 62, 108, fill=True)

    draw_box(c, 592, 156, 170, 58)
    draw_text(c, "ESTADO DE LA", 623, 180, 5.7, bold=True, align="center")
    draw_text(c, "ORDEN", 623, 190, 5.7, bold=True, align="center")
    priority_options = ["Inmediato", "24 Hrs", "36 Hrs", "Mas de 1 semana"]
    selected_priority = normalize_choice(work_order_value(row, "priority"))
    for idx, option in enumerate(priority_options):
        top = 156 + idx * 14.5
        draw_box(c, 646, top, 65, 14.5)
        draw_box(c, 711, top, 51, 14.5)
        draw_text(c, option.upper(), 678, top + 5, 5.1, align="center")
        if normalize_choice(option) == selected_priority:
            draw_text(c, "X", 736, top + 5, 7, bold=True, align="center")

    draw_text(c, "INSTRUCCIONES DEL SUPERVISOR O MECANICO", 592, 226, 5.4, bold=True)
    draw_box(c, 428, 233, 334, 38)
    draw_wrapped(c, work_order_value(row, "instructions"), 430, 235, 330, 34, 5.8)

    draw_option_row(c, "TIPO MANTENIMIENTO", ["Preventivo", "Correctivo", "Nueva instalacion", "No programado", "Otro"], work_order_value(row, "maintenance_type"), 143, 276, 619)
    draw_option_row(c, "ATRIBUTO", WORK_ORDER_ATTRIBUTES, work_order_value(row, "attribute"), 143, 297, 619, h=13)

    draw_box(c, 29, 316, 733, 58)
    draw_text(c, "SERVICIO MAQUINARIA", 185, 327, 5.4, bold=True, align="right")
    draw_option_row(c, "", ["PM1=250", "PM2=500", "PM3=750", "PM4=1000"], work_order_value(row, "service_machinery"), 192, 316, 210, h=14, label_x=0)
    draw_text(c, "ACEITES LTS", 125, 352, 5.8, bold=True, align="right")
    draw_box(c, 143, 335, 102, 39, fill=colors.lightgrey)
    draw_text(c, "MOTOR", 168, 357, 5.8, align="center")
    draw_text(c, "15W40", 204, 339, 5.2)
    draw_text(c, work_order_value(row, "oil_motor_15w40"), 224, 357, 6.5, bold=True, align="center")
    draw_box(c, 294, 335, 190, 39, fill=colors.lightgrey)
    draw_text(c, "HIDRAULICO", 325, 357, 5.8, align="center")
    draw_text(c, work_order_value(row, "oil_hydraulic"), 405, 357, 6.5, bold=True, align="center")
    draw_text(c, "SERVICIO TRACTOS", 585, 327, 5.4, bold=True, align="right")
    draw_option_row(c, "", ["10,000 KM", "25,000 KM"], work_order_value(row, "service_tractos"), 592, 316, 170, h=14, label_x=0)
    draw_box(c, 535, 335, 227, 39, fill=colors.lightgrey)
    draw_text(c, "TRANSMISION", 565, 349, 5.5, align="center")
    draw_text(c, work_order_value(row, "oil_transmission"), 620, 357, 6.5, bold=True, align="center")
    draw_text(c, "DIFERENCIAL", 565, 367, 5.5, align="center")
    draw_text(c, work_order_value(row, "oil_differential"), 620, 370, 6.5, bold=True, align="center")
    draw_text(c, "ANTICONGELANTE", 681, 342, 5.0, align="center")
    draw_text(c, work_order_value(row, "coolant_liters"), 681, 357, 6.5, bold=True, align="center")
    draw_text(c, "ATF", 739, 342, 5.0, align="center")
    draw_text(c, work_order_value(row, "atf_liters"), 739, 357, 6.5, bold=True, align="center")

    text_rows = [
        ("FALLA REPORTADA", "reported_failure", 382, 25),
        ("COMO SE CORRIGIO LA FALLA", "correction", 410, 70),
        ("OTRAS FALLAS ENCONTRADAS", "other_failures", 484, 55),
    ]
    for label, key, top, h in text_rows:
        draw_text(c, label, 142, top + h / 2, 5.8, bold=True, align="right")
        draw_box(c, 143, top, 619, h)
        draw_wrapped(c, work_order_value(row, key), 145, top + 3, 615, h - 6, 6.2)

    signatures = [
        (145, "FIRMA MECANICO"),
        (385, "FIRMA SUPERVISOR MTTO."),
        (625, "FIRMA SUP. OPERACION"),
    ]
    for x, label in signatures:
        c.line(x - 50, height - 552, x + 50, height - 552)
        draw_text(c, label, x, 558, 5.4, align="center")

    c.save()


def draw_kpi_metric_card(c: pdf_canvas.Canvas, x: float, top: float, w: float, h: float, title: str, value: str, color, target_text: str = "") -> None:
    draw_box(c, x, top, w, h, colors.white, stroke=0)
    c.setStrokeColor(colors.HexColor("#E5E7EB"))
    c.line(x, landscape(letter)[1] - top, x + w, landscape(letter)[1] - top)
    c.line(x + w, landscape(letter)[1] - top, x + w, landscape(letter)[1] - top - h)
    c.setStrokeColor(colors.black)
    if title:
        draw_text(c, title, x + w / 2, top + 9, 8.5, bold=True, align="center")
    value_size = 17.0 if len(value) <= 8 else 15.0
    if w < 100:
        value_size = min(value_size, 14.5)
    while c.stringWidth(value, "Helvetica-Bold", value_size) > w - 12 and value_size > 10:
        value_size -= 0.5
    value_top = top + (28 if title else 25)
    draw_text(c, value, x + w / 2, value_top, value_size, bold=True, align="center")
    bar_y = top + h - 35
    draw_box(c, x + 4, bar_y, w - 8, 7, colors.HexColor("#F3F4F6"), stroke=0)
    draw_box(c, x + 4, bar_y, max((w - 8) * 0.68, 4), 7, color, stroke=0)
    draw_text(c, "vs Meta", x + 5, top + h - 13, 5.5)
    draw_text(c, target_text, x + w - 6, top + h - 13, 7.5, bold=True, align="right")


def draw_kpi_tabs(c: pdf_canvas.Canvas, x: float, top: float, w: float) -> None:
    labels = ["% Disponibilidad", "% Utilización", "TMEF", "TMPR"]
    tab_w = w / 4
    for idx, label in enumerate(labels):
        fill = colors.HexColor("#009C9A") if idx in (0, 2, 3) else colors.white
        draw_box(c, x + idx * tab_w, top, tab_w - 2, 16, fill)
        draw_text(c, label, x + idx * tab_w + 4, top + 5, 6.2)


def draw_kpi_chart(c: pdf_canvas.Canvas, report: dict, x: float, top: float, w: float, h: float) -> None:
    rows: list[KpiEquipmentRow] = report["rows"]
    draw_box(c, x, top, w, h, colors.white, stroke=0)
    draw_text(c, "KPI", x + 4, top + 5, 6.2)
    draw_kpi_tabs(c, x + 18, top + 18, w - 36)
    chart_x = x + 42
    chart_top = top + 55
    chart_w = w - 70
    chart_h = h - 82
    c.setStrokeColor(colors.HexColor("#E5E7EB"))
    for val in range(0, 121, 20):
        y = landscape(letter)[1] - chart_top - chart_h + chart_h * val / 120
        c.line(chart_x, y, chart_x + chart_w, y)
        draw_text(c, str(val), chart_x - 8, chart_top + chart_h - chart_h * val / 120 - 3, 5.3, align="right")
    for val in (75, 100):
        y = landscape(letter)[1] - chart_top - chart_h + chart_h * val / 120
        c.setDash(3, 3)
        c.line(chart_x, y, chart_x + chart_w, y)
        c.setDash()
    c.setStrokeColor(colors.black)
    display_rows = rows[:7]
    if not display_rows:
        draw_text(c, "Sin datos para el periodo", x + w / 2, top + h / 2, 10, align="center")
        return
    gap = chart_w / len(display_rows)
    bar_w = min(28, gap * 0.55)
    for idx, row in enumerate(display_rows):
        cx = chart_x + gap * idx + gap / 2
        bar_h = chart_h * max(min(row.availability, 120), 0) / 120
        y = landscape(letter)[1] - chart_top - chart_h
        c.setFillColor(colors.HexColor("#009C9A"))
        c.rect(cx - bar_w / 2, y, bar_w, bar_h, fill=1, stroke=0)
        c.setFillColor(colors.HexColor("#6B7280"))
        c.setFont("Helvetica-Bold", 8)
        c.saveState()
        c.translate(cx, y + bar_h + 8)
        c.rotate(90)
        c.drawCentredString(0, 0, f"{row.availability:.0f}")
        c.restoreState()
        c.saveState()
        c.translate(cx, y + 8)
        c.rotate(90)
        c.drawCentredString(0, 0, "0")
        c.restoreState()
    c.setFillColor(colors.black)


def draw_kpi_report_table(c: pdf_canvas.Canvas, report: dict, x: float, top: float, w: float) -> None:
    rows: list[KpiEquipmentRow] = report["rows"]
    totals = report["totals"]
    is_rezagado = "rezagado" in report["group"].lower()
    draw_text(c, "REPORTE SEMANAL DE INDICADORES", x + w / 2, top - 30, 8.5, bold=True, align="center")
    draw_text(c, "Dia Inicial:", x + w / 2 - 112, top - 12, 7, bold=True, align="right")
    draw_box(c, x + w / 2 - 108, top - 22, 62, 16, colors.white, stroke=0)
    draw_text(c, str(report["start_day"]), x + w / 2 - 77, top - 17, 8, bold=True, align="center")
    draw_text(c, "Dia Final:", x + w / 2 + 125, top - 12, 7, bold=True, align="right")
    draw_box(c, x + w / 2 + 130, top - 22, 62, 16, colors.white, stroke=0)
    draw_text(c, str(report["end_day"]), x + w / 2 + 161, top - 17, 8, bold=True, align="center")

    headers = ["# Eco", "Equipo", "Hrs Periodo", "Hrs MP", "Hrs MC", "Hrs Trab", "# Paradas", "% Disp", "% Util", "TMEF", "TMPR", "Confiabilidad", "Estatus"]
    widths = [34, 116, 50, 48, 48, 50, 50, 48, 48, 50, 48, 68, 106]
    scale = w / sum(widths)
    widths = [item * scale for item in widths]
    row_h = 17
    y_top = top
    cx = x
    for head, cw in zip(headers, widths):
        draw_box(c, cx, y_top, cw, row_h, colors.white)
        draw_wrapped_center(c, head, cx, y_top + 2, cw, row_h - 2, 6.0, bold=True, color=colors.HexColor("#666666"))
        cx += cw
    display_rows = rows[:8]
    table_rows = display_rows + [
        KpiEquipmentRow(
            "",
            "Total Equipos de Barrenación" if "barrenacion" in report["group"].lower() else f"Total {len(rows)} equipos",
            totals["period"],
            totals["mp"],
            totals["mc"],
            totals["worked"],
            int(totals["stops"]),
            totals["availability"],
            totals["utilization"],
            totals["tmef"],
            totals["tmpr"],
            totals["reliability"],
            "",
        )
    ]
    for ridx, row in enumerate(table_rows, 1):
        is_total = ridx == len(table_rows)
        fill = colors.HexColor("#D9D9D9") if is_total else colors.HexColor("#EFEFEF")
        values = [
            row.code,
            row.description,
            f"{row.period_hours:.1f}" if not is_total else f"{row.period_hours:.2f}",
            f"{row.mp_hours:.1f}" if not is_total else f"{row.mp_hours:.2f}",
            f"{row.mc_hours:.1f}" if not is_total else f"{row.mc_hours:.2f}",
            f"{row.worked_hours:.1f}",
            f"{row.stops}",
            f"{row.availability:.1f} %",
            f"{row.utilization:.1f} %",
            f"{row.tmef:.1f}",
            f"{row.tmpr:.1f}",
            f"{row.reliability:.0f}%",
            row.status,
        ]
        cx = x
        for cidx, (value, cw) in enumerate(zip(values, widths)):
            cell_fill = fill
            if cidx == 11 and is_total and not is_rezagado:
                cell_fill = colors.HexColor("#FFD966")
            draw_box(c, cx, y_top + row_h * ridx, cw, row_h, cell_fill)
            color = colors.HexColor("#6B6F76")
            if cidx == 7:
                color = colors.HexColor("#009C9A")
            elif cidx in (8, 10) and is_total:
                color = colors.HexColor("#C76870")
            elif cidx == 8:
                color = colors.HexColor("#C76870")
            elif cidx == 12 and value:
                color = colors.HexColor("#009C9A") if "NO" not in value.upper() else colors.HexColor("#C76870")
            draw_wrapped_center(c, value, cx, y_top + row_h * ridx + 2, cw, row_h - 2, 6.2, bold=True, color=color)
            cx += cw
    if is_rezagado:
        extra_top = y_top + row_h * (len(table_rows) + 1)
        label_x = x + sum(widths[:7])
        label_w = widths[7] + widths[8]
        draw_box(c, label_x, extra_top, label_w, row_h, colors.HexColor("#EFEFEF"))
        draw_wrapped_center(c, "Promedio diario en el periodo", label_x, extra_top + 2, label_w, row_h - 2, 6.2)
        orange = colors.HexColor("#C55A11")
        avg_values = [f"{totals['tmef']:.1f}", f"{totals['tmpr']:.1f}", f"{totals['reliability']:.0f}%"]
        cx = x + sum(widths[:9])
        for value, cw in zip(avg_values, widths[9:12]):
            draw_box(c, cx, extra_top, cw, row_h, orange)
            draw_wrapped_center(c, value, cx, extra_top + 2, cw, row_h - 2, 6.4, bold=True, color=colors.white)
            cx += cw


def build_preventive_schedule_pdf(
    rows: list[ServiceRow],
    start: str,
    end: str,
    styles,
    unit: str,
    meter_type: str | list[str] | tuple[str, ...] | set[str] | None = None,
    families: str | list[str] | tuple[str, ...] | set[str] | None = None,
    equipment_label: str | None = None,
) -> list:
    mode, slots = schedule_slots(start, end)
    planned_rows = planned_service_rows(rows, start, end)
    page_width = landscape(letter)[0] - (0.7 * inch)
    page_height = landscape(letter)[1] - (0.7 * inch)
    period_label = schedule_period_label(start, end)
    title_style = ParagraphStyle(
        "ScheduleTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=14,
        leading=16,
        textColor=colors.white,
        alignment=1,
        spaceAfter=0,
    )
    small_white = ParagraphStyle(
        "ScheduleSmallWhite",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=7,
        leading=9,
        textColor=colors.white,
        alignment=1,
    )
    activity_style = ParagraphStyle(
        "ScheduleActivity",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=5.2,
        leading=6.2,
        textColor=colors.HexColor("#1f2937"),
    )
    cell_style = ParagraphStyle(
        "ScheduleCell",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=5.2,
        leading=6.2,
        textColor=colors.HexColor("#1f2937"),
        alignment=1,
    )

    filter_text = service_filter_summary(meter_type, families, equipment_label)
    filter_label = "" if not filter_text else f"<br/>{filter_text}"
    header_panel = Table(
        [[
            Paragraph("PROGRAMADOR DE MANTENIMIENTO PREVENTIVO", title_style),
            Paragraph(f"{unit.upper()}<br/>Periodo {start} a {end}<br/>{period_label}{filter_label}", small_white),
        ]],
        colWidths=[page_width * 0.68, page_width * 0.32],
        rowHeights=[0.55 * inch],
    )
    header_panel.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#062B78")),
        ("LINEBELOW", (0, 0), (-1, -1), 2, colors.HexColor("#D71920")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
    ]))

    status_cards = Table(
        [[
            "Equipo / componente",
            f"{len(planned_rows)} preventivos en periodo",
            "X = servicio programado",
            filter_text or ("Vista anual por mes" if mode == "month" else "Sabado y domingo resaltados"),
        ]],
        colWidths=[page_width * 0.25] * 4,
        rowHeights=[0.24 * inch],
    )
    status_cards.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EEF2F7")),
        ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor("#334155")),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 6.5),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.white),
    ]))

    header = ["MAQUINA", "ACTIVIDAD", "FREC.", "FECHA"] + [label for _slot_day, label, _is_weekend in slots]
    data = [header]
    if not planned_rows:
        data.append(["", Paragraph("Sin preventivos programados en el periodo seleccionado.", activity_style), "", ""] + [""] * len(slots))

    max_rows = max(12, int((page_height - 1.35 * inch) / (0.22 * inch)) - 1)
    for row, projected_day in planned_rows[:max_rows]:
        line = [
            row.equipment_code,
            Paragraph(service_activity(row), activity_style),
            Paragraph(service_frequency(row), cell_style),
            Paragraph(row.projected_date or "", cell_style),
        ]
        line.extend("X" if slot_matches(mode, projected_day, slot_day) else "" for slot_day, _label, _is_weekend in slots)
        data.append(line)

    fixed_width = 4.05 * inch
    col_widths = [0.82 * inch, 2.05 * inch, 0.52 * inch, 0.66 * inch]
    day_width = (page_width - fixed_width) / max(len(slots), 1)
    col_widths.extend([day_width] * len(slots))
    table_rows = max(len(data) - 1, 1)
    table_available_height = page_height - (1.05 * inch)
    data_row_height = max(0.21 * inch, min(0.34 * inch, (table_available_height - (0.34 * inch)) / table_rows))
    row_heights = [0.34 * inch] + [data_row_height] * max(len(data) - 1, 0)
    table = Table(data, colWidths=col_widths, rowHeights=row_heights, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (3, 0), colors.HexColor("#062B78")),
        ("BACKGROUND", (4, 0), (-1, 0), colors.HexColor("#DCEAF7")),
        ("TEXTCOLOR", (0, 0), (3, 0), colors.white),
        ("TEXTCOLOR", (4, 0), (-1, 0), colors.HexColor("#0F172A")),
        ("GRID", (0, 0), (-1, -1), 0.22, colors.HexColor("#CBD5E1")),
        ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#64748B")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME", (0, 1), (0, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (3, 0), 5.8),
        ("FONTSIZE", (4, 0), (-1, 0), 4.5),
        ("FONTSIZE", (0, 1), (-1, -1), 5.2),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (4, 0), (-1, -1), "CENTER"),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (2, 0), (3, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING", (0, 0), (-1, -1), 1),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
    ]))
    for idx, (_slot_day, _label, is_weekend) in enumerate(slots, 4):
        if is_weekend:
            table.setStyle(TableStyle([
                ("TEXTCOLOR", (idx, 0), (idx, 0), colors.HexColor("#D71920")),
                ("BACKGROUND", (idx, 1), (idx, -1), colors.HexColor("#FFF7ED")),
            ]))
    for row_idx, line in enumerate(data[1:], 1):
        for col_idx, value in enumerate(line[4:], 4):
            if value == "X":
                table.setStyle(TableStyle([
                    ("BACKGROUND", (col_idx, row_idx), (col_idx, row_idx), colors.HexColor("#009C9A")),
                    ("TEXTCOLOR", (col_idx, row_idx), (col_idx, row_idx), colors.white),
                    ("FONTNAME", (col_idx, row_idx), (col_idx, row_idx), "Helvetica-Bold"),
                ]))
    return [header_panel, Spacer(1, 0.08 * inch), status_cards, Spacer(1, 0.08 * inch), table]


def kpi_format_month_name_year(start: str) -> tuple[str, int]:
    parsed = parse_date(start) or today_iso()
    value = datetime.strptime(parsed, "%Y-%m-%d").date()
    return MONTH_NAMES[value.month - 1], value.year


def draw_image_pdf_page(c: pdf_canvas.Canvas, image_path: Path, page_size: tuple[float, float], margin: float = 0) -> None:
    width, height = page_size
    with Image.open(image_path) as img:
        image_width, image_height = img.size
    available_w = width - (margin * 2)
    available_h = height - (margin * 2)
    scale = min(available_w / image_width, available_h / image_height)
    draw_w = image_width * scale
    draw_h = image_height * scale
    x = (width - draw_w) / 2
    y = (height - draw_h) / 2
    c.drawImage(str(image_path), x, y, width=draw_w, height=draw_h)


def export_kpi_oil_format_pdf(repo: Repository, path: Path, start: str, end: str) -> None:
    month_name, year = kpi_format_month_name_year(start)
    with tempfile.TemporaryDirectory() as tmp:
        image_path = Path(tmp) / "kpi_aceites.jpg"
        build_oil_report_image(repo, start, end, month_name, year, (1500, 1125)).save(image_path, quality=95)
        page_size = landscape(letter)
        c = pdf_canvas.Canvas(str(path), pagesize=page_size)
        c.setFillColor(colors.HexColor("#EFEFEF"))
        c.rect(0, 0, page_size[0], page_size[1], fill=1, stroke=0)
        draw_image_pdf_page(c, image_path, page_size)
        c.save()


def export_kpi_tire_format_pdf(repo: Repository, path: Path, start: str) -> None:
    month_name, year = kpi_format_month_name_year(start)
    with tempfile.TemporaryDirectory() as tmp:
        image_path = Path(tmp) / "kpi_llantas.jpg"
        build_tire_kpi_format_image(repo, (760, 1020), month_name, year).save(image_path, quality=95)
        page_size = letter
        c = pdf_canvas.Canvas(str(path), pagesize=page_size)
        c.setFillColor(colors.black)
        c.rect(0, 0, page_size[0], page_size[1], fill=1, stroke=0)
        draw_image_pdf_page(c, image_path, page_size)
        c.save()


def export_kpi_format_pdf(repo: Repository, path: Path, group: str, start: str, end: str) -> None:
    if group == KPI_FORMAT_OIL_GROUP:
        export_kpi_oil_format_pdf(repo, path, start, end)
        return
    if group == KPI_FORMAT_TIRE_GROUP:
        export_kpi_tire_format_pdf(repo, path, start)
        return
    report = repo.kpi_report(group, start, end)
    totals = report["totals"]
    c = pdf_canvas.Canvas(str(path), pagesize=landscape(letter))
    width, height = landscape(letter)
    c.setFillColor(colors.HexColor("#EFEFEF"))
    c.rect(0, 0, width, height, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.rect(0, height - 26, width, 24, fill=1, stroke=0)
    c.setFillColor(colors.HexColor("#333333"))
    c.setFont("Helvetica-Bold", 13)
    c.drawCentredString(width / 2, height - 18, group)

    target_availability = parse_float(repo.setting("META_DISPONIBILIDAD", "85"), 85) or 85
    target_utilization = parse_float(repo.setting("META_UTILIZACION", "75"), 75) or 75
    target_tmef = parse_float(repo.setting("META_TMEF", "8"), 8) or 8
    target_tmpr = parse_float(repo.setting("META_TMPR", "4"), 4) or 4
    teal = colors.HexColor("#009C9A")
    red = colors.HexColor("#D36B73")
    dark_red = colors.HexColor("#C00000")

    draw_text(c, "% Disponibilidad", 104, 38, 10, bold=True, align="center")
    draw_kpi_metric_card(c, 0, 58, 99, 86, "", f"{totals['availability']:.1f} %", teal, f"Meta {target_availability:.1f}%")
    draw_kpi_metric_card(c, 101, 58, 108, 86, "", f"{target_availability:.1f} %", teal, f"{totals['availability'] - target_availability:+.1f}%")
    draw_text(c, "% Utilización", 104, 150, 10, bold=True, align="center")
    draw_kpi_metric_card(c, 0, 170, 99, 86, "", f"{totals['utilization']:.1f} %", red, f"Meta {target_utilization:.1f}%")
    draw_kpi_metric_card(c, 101, 170, 108, 86, "", f"{target_utilization:.1f} %", red, f"{totals['utilization'] - target_utilization:+.1f}%")

    draw_kpi_chart(c, report, 214, 42, 372, 322)

    draw_text(c, "TMEF", 675, 40, 10, bold=True, align="center")
    draw_kpi_metric_card(c, 592, 58, 108, 86, "", f"{totals['tmef']:.1f} hrs", teal, f"Meta {target_tmef:.1f} h")
    draw_kpi_metric_card(c, 702, 58, 90, 86, "", f"{target_tmef:.1f} hrs", dark_red, f"{totals['tmef'] - target_tmef:+.1f} h")
    draw_text(c, "TMPR", 675, 150, 10, bold=True, align="center")
    draw_kpi_metric_card(c, 592, 170, 108, 86, "", f"{totals['tmpr']:.1f} hrs", red, f"Meta {target_tmpr:.1f} h")
    draw_kpi_metric_card(c, 702, 170, 90, 86, "", f"{target_tmpr:.1f} hrs", red, f"{target_tmpr - totals['tmpr']:+.1f} h")

    # Small loader marker approximating the reference dashboard image.
    c.setFillColor(colors.HexColor("#C00000"))
    c.rect(78, height - 401, 35, 10, fill=1, stroke=0)
    c.setFillColor(colors.HexColor("#E57373"))
    c.circle(86, height - 404, 5, fill=1, stroke=0)
    c.circle(108, height - 404, 5, fill=1, stroke=0)
    c.setFillColor(colors.black)

    draw_kpi_report_table(c, report, 65, 432, 727)
    c.save()


def pil_font(size: int, bold: bool = False):
    names = ["arialbd.ttf", "segoeuib.ttf"] if bold else ["arial.ttf", "segoeui.ttf"]
    for name in names:
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            pass
    return ImageFont.load_default()


def draw_centered_pil(draw: ImageDraw.ImageDraw, xy: tuple[float, float], text: str, font, fill="#333333") -> None:
    bbox = draw.textbbox((0, 0), text, font=font)
    x = xy[0] - (bbox[2] - bbox[0]) / 2
    y = xy[1] - (bbox[3] - bbox[1]) / 2
    draw.text((x, y), text, font=font, fill=fill)


def draw_right_pil(draw: ImageDraw.ImageDraw, xy: tuple[float, float], text: str, font, fill="#333333") -> None:
    bbox = draw.textbbox((0, 0), text, font=font)
    draw.text((xy[0] - (bbox[2] - bbox[0]), xy[1]), text, font=font, fill=fill)


def draw_multiline_center_pil(draw: ImageDraw.ImageDraw, box: tuple[int, int, int, int], text: str, font, fill="#333333") -> None:
    x1, y1, x2, y2 = box
    lines = str(text or "").splitlines() or [""]
    measurements = [draw.textbbox((0, 0), line, font=font) for line in lines]
    heights = [bbox[3] - bbox[1] for bbox in measurements]
    total_height = sum(heights) + max(len(lines) - 1, 0) * 2
    y = y1 + ((y2 - y1) - total_height) / 2
    for line, bbox, line_height in zip(lines, measurements, heights):
        line_width = bbox[2] - bbox[0]
        draw.text((x1 + ((x2 - x1) - line_width) / 2, y), line, font=font, fill=fill)
        y += line_height + 2


def truncate_text_pil(draw: ImageDraw.ImageDraw, text: str, font, max_width: int) -> str:
    clean = str(text or "")
    if draw.textlength(clean, font=font) <= max_width:
        return clean
    while clean and draw.textlength(clean + "...", font=font) > max_width:
        clean = clean[:-1]
    return (clean + "...") if clean else ""


def draw_monthly_metric_card(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    value: str,
    bar_color: str,
    target_text: str,
    font_value,
    font_small,
    fill_ratio: float = 0.74,
) -> None:
    x1, y1, x2, y2 = box
    draw.rectangle(box, fill="white", outline="#e4e7ec")
    draw_centered_pil(draw, ((x1 + x2) / 2, y1 + (y2 - y1) * 0.38), value, font_value, "#5d626a")
    bar_x1 = x1 + 8
    bar_x2 = x2 - 8
    bar_y = y1 + int((y2 - y1) * 0.63)
    draw.rectangle((bar_x1, bar_y, bar_x2, bar_y + 11), fill="#eef1f4")
    draw.rectangle((bar_x1, bar_y, bar_x1 + int((bar_x2 - bar_x1) * max(min(fill_ratio, 1), 0)), bar_y + 11), fill=bar_color)
    draw.text((x1 + 8, y2 - 22), "vs Meta", font=font_small, fill="#6b7280")
    draw_right_pil(draw, (x2 - 8, y2 - 22), target_text, font_small, "#111111")


def create_kpi_dashboard_image(repo: Repository, group: str, start: str, end: str, path: Path, size: tuple[int, int]) -> None:
    report = repo.kpi_report(group, start, end)
    rows: list[KpiEquipmentRow] = report["rows"]
    totals = report["totals"]
    target_availability = parse_float(repo.setting("META_DISPONIBILIDAD", "85"), 85) or 85
    target_utilization = parse_float(repo.setting("META_UTILIZACION", "75"), 75) or 75
    target_tmef = parse_float(repo.setting("META_TMEF", "8"), 8) or 8
    target_tmpr = parse_float(repo.setting("META_TMPR", "4"), 4) or 4

    w, h = size
    img = Image.new("RGB", size, "#eeeeee")
    draw = ImageDraw.Draw(img)
    title_font = pil_font(max(16, int(h * 0.045)), True)
    section_font = pil_font(max(13, int(h * 0.035)), True)
    value_font = pil_font(max(21, int(h * 0.065)), True)
    small_font = pil_font(max(8, int(h * 0.018)))
    axis_font = pil_font(max(8, int(h * 0.022)), True)
    tab_font = pil_font(max(8, int(h * 0.022)))

    draw.rectangle((0, 0, w, max(28, int(h * 0.08))), fill="white")
    draw_centered_pil(draw, (w / 2, int(h * 0.045)), group, title_font, "#333333")

    side_w = int(w * 0.265)
    center_x = side_w + int(w * 0.025)
    right_x = w - side_w
    center_w = max(w - side_w * 2 - int(w * 0.05), int(w * 0.42))
    y_top = int(h * 0.095)
    section_gap = int(h * 0.28)
    card_h = int(h * 0.215)
    gap = 5
    card_w = (side_w - gap) // 2

    draw_centered_pil(draw, (side_w / 2, y_top + 11), "% Disponibilidad", section_font, "#7a7d82")
    draw_monthly_metric_card(draw, (0, y_top + 28, card_w, y_top + 28 + card_h), f"{totals['availability']:.1f} %", MGA_TEAL, f"Meta {target_availability:.1f}%", value_font, small_font, totals["availability"] / 100)
    draw_monthly_metric_card(draw, (card_w + gap, y_top + 28, side_w, y_top + 28 + card_h), f"{target_availability:.1f} %", MGA_TEAL, f"{totals['availability'] - target_availability:+.1f}%", value_font, small_font, target_availability / 100)

    y2 = y_top + section_gap
    draw_centered_pil(draw, (side_w / 2, y2 + 11), "% Utilizacion", section_font, "#7a7d82")
    draw_monthly_metric_card(draw, (0, y2 + 28, card_w, y2 + 28 + card_h), f"{totals['utilization']:.1f} %", "#d36b73", f"Meta {target_utilization:.1f}%", value_font, small_font, totals["utilization"] / 100)
    draw_monthly_metric_card(draw, (card_w + gap, y2 + 28, side_w, y2 + 28 + card_h), f"{target_utilization:.1f} %", "#d36b73", f"{totals['utilization'] - target_utilization:+.1f}%", value_font, small_font, target_utilization / 100)

    draw_centered_pil(draw, (right_x + side_w / 2, y_top + 11), "TMEF", section_font, "#7a7d82")
    draw_monthly_metric_card(draw, (right_x, y_top + 28, right_x + card_w, y_top + 28 + card_h), f"{totals['tmef']:.1f} hrs", MGA_TEAL, f"Meta {target_tmef:.1f} h", value_font, small_font, min(totals["tmef"] / max(target_tmef, 1), 1))
    draw_monthly_metric_card(draw, (right_x + card_w + gap, y_top + 28, w, y_top + 28 + card_h), f"{target_tmef:.1f} hrs", "#c00000", f"{totals['tmef'] - target_tmef:+.1f} h", value_font, small_font, 0.36)

    draw_centered_pil(draw, (right_x + side_w / 2, y2 + 11), "TMPR", section_font, "#7a7d82")
    draw_monthly_metric_card(draw, (right_x, y2 + 28, right_x + card_w, y2 + 28 + card_h), f"{totals['tmpr']:.1f} hrs", "#d36b73", f"Meta {target_tmpr:.1f} h", value_font, small_font, min(totals["tmpr"] / max(target_tmpr, 1), 1))
    draw_monthly_metric_card(draw, (right_x + card_w + gap, y2 + 28, w, y2 + 28 + card_h), f"{target_tmpr:.1f} hrs", "#d36b73", f"{target_tmpr - totals['tmpr']:+.1f} h", value_font, small_font, 0.38)

    chart_x = center_x
    chart_y = int(h * 0.12)
    chart_w = min(center_w, right_x - center_x - int(w * 0.02))
    chart_h = int(h * 0.75)
    draw.rectangle((chart_x, chart_y, chart_x + chart_w, chart_y + chart_h), fill="white")
    draw.text((chart_x + 5, chart_y + 5), "KPI", font=small_font, fill="#333333")
    tab_y = chart_y + 24
    labels = ["% Disponibilidad", "% Utilizacion", "TMEF", "TMPR"]
    tab_w = (chart_w - 20) // 4
    for idx, label in enumerate(labels):
        tx = chart_x + 5 + idx * (tab_w + 4)
        fill = MGA_TEAL if idx in (0, 2, 3) else "white"
        draw.rounded_rectangle((tx, tab_y, tx + tab_w, tab_y + 24), radius=3, fill=fill, outline="#222222", width=1)
        draw.text((tx + 7, tab_y + 6), label, font=tab_font, fill="#111111")

    plot_x = chart_x + int(chart_w * 0.08)
    plot_y = tab_y + 50
    plot_w = chart_w - int(chart_w * 0.14)
    plot_h = chart_h - 100
    for pct in range(0, 121, 20):
        yy = plot_y + plot_h - int(plot_h * pct / 120)
        draw.line((plot_x, yy, plot_x + plot_w, yy), fill="#d8dde3", width=1)
        draw.text((chart_x + 8, yy - 6), str(pct), font=small_font, fill="#4b5563")
    display = rows[:7]
    if not display:
        display = [KpiEquipmentRow("", "Sin datos", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "")] * 5
    bar_gap = max(8, int(plot_w * 0.035))
    bar_w = max(14, int((plot_w - bar_gap * (len(display) + 1)) / max(len(display), 1)))
    for idx, row in enumerate(display):
        value = max(min(row.availability, 120), 0)
        x = plot_x + bar_gap + idx * (bar_w + bar_gap)
        y = plot_y + plot_h - int(plot_h * value / 120)
        draw.rectangle((x, y, x + bar_w, plot_y + plot_h), fill=MGA_TEAL)
        draw_centered_pil(draw, (x + bar_w / 2, y - 12), f"{row.availability:.0f}", axis_font, "#5d626a")
        draw_centered_pil(draw, (x + bar_w / 2, plot_y + plot_h + 13), row.code or "-", small_font, "#5d626a")
        draw_centered_pil(draw, (x + bar_w / 2, plot_y + plot_h - 8), "0", axis_font, "#5d626a")
    target_y = plot_y + plot_h - int(plot_h * target_availability / 120)
    draw.line((plot_x, target_y, plot_x + plot_w, target_y), fill="#7f858c", width=1)
    img.save(path, quality=95)


def draw_pil_table_cell(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    text: str,
    font,
    fill: str,
    outline: str = "#222222",
    text_fill: str = "#666666",
    bold_center: bool = True,
) -> None:
    draw.rectangle(box, fill=fill, outline=outline)
    x1, y1, x2, y2 = box
    clipped = truncate_text_pil(draw, text, font, max(x2 - x1 - 6, 1))
    if bold_center:
        draw_centered_pil(draw, ((x1 + x2) / 2, (y1 + y2) / 2), clipped, font, text_fill)
    else:
        draw.text((x1 + 4, y1 + 3), clipped, font=font, fill=text_fill)


def create_kpi_table_image(repo: Repository, group: str, start: str, end: str, path: Path, size: tuple[int, int]) -> None:
    report = repo.kpi_report(group, start, end)
    rows: list[KpiEquipmentRow] = report["rows"]
    totals = report["totals"]
    w, h = size
    img = Image.new("RGB", size, "#eeeeee")
    draw = ImageDraw.Draw(img)
    title_font = pil_font(max(13, int(h * 0.055)), True)
    label_font = pil_font(max(9, int(h * 0.037)), True)
    table_font = pil_font(max(8, int(h * 0.031)), True)
    small_font = pil_font(max(7, int(h * 0.026)))

    draw_centered_pil(draw, (w / 2, int(h * 0.07)), "REPORTE MENSUAL DE INDICADORES", title_font, "#111111")
    draw.text((int(w * 0.36), int(h * 0.13)), "Dia Inicial:", font=label_font, fill="#777777")
    draw.rectangle((int(w * 0.44), int(h * 0.115), int(w * 0.50), int(h * 0.175)), fill="white")
    draw_centered_pil(draw, (int(w * 0.47), int(h * 0.145)), str(report["start_day"]), title_font, "#111111")
    draw.text((int(w * 0.62), int(h * 0.13)), "Dia Final:", font=label_font, fill="#777777")
    draw.rectangle((int(w * 0.70), int(h * 0.115), int(w * 0.76), int(h * 0.175)), fill="white")
    draw_centered_pil(draw, (int(w * 0.73), int(h * 0.145)), str(report["end_day"]), title_font, "#111111")

    table_top = int(h * 0.22)
    headers = ["# Eco", "Equipo", "Hrs Periodo", "Hrs MP", "Hrs MC", "Hrs Trab", "# Paradas", "% Disp", "% Util", "TMEF", "TMPR", "Confiabilidad", "Estatus"]
    weights = [0.55, 1.95, 0.8, 0.75, 0.75, 0.75, 0.8, 0.75, 0.75, 0.75, 0.75, 0.95, 1.25]
    total_weight = sum(weights)
    widths = [int(w * weight / total_weight) for weight in weights]
    widths[-1] += w - sum(widths)
    display_rows = rows[:8]
    total_label = "Total Equipos de Barrenacion" if "barrenacion" in group.lower() else "Total Equipos de Rezagado"
    table_rows = display_rows + [
        KpiEquipmentRow(
            "",
            total_label,
            totals["period"],
            totals["mp"],
            totals["mc"],
            totals["worked"],
            int(totals["stops"]),
            totals["availability"],
            totals["utilization"],
            totals["tmef"],
            totals["tmpr"],
            totals["reliability"],
            "",
        )
    ]
    row_count = len(table_rows) + 1
    row_h = max(16, int((h - table_top - 6) / max(row_count, 1)))
    x = 0
    for header, cw in zip(headers, widths):
        draw_pil_table_cell(draw, (x, table_top, x + cw, table_top + row_h), header, table_font, "white", "#222222", "#666666")
        x += cw
    for ridx, row in enumerate(table_rows, 1):
        is_total = ridx == len(table_rows)
        y = table_top + ridx * row_h
        fill = "#d9d9d9" if is_total else "#efefef"
        values = [
            row.code,
            row.description,
            f"{row.period_hours:.1f}" if not is_total else f"{row.period_hours:.2f}",
            f"{row.mp_hours:.1f}" if not is_total else f"{row.mp_hours:.2f}",
            f"{row.mc_hours:.1f}" if not is_total else f"{row.mc_hours:.2f}",
            f"{row.worked_hours:.1f}",
            f"{row.stops}",
            f"{row.availability:.1f} %",
            f"{row.utilization:.1f} %",
            f"{row.tmef:.1f}",
            f"{row.tmpr:.1f}",
            f"{row.reliability:.0f}%",
            row.status,
        ]
        x = 0
        for cidx, (value, cw) in enumerate(zip(values, widths)):
            cell_fill = "#ffd966" if is_total and cidx == 11 and "rezagado" not in group.lower() else fill
            text_fill = "#666666"
            if cidx == 7:
                text_fill = MGA_TEAL
            elif cidx in (8, 10) and (is_total or row.utilization < 50):
                text_fill = "#c76870"
            elif cidx == 12 and value:
                text_fill = MGA_TEAL if "NO" not in value.upper() else "#c76870"
            draw_pil_table_cell(draw, (x, y, x + cw, y + row_h), value, table_font if cidx != 1 else small_font, cell_fill, "#222222", text_fill)
            x += cw
    img.save(path, quality=95)


def create_tire_life_image(repo: Repository, path: Path, size: tuple[int, int], month_name: str, year: int) -> None:
    severity_order = {"CRITICA": 0, "PROXIMA": 1, "REVISION": 2, "OK": 3, "ALMACEN": 4, "BAJA": 5}
    rows = sorted(
        repo.tire_rows("Todas"),
        key=lambda row: (
            row.equipment_code or "ZZZ",
            severity_order.get(row.control_status, 9),
            row.position or "",
            row.tire_code,
        ),
    )
    summary = tire_report_summary(rows)
    w, h = size
    img = Image.new("RGB", size, "white")
    draw = ImageDraw.Draw(img)
    title_font = pil_font(max(14, int(h * 0.042)), True)
    metric_font = pil_font(max(12, int(h * 0.030)), True)
    metric_label_font = pil_font(max(7, int(h * 0.018)), True)
    header_font = pil_font(max(7, int(h * 0.022)), True)
    cell_font = pil_font(max(7, int(h * 0.021)))
    draw.rectangle((0, 0, w, h), fill="#f6f8fb", outline="#cbd5e1")
    header_h = int(h * 0.10)
    draw.rectangle((0, 0, w, header_h), fill=MGA_BLUE)
    draw_centered_pil(draw, (w / 2, int(header_h * 0.50)), f"VIDA UTIL DE LLANTAS - {month_name.upper()} {year}", title_font, "white")
    if not rows:
        draw_centered_pil(draw, (w / 2, h / 2), "Sin registros de llantas", title_font, "#667085")
        img.save(path, quality=95)
        return

    metric_top = header_h + max(5, int(h * 0.015))
    metric_h = max(42, int(h * 0.105))
    metric_gap = max(4, int(w * 0.012))
    metric_specs = [
        ("Llantas", f"{summary['total']}", MGA_BLUE),
        ("Vida prom.", f"{float(summary['avg_life']):.0f}%", MGA_TEAL),
        ("Criticas", f"{summary['critical']}", MGA_RED if summary["critical"] else MGA_TEAL),
        ("Proximas", f"{summary['soon']}", "#f59e0b" if summary["soon"] else MGA_TEAL),
        ("Hrs rest. prom.", f"{float(summary['avg_remaining']):.0f}", "#334155"),
    ]
    metric_w = int((w - metric_gap * (len(metric_specs) + 1)) / len(metric_specs))
    for idx, (label, value, color) in enumerate(metric_specs):
        x1 = metric_gap + idx * (metric_w + metric_gap)
        x2 = x1 + metric_w
        draw.rounded_rectangle((x1, metric_top, x2, metric_top + metric_h), radius=6, fill="white", outline="#cbd5e1")
        draw_centered_pil(draw, ((x1 + x2) / 2, metric_top + metric_h * 0.38), value, metric_font, color)
        draw_centered_pil(draw, ((x1 + x2) / 2, metric_top + metric_h * 0.74), label, metric_label_font, "#475569")

    headers = ["Equipo", "Llanta", "Pos.", "Hrs uso", "Hrs rest.", "% vida", "% piso", "KPI"]
    weights = [0.13, 0.19, 0.075, 0.105, 0.105, 0.185, 0.095, 0.115]
    widths = [int(w * weight / sum(weights)) for weight in weights]
    widths[-1] += w - sum(widths)
    table_top = metric_top + metric_h + max(6, int(h * 0.018))
    max_rows = min(len(rows), 13)
    row_h = max(16, int((h - table_top - 10) / (max_rows + 1)))
    x = 0
    for header, cw in zip(headers, widths):
        draw_pil_table_cell(draw, (x, table_top, x + cw, table_top + row_h), header, header_font, "#e9eef6", "#334155", "#334155")
        x += cw

    for idx, row in enumerate(rows[:max_rows], 1):
        y = table_top + idx * row_h
        x = 0
        fill = "white" if idx % 2 else "#f8fafc"
        status_color = {
            "CRITICA": MGA_RED,
            "PROXIMA": "#f59e0b",
            "REVISION": "#2563eb",
            "OK": MGA_TEAL,
            "ALMACEN": "#64748b",
            "BAJA": "#991b1b",
        }.get(row.control_status, "#334155")
        values = [
            row.equipment_code or "-",
            row.tire_code,
            row.position,
            f"{row.hours_used:.0f}",
            f"{row.life_remaining_hours:.0f}",
            "",
            f"{row.tread_remaining_percent:.0f}%",
            row.control_status,
        ]
        for cidx, (value, cw) in enumerate(zip(values, widths)):
            if cidx == 5:
                draw.rectangle((x, y, x + cw, y + row_h), fill=fill, outline="#cbd5e1")
                bar_x1 = x + 6
                bar_x2 = x + cw - max(30, int(cw * 0.23))
                bar_y = y + max(5, (row_h - 8) // 2)
                draw.rectangle((bar_x1, bar_y, bar_x2, bar_y + 9), fill="#e5e7eb")
                color = MGA_TEAL if row.life_percent < 80 else "#f59e0b" if row.life_percent < 100 else MGA_RED
                draw.rectangle(
                    (bar_x1, bar_y, bar_x1 + int((bar_x2 - bar_x1) * min(row.life_percent, 100) / 100), bar_y + 9),
                    fill=color,
                )
                draw_right_pil(draw, (x + cw - 6, y + 4), f"{row.life_percent:.0f}%", cell_font, "#344054")
            else:
                text_fill = status_color if cidx == 7 else "#344054"
                draw_pil_table_cell(draw, (x, y, x + cw, y + row_h), value, cell_font, fill, "#cbd5e1", text_fill)
            x += cw
    img.save(path, quality=95)


def tire_kpi_equipment_display(code: str, description: str) -> str:
    clean_code = str(code or "").strip().upper()
    text = str(description or "").upper()
    for token in ("1030", "1300", "1600", "R1300", "R1600"):
        if token in text:
            number = token.replace("R", "")
            return f"{clean_code}\n({number})"
    return clean_code


def draw_dashed_pil_line(draw: ImageDraw.ImageDraw, xy: tuple[int, int, int, int], fill: str = "#111111", width: int = 1, dash: int = 7) -> None:
    x1, y1, x2, y2 = xy
    if x1 == x2:
        y = y1
        while y < y2:
            draw.line((x1, y, x2, min(y + dash, y2)), fill=fill, width=width)
            y += dash * 2
        return
    x = x1
    while x < x2:
        draw.line((x, y1, min(x + dash, x2), y2), fill=fill, width=width)
        x += dash * 2


def build_tire_kpi_format_image(repo: Repository, size: tuple[int, int], month_name: str, year: int) -> Image.Image:
    rows = [
        row
        for row in repo.tire_rows("Todas")
        if row.equipment_code and str(row.status or "").upper() != "BAJA"
    ]
    equipment_rows = repo.conn.execute("SELECT code, description FROM equipment WHERE active=1").fetchall()
    descriptions = {canonical_equipment_code(row["code"]): equipment_description_for(row["code"], row["description"]) for row in equipment_rows}
    position_order = {value: idx for idx, value in enumerate(TIRE_POSITIONS)}
    severity_order = {"CRITICA": 0, "PROXIMA": 1, "REVISION": 2, "OK": 3, "ALMACEN": 4, "BAJA": 5}

    grouped: dict[str, list[TireRow]] = {}
    for row in rows:
        grouped.setdefault(canonical_equipment_code(row.equipment_code), []).append(row)

    def percent_value(row: TireRow) -> float:
        return row.tread_remaining_percent if row.tread_remaining_percent > 0 else row.life_percent

    grouped_items = sorted(grouped.items(), key=lambda item: (min(percent_value(row) for row in item[1]), item[0]))
    w, h = size
    img = Image.new("RGB", size, "black")
    draw = ImageDraw.Draw(img)
    header_font = pil_font(max(18, int(h * 0.028)), True)
    equipment_font = pil_font(max(15, int(h * 0.024)), True)
    cell_font = pil_font(max(14, int(h * 0.022)))
    percent_font = pil_font(max(14, int(h * 0.022)))
    message_font = pil_font(max(16, int(h * 0.026)), True)

    col_widths = [int(w * 0.325), int(w * 0.16), int(w * 0.315)]
    col_widths.append(w - sum(col_widths))
    xs = [0]
    for cw in col_widths:
        xs.append(xs[-1] + cw)

    header_h = max(70, int(h * 0.090))
    headers = ["EQUIPO", "LLANTA", "MARCA", "VIDA UTIL"]
    for idx, header in enumerate(headers):
        draw.rectangle((xs[idx], 0, xs[idx + 1], header_h), fill=MGA_BLUE, outline="#111111", width=2)
        draw_centered_pil(draw, ((xs[idx] + xs[idx + 1]) / 2, header_h / 2), header, header_font, "white")

    if not grouped_items:
        draw_centered_pil(draw, (w / 2, h / 2), "Sin registros de llantas", message_font, "white")
        return img

    y = header_h
    row_h = max(30, int(h * 0.045))
    min_block_h = max(112, int(h * 0.145))
    for code, group_rows in grouped_items:
        sorted_rows = sorted(
            group_rows,
            key=lambda row: (
                percent_value(row),
                severity_order.get(row.control_status, 9),
                position_order.get(row.position, 99),
                row.position,
                row.tire_code,
            ),
        )[:2]
        block_h = max(min_block_h, row_h * max(len(sorted_rows), 1) + int(row_h * 1.4))
        if y + block_h > h:
            break
        draw.rectangle((xs[0], y, xs[1], y + block_h), fill="#bfbfbf", outline="#111111", width=2)
        draw_multiline_center_pil(
            draw,
            (xs[0], y, xs[1], y + block_h),
            tire_kpi_equipment_display(code, descriptions.get(code, "")),
            equipment_font,
            "black",
        )
        draw.rectangle((xs[1], y, w, y + block_h), fill="black", outline="#111111", width=2)
        data_h = row_h * max(len(sorted_rows), 1)
        data_y = y + int((block_h - data_h) / 2)
        if not sorted_rows:
            sorted_rows = [
                TireRow(0, "", code, "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", 0, 0, "", "")
            ]
        for idx, row in enumerate(sorted_rows):
            cy = data_y + idx * row_h
            percent = percent_value(row)
            tire_label = row.position or row.tire_code
            brand_label = row.brand or row.model or row.tire_code
            percent_fill = "#ff0000" if percent <= 35 else "white"
            draw_pil_table_cell(draw, (xs[1], cy, xs[2], cy + row_h), tire_label, cell_font, "white", "#111111", "black")
            draw_pil_table_cell(draw, (xs[2], cy, xs[3], cy + row_h), brand_label, cell_font, "white", "#111111", "black", bold_center=False)
            draw_pil_table_cell(draw, (xs[3], cy, xs[4], cy + row_h), f"{percent:.0f}%", percent_font, percent_fill, "#111111", "black")
            if idx < len(sorted_rows) - 1:
                sep_y = cy + row_h
                draw_dashed_pil_line(draw, (xs[2] + 8, sep_y, xs[4] - 8, sep_y), "#111111", width=1)
        y += block_h
    return img


def create_diesel_consumption_image(repo: Repository, path: Path, size: tuple[int, int], start: str, end: str, month_name: str, year: int) -> None:
    totals: dict[str, float] = {}
    for row in repo.work_order_rows(start, end):
        code = row["equipment_code"] or row["equipment_number"] or "SIN EQUIPO"
        amount = parse_float(row["diesel_meter"], 0) or 0
        if amount:
            totals[code] = totals.get(code, 0) + amount
    if not totals:
        for row in repo.capture_rows(start, end):
            text = f"{row['code']} {row['description']} {row['component']}".upper()
            if "DIESEL" in text:
                totals[row["code"]] = totals.get(row["code"], 0) + (parse_float(row["worked_hours"], 0) or 0)

    w, h = size
    img = Image.new("RGB", size, "white")
    draw = ImageDraw.Draw(img)
    title_font = pil_font(max(11, int(w * 0.055)), True)
    header_font = pil_font(max(8, int(w * 0.038)), True)
    cell_font = pil_font(max(8, int(w * 0.035)))
    draw.rectangle((0, 0, w, h), fill="#f8fafc", outline="#cbd5e1")
    draw.rectangle((0, 0, w, int(h * 0.10)), fill=MGA_BLUE)
    draw_centered_pil(draw, (w / 2, int(h * 0.035)), "CONSUMO DE DIESEL", title_font, "white")
    draw_centered_pil(draw, (w / 2, int(h * 0.073)), f"{month_name.upper()} {year}", header_font, "white")
    table_top = int(h * 0.13)
    row_h = max(20, int((h - table_top - 45) / 13))
    headers = ["EQUIPO", "ACUM."]
    widths = [int(w * 0.58), w - int(w * 0.58)]
    x = 0
    for header, cw in zip(headers, widths):
        draw_pil_table_cell(draw, (x, table_top, x + cw, table_top + row_h), header, header_font, "#e9eef6", "#334155", "#334155")
        x += cw
    ordered = sorted(totals.items(), key=lambda item: item[1], reverse=True)[:12]
    if not ordered:
        ordered = [("SIN DATOS", 0)]
    total = sum(value for _code, value in ordered)
    for idx, (code, amount) in enumerate(ordered, 1):
        y = table_top + idx * row_h
        fill = "white" if idx % 2 else "#f1f5f9"
        draw_pil_table_cell(draw, (0, y, widths[0], y + row_h), code, cell_font, fill, "#cbd5e1", "#334155")
        draw_pil_table_cell(draw, (widths[0], y, w, y + row_h), f"{amount:.1f}", cell_font, fill, "#cbd5e1", MGA_TEAL)
    y = h - 34
    draw.rectangle((0, y, widths[0], h), fill="#d9d9d9", outline="#334155")
    draw.rectangle((widths[0], y, w, h), fill="#c55a11", outline="#334155")
    draw_centered_pil(draw, (widths[0] / 2, y + 16), "TOTAL", header_font, "#334155")
    draw_centered_pil(draw, (widths[0] + widths[1] / 2, y + 16), f"{total:.1f}", header_font, "white")
    img.save(path, quality=95)


def oil_report_row_total(row: OilEquipmentRow) -> float:
    return sum(getattr(row, column) for _label, column in OIL_REPORT_COLUMNS)


def oil_report_total(totals: dict[str, float]) -> float:
    return sum(totals[column] for _label, column in OIL_REPORT_COLUMNS)


def draw_oil_metric_section(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    title: str,
    period_value: float,
    accumulated_value: float,
    bar_color: str,
    title_font,
    value_font,
    small_font,
) -> None:
    x1, y1, x2, y2 = box
    title_h = max(24, int((y2 - y1) * 0.24))
    gap = 6
    card_y1 = y1 + title_h
    card_w = (x2 - x1 - gap) // 2
    draw.rectangle((x1, y1, x2, y1 + title_h), fill="white", outline="#e5e7eb")
    draw_centered_pil(draw, ((x1 + x2) / 2, y1 + title_h / 2), title, title_font, "#707780")
    cards = [
        (x1, card_y1, x1 + card_w, y2, period_value, "Consumo semanal", bar_color),
        (x1 + card_w + gap, card_y1, x2, y2, accumulated_value, "Consumo total acumulado", "#a40000" if bar_color != MGA_TEAL else bar_color),
    ]
    for cx1, cy1, cx2, cy2, value, caption, color in cards:
        draw.rectangle((cx1, cy1, cx2, cy2), fill="white")
        draw_centered_pil(draw, ((cx1 + cx2) / 2, cy1 + (cy2 - cy1) * 0.32), f"{value:.2f}", value_font, "#777d86")
        bar_y = cy1 + int((cy2 - cy1) * 0.56)
        draw.rectangle((cx1 + 4, bar_y, cx2 - 4, bar_y + max(7, int((cy2 - cy1) * 0.10))), fill="#eef1f4")
        draw.rectangle((cx1 + 4, bar_y, cx2 - 4, bar_y + max(7, int((cy2 - cy1) * 0.10))), fill=color)
        draw_centered_pil(draw, ((cx1 + cx2) / 2, cy2 - max(15, int((cy2 - cy1) * 0.14))), caption, small_font, "#4b5563")


def draw_oil_chart(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    rows: list[OilEquipmentRow],
    title_font,
    axis_font,
    small_font,
) -> None:
    x1, y1, x2, y2 = box
    draw.rectangle(box, fill="white", outline="#d1d5db")
    chart_rows = [row for row in rows if oil_report_row_total(row) > 0]
    chart_rows.sort(key=oil_report_row_total, reverse=True)
    if not chart_rows:
        chart_rows = rows[:6]
    chart_rows = chart_rows[:6]
    if not chart_rows:
        draw_centered_pil(draw, ((x1 + x2) / 2, (y1 + y2) / 2), "Sin datos de aceites", title_font, "#667085")
        return

    plot_x = x1 + int((x2 - x1) * 0.07)
    plot_y = y1 + int((y2 - y1) * 0.11)
    plot_w = int((x2 - x1) * 0.88)
    plot_h = int((y2 - y1) * 0.64)
    max_value = max(max(getattr(row, column) for _label, column in OIL_REPORT_COLUMNS) for row in chart_rows)
    axis_max = max(100, int(((max_value * 1.25) + 9) // 10 * 10))
    colors_by_column = {
        "oil_motor_15w40": "#4472c4",
        "oil_hco_iso68": "#ed7d31",
        "oil_trans_sae30": "#a5a5a5",
        "oil_sae50": "#ffc000",
        "oil_85w140": "#5b9bd5",
    }
    for value in range(0, axis_max + 1, max(axis_max // 5, 10)):
        yy = plot_y + plot_h - int(plot_h * value / axis_max)
        draw.line((plot_x, yy, plot_x + plot_w, yy), fill="#d9d9d9", width=1)
        draw_right_pil(draw, (plot_x - 10, yy - 8), str(value), axis_font, "#111111")

    cluster_w = plot_w / max(len(chart_rows), 1)
    bar_w = max(2, int(cluster_w / (len(OIL_REPORT_COLUMNS) + 2)))
    for idx, row in enumerate(chart_rows):
        cluster_x = plot_x + idx * cluster_w + max(2, int(cluster_w * 0.13))
        for series_idx, (_label, column) in enumerate(OIL_REPORT_COLUMNS):
            value = getattr(row, column)
            bar_h = int(plot_h * value / axis_max) if axis_max else 0
            bx1 = int(cluster_x + series_idx * bar_w)
            bx2 = bx1 + max(1, bar_w - 1)
            by1 = plot_y + plot_h - bar_h
            if value:
                draw.rectangle((bx1, by1, bx2, plot_y + plot_h), fill=colors_by_column[column])
            label = f"{value:.0f}" if abs(value - round(value)) < 0.01 else f"{value:.1f}"
            draw_centered_pil(draw, ((bx1 + bx2) / 2, by1 - 10 if value else plot_y + plot_h - 10), label, small_font, "#111111")
        draw_centered_pil(draw, (cluster_x + (len(OIL_REPORT_COLUMNS) * bar_w) / 2, plot_y + plot_h + 18), row.code, axis_font, "#111111")

    legend_y = y2 - int((y2 - y1) * 0.08)
    legend_x = x1 + int((x2 - x1) * 0.25)
    for label, column in OIL_REPORT_COLUMNS:
        draw.rectangle((legend_x, legend_y - 5, legend_x + 10, legend_y + 5), fill=colors_by_column[column])
        draw.text((legend_x + 15, legend_y - 9), label, font=axis_font, fill="#111111")
        legend_x += int((x2 - x1) * 0.14)


def draw_oil_table(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    report: dict,
    title_font,
    header_font,
    cell_font,
    small_font,
) -> None:
    x1, y1, x2, y2 = box
    table_w = x2 - x1
    draw.rectangle((x1, y1 - 68, x2, y1 - 6), fill="#f3f3f3")
    draw_centered_pil(draw, ((x1 + x2) / 2, y1 - 52), "REPORTE SEMANAL CONSUMO DE ACEITES", title_font, "#111111")
    draw.text((x1 + int(table_w * 0.40), y1 - 28), "Dia Inicial:", font=header_font, fill="#707780")
    draw.rectangle((x1 + int(table_w * 0.52), y1 - 42, x1 + int(table_w * 0.61), y1 - 18), fill="white")
    draw_centered_pil(draw, (x1 + int(table_w * 0.565), y1 - 30), str(report["start_day"]), header_font, "#111111")
    draw.text((x1 + int(table_w * 0.74), y1 - 28), "Dia Final:", font=header_font, fill="#707780")
    draw.rectangle((x1 + int(table_w * 0.84), y1 - 42, x1 + int(table_w * 0.93), y1 - 18), fill="white")
    draw_centered_pil(draw, (x1 + int(table_w * 0.885), y1 - 30), str(report["end_day"]), header_font, "#111111")

    headers = ["# Eco", "Equipo", "Hrs\nPeriodo", "Hrs\nTrab", "Consumo\nMotor\n15W40", "Consumo\nISO 68", "SAE30", "SAE 50", "85W140"]
    weights = [1.05, 2.65, 0.95, 0.95, 1.05, 0.95, 0.95, 0.95, 0.95]
    widths = [int(table_w * weight / sum(weights)) for weight in weights]
    widths[-1] += table_w - sum(widths)
    table_rows: list[tuple[str, OilEquipmentRow | dict, str]] = []
    subtotal_labels = {
        "BARRENACION": "ACUMULADO EQ'S DE\nBARRENACION",
        "REZAGADO": "EQUIPO REZAGADO",
        "UTILITARIO": "EQUIPO UTILITARIO",
    }
    for group_name in OIL_REPORT_GROUPS:
        group_rows = report["groups"].get(group_name, [])
        for row in group_rows:
            table_rows.append(("row", row, group_name))
        if group_rows:
            table_rows.append(("subtotal", report["group_totals"][group_name], subtotal_labels[group_name]))
    table_rows.append(("total", report["totals"], "Total de Aceite Utilizado"))
    if len(table_rows) == 1:
        table_rows.insert(0, ("empty", {}, "Sin datos de aceites"))

    row_h = max(14, min(28, int((y2 - y1) / max(len(table_rows) + 1, 1))))
    header_h = max(row_h + 4, 30)
    x = x1
    for header, cw in zip(headers, widths):
        draw.rectangle((x, y1, x + cw, y1 + header_h), fill="white", outline="#111111")
        draw_multiline_center_pil(draw, (x, y1, x + cw, y1 + header_h), header, header_font, "#666666")
        x += cw

    current_y = y1 + header_h
    for kind, source, label in table_rows:
        x = x1
        is_total = kind == "total"
        is_subtotal = kind == "subtotal"
        is_empty = kind == "empty"
        fill = "#fff200" if is_total else "#ffd966" if is_subtotal else "#efefef"
        if kind == "row":
            row = source
            assert isinstance(row, OilEquipmentRow)
            values = [
                row.code,
                row.description,
                f"{row.period_hours:.1f}",
                f"{row.worked_hours:.1f}" if row.worked_hours else "",
                f"{row.oil_motor_15w40:.2f}",
                f"{row.oil_hco_iso68:.1f}",
                f"{row.oil_trans_sae30:.2f}",
                f"{row.oil_sae50:.2f}",
                f"{row.oil_85w140:.2f}",
            ]
        elif is_empty:
            values = ["", label, "", "", "0.00", "0.0", "0.00", "0.00", "0.00"]
        else:
            totals = source
            assert isinstance(totals, dict)
            values = [
                "",
                label,
                f"{totals['period']:.1f}" if not is_total else "",
                f"{totals['worked']:.1f}",
                f"{totals['oil_motor_15w40']:.2f}",
                f"{totals['oil_hco_iso68']:.1f}",
                f"{totals['oil_trans_sae30']:.1f}",
                f"{totals['oil_sae50']:.1f}",
                f"{totals['oil_85w140']:.1f}",
            ]
        for cidx, (value, cw) in enumerate(zip(values, widths)):
            cell_fill = fill
            if is_total:
                cell_fill = "#fff200"
            elif is_subtotal and cidx in (1, 4, 5, 6, 7, 8):
                cell_fill = "#ffd966"
            text_fill = "#666666"
            if cidx >= 4 and not is_total and not is_subtotal:
                numeric_value = parse_float(value, 0) or 0
                text_fill = "#f05b5b" if numeric_value == 0 else "#666666"
            draw.rectangle((x, current_y, x + cw, current_y + row_h), fill=cell_fill, outline="#111111")
            if "\n" in str(value):
                draw_multiline_center_pil(draw, (x, current_y, x + cw, current_y + row_h), str(value), small_font, text_fill)
            else:
                draw_pil_table_cell(draw, (x, current_y, x + cw, current_y + row_h), str(value), small_font if cidx == 1 else cell_font, cell_fill, "#111111", text_fill)
            x += cw
        current_y += row_h
        if current_y > y2:
            break


def draw_lubricant_stock_panel(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    rows: list[LubricantOrderRow],
    title_font,
    header_font,
    cell_font,
    small_font,
) -> None:
    x1, y1, x2, y2 = box
    draw.rectangle(box, fill="white", outline="#cbd5e1")
    header_h = max(34, int((y2 - y1) * 0.09))
    draw.rectangle((x1, y1, x2, y1 + header_h), fill=MGA_BLUE)
    draw_centered_pil(draw, ((x1 + x2) / 2, y1 + header_h / 2), "PEDIDO DE LUBRICANTES", title_font, "white")
    total_weekly_order = sum(row.weekly_order_liters for row in rows)
    total_fortnight_order = sum(row.fortnight_order_liters for row in rows)
    total_order = sum(row.monthly_order_liters for row in rows)
    kpi_y = y1 + header_h
    kpi_h = max(46, int((y2 - y1) * 0.12))
    kpis = [
        ("Pedido 7d", f"{total_weekly_order:.1f} L", MGA_RED if total_weekly_order else MGA_TEAL),
        ("Pedido 15d", f"{total_fortnight_order:.1f} L", MGA_RED if total_fortnight_order else MGA_TEAL),
        ("Pedido 30d", f"{total_order:.1f} L", MGA_RED if total_order else MGA_TEAL),
    ]
    card_w = (x2 - x1) / 3
    for idx, (label, value, color) in enumerate(kpis):
        cx1 = int(x1 + idx * card_w)
        cx2 = int(x1 + (idx + 1) * card_w)
        draw.rectangle((cx1, kpi_y, cx2, kpi_y + kpi_h), fill="#f8fafc", outline="#e2e8f0")
        draw_centered_pil(draw, ((cx1 + cx2) / 2, kpi_y + kpi_h * 0.35), value, header_font, color)
        draw_centered_pil(draw, ((cx1 + cx2) / 2, kpi_y + kpi_h * 0.72), label, small_font, "#475569")

    table_y = kpi_y + kpi_h + 6
    headers = ["Lubricante", "Nec. 7d", "Ped. 7d", "Ped. 15d", "Ped. 30d"]
    weights = [1.65, 0.7, 0.75, 0.75, 0.8]
    table_w = x2 - x1
    widths = [int(table_w * weight / sum(weights)) for weight in weights]
    widths[-1] += table_w - sum(widths)
    row_h = max(20, min(30, int((y2 - table_y - 8) / max(min(len(rows), 8) + 1, 1))))
    x = x1
    for header, cw in zip(headers, widths):
        draw_pil_table_cell(draw, (x, table_y, x + cw, table_y + row_h), header, small_font, "#e2e8f0", "#94a3b8", "#0f172a")
        x += cw
    display_rows = sorted(rows, key=lambda row: (0 if row.monthly_order_liters > 0 else 1, row.name))[:8]
    if not display_rows:
        display_rows = [LubricantOrderRow(0, "Sin datos", "", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 1)]
    for idx, row in enumerate(display_rows, 1):
        y = table_y + idx * row_h
        if y + row_h > y2:
            break
        status_color = MGA_RED if row.monthly_order_liters > 0 else MGA_TEAL
        values = [
            row.name.replace("Aceite ", ""),
            f"{row.weekly_liters:.1f}",
            f"{row.weekly_order_liters:.1f}",
            f"{row.fortnight_order_liters:.1f}",
            f"{row.monthly_order_liters:.1f}",
        ]
        x = x1
        fill = "white" if idx % 2 else "#f8fafc"
        for cidx, (value, cw) in enumerate(zip(values, widths)):
            text_fill = status_color if cidx == 4 else "#334155"
            draw_pil_table_cell(draw, (x, y, x + cw, y + row_h), value, cell_font, fill, "#e2e8f0", text_fill)
            x += cw


def build_oil_report_image(repo: Repository, start: str, end: str, month_name: str, year: int, size: tuple[int, int]) -> Image.Image:
    report = repo.oil_report(start, end)
    accumulated_start = date(year, 1, 1).isoformat()
    accumulated_report = repo.oil_report(accumulated_start, end)
    w, h = size
    img = Image.new("RGB", size, "#eeeeee")
    draw = ImageDraw.Draw(img)
    title_font = pil_font(max(18, int(h * 0.022)), True)
    section_font = pil_font(max(14, int(h * 0.018)), True)
    value_font = pil_font(max(28, int(h * 0.035)), True)
    small_font = pil_font(max(9, int(h * 0.012)))
    axis_font = pil_font(max(10, int(h * 0.014)))
    table_title_font = pil_font(max(13, int(h * 0.015)), True)
    table_header_font = pil_font(max(9, int(h * 0.012)), True)
    table_cell_font = pil_font(max(8, int(h * 0.011)), True)
    month_label = f"{MONTH_SHORT_NAMES[max(min(MONTH_NAME_TO_NUMBER.get(month_name, 1), 12), 1) - 1]}-{str(year)[-2:]}"

    top_h = max(30, int(h * 0.036))
    draw.rectangle((0, 0, w, top_h), fill="white")
    draw_centered_pil(draw, (w / 2, top_h / 2), 'Consumo de aceite de equipos "Providencia"', title_font, "#333333")
    draw_centered_pil(draw, (int(w * 0.23), top_h / 2), month_label, section_font, "#111111")
    draw_centered_pil(draw, (int(w * 0.94), top_h / 2), month_label, section_font, "#111111")

    side_w = int(w * 0.265)
    center_gap = int(w * 0.015)
    center_x = side_w + center_gap
    right_x = w - side_w
    center_w = right_x - center_x - center_gap
    section_h = int(h * 0.125)
    section_1_y = top_h + int(h * 0.005)
    section_2_y = section_1_y + section_h + int(h * 0.052)
    totals = report["totals"]
    acc_totals = accumulated_report["totals"]
    metric_specs = [
        ((0, section_1_y, side_w - 6, section_1_y + section_h), "Consumo de Aceite HCO", "oil_hco_iso68", MGA_TEAL),
        ((0, section_2_y, side_w - 6, section_2_y + section_h), "Consumo de Aceite SAE 30", "oil_trans_sae30", "#d76f75"),
        ((right_x + 6, section_1_y, w, section_1_y + section_h), "Consumo de Aceite de Motor", "oil_motor_15w40", "#d76f75"),
        ((right_x + 6, section_2_y, w, section_2_y + section_h), "Consumo de Aceite SAE 50", "oil_sae50", "#d76f75"),
    ]
    for box, title, column, color in metric_specs:
        draw_oil_metric_section(
            draw,
            box,
            title,
            totals[column],
            max(acc_totals[column], totals[column]),
            color,
            section_font,
            value_font,
            small_font,
        )

    chart_box = (center_x, top_h + int(h * 0.020), center_x + center_w, int(h * 0.425))
    draw_oil_chart(draw, chart_box, report["rows"], title_font, axis_font, small_font)

    table_x = int(w * 0.07)
    table_top = int(h * 0.525)
    table_w = int(w * 0.64)
    table_box = (table_x, table_top, table_x + table_w, h - int(h * 0.025))
    draw_oil_table(draw, table_box, report, table_title_font, table_header_font, table_cell_font, small_font)
    stock_box = (table_x + table_w + int(w * 0.018), table_top, w - int(w * 0.025), h - int(h * 0.025))
    draw_lubricant_stock_panel(
        draw,
        stock_box,
        repo.lubricant_order_projection(start)["rows"],
        table_title_font,
        table_header_font,
        table_cell_font,
        small_font,
    )
    return img


def create_oil_report_image(repo: Repository, path: Path, size: tuple[int, int], start: str, end: str, month_name: str, year: int) -> None:
    img = build_oil_report_image(repo, start, end, month_name, year, size)
    img.save(path, quality=95)


def export_oil_report_pdf(repo: Repository, path: Path, year: int, month: int) -> None:
    start, end = month_bounds_for(year, month)
    month_name = MONTH_NAMES[month - 1]
    path.parent.mkdir(parents=True, exist_ok=True)
    img = build_oil_report_image(repo, start, end, month_name, year, (1600, 1200))
    img.save(path, "PDF", resolution=150.0)


def iter_ppt_shapes(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_ppt_shapes(shape.shapes)


def update_monthly_presentation_text(prs: Presentation, month_name: str, year: int) -> None:
    replacements = {
        "Reporte Mensual Abril": f"Reporte Mensual {month_name} {year}",
        "REPORTE MENSUAL ABRIL": f"REPORTE MENSUAL {month_name.upper()} {year}",
        "Mes de Abril": f"Mes de {month_name} {year}",
        "MES DE ABRIL": f"MES DE {month_name.upper()} {year}",
        "Abril": month_name,
        "ABRIL": month_name.upper(),
    }
    for slide in prs.slides:
        for shape in iter_ppt_shapes(slide.shapes):
            if not getattr(shape, "has_text_frame", False):
                continue
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    text = run.text
                    for source, target in replacements.items():
                        text = text.replace(source, target)
                    run.text = text


def picture_pixel_size(shape) -> tuple[int, int]:
    try:
        image = Image.open(BytesIO(shape.image.blob))
        return max(image.size[0], 1), max(image.size[1], 1)
    except Exception:
        return max(int(shape.width / 9525), 1), max(int(shape.height / 9525), 1)


def replace_ppt_picture(slide, shape, image_path: Path) -> None:
    left, top, width, height = shape.left, shape.top, shape.width, shape.height
    parent = shape._element.getparent()
    index = parent.index(shape._element)
    parent.remove(shape._element)
    new_picture = slide.shapes.add_picture(str(image_path), left, top, width, height)
    new_element = new_picture._element
    parent.remove(new_element)
    parent.insert(index, new_element)


def replace_slide_report_pictures(slide, tmp_dir: Path, repo: Repository, group: str, start: str, end: str) -> None:
    pictures = [shape for shape in slide.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
    if len(pictures) < 2:
        return
    pictures.sort(key=lambda item: item.top)
    top_shape, table_shape = pictures[0], pictures[1]
    dashboard_path = tmp_dir / f"{safe_file_part(group)}_dashboard.jpg"
    table_path = tmp_dir / f"{safe_file_part(group)}_table.jpg"
    create_kpi_dashboard_image(repo, group, start, end, dashboard_path, picture_pixel_size(top_shape))
    create_kpi_table_image(repo, group, start, end, table_path, picture_pixel_size(table_shape))
    replace_ppt_picture(slide, top_shape, dashboard_path)
    replace_ppt_picture(slide, table_shape, table_path)


def replace_single_picture(slide, image_path: Path) -> None:
    pictures = [shape for shape in slide.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
    if not pictures:
        return
    target = max(pictures, key=lambda shape: shape.width * shape.height)
    replace_ppt_picture(slide, target, image_path)


def slide_text(slide) -> str:
    values = []
    for shape in iter_ppt_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False):
            values.append(shape.text)
    return " ".join(values).upper()


def add_full_slide_picture(slide, prs: Presentation, image_path: Path) -> None:
    slide.shapes.add_picture(str(image_path), 0, 0, width=prs.slide_width, height=prs.slide_height)


def replace_or_add_oil_report_slide(
    repo: Repository,
    prs: Presentation,
    tmp_dir: Path,
    start: str,
    end: str,
    month_name: str,
    year: int,
) -> None:
    target_slide = None
    for slide in prs.slides:
        text = slide_text(slide)
        if "ACEITE" in text or "ACEITES" in text:
            target_slide = slide
            break
    oil_path = tmp_dir / "kpi_aceites.jpg"
    if target_slide is not None:
        pictures = [shape for shape in target_slide.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
        size = picture_pixel_size(max(pictures, key=lambda shape: shape.width * shape.height)) if pictures else (1600, 1200)
        create_oil_report_image(repo, oil_path, size, start, end, month_name, year)
        if pictures:
            replace_single_picture(target_slide, oil_path)
        else:
            add_full_slide_picture(target_slide, prs, oil_path)
        return

    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    new_slide = prs.slides.add_slide(blank_layout)
    marker = new_slide.shapes.add_textbox(0, 0, 1, 1)
    marker.text = "KPI ACEITES"
    create_oil_report_image(repo, oil_path, (1600, 1200), start, end, month_name, year)
    add_full_slide_picture(new_slide, prs, oil_path)


def export_monthly_report_pptx(repo: Repository, template_path: Path, output_path: Path, year: int, month: int) -> None:
    start, end = month_bounds_for(year, month)
    month_name = MONTH_NAMES[month - 1]
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(template_path))
    update_monthly_presentation_text(prs, month_name, year)
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        if len(prs.slides) >= 3:
            replace_slide_report_pictures(prs.slides[2], tmp_dir, repo, "Equipos de Barrenacion", start, end)
        if len(prs.slides) >= 4:
            replace_slide_report_pictures(prs.slides[3], tmp_dir, repo, "Equipos de Rezagado", start, end)
        if len(prs.slides) >= 5:
            pictures = [shape for shape in prs.slides[4].shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
            size = picture_pixel_size(max(pictures, key=lambda shape: shape.width * shape.height)) if pictures else (900, 620)
            tire_path = tmp_dir / "vida_util_llantas.jpg"
            create_tire_life_image(repo, tire_path, size, month_name, year)
            replace_single_picture(prs.slides[4], tire_path)
        if len(prs.slides) >= 6:
            pictures = [shape for shape in prs.slides[5].shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
            size = picture_pixel_size(max(pictures, key=lambda shape: shape.width * shape.height)) if pictures else (420, 900)
            diesel_path = tmp_dir / "diesel_acumulado.jpg"
            create_diesel_consumption_image(repo, diesel_path, size, start, end, month_name, year)
            replace_single_picture(prs.slides[5], diesel_path)
        replace_or_add_oil_report_slide(repo, prs, tmp_dir, start, end, month_name, year)
        prs.save(str(output_path))


def import_cli(path: Path) -> None:
    repo = Repository(db_path())
    result = repo.import_excel(path)
    print(f"Importacion terminada: {result}")
    repo.close()


def main() -> None:
    set_windows_app_user_model_id()
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument("--import-excel", type=Path)
    parser.add_argument("--export-excel", type=Path)
    parser.add_argument("--export-pdf", type=Path)
    args = parser.parse_args()

    repo = Repository(db_path())
    if args.import_excel:
        result = repo.import_excel(args.import_excel)
        print(f"Importacion terminada: {result}")
        repo.close()
        return
    start, end = month_bounds()
    if args.export_excel:
        export_excel(repo, args.export_excel, start, end)
        print(args.export_excel)
        repo.close()
        return
    if args.export_pdf:
        export_pdf(repo, args.export_pdf, start, end)
        print(args.export_pdf)
        repo.close()
        return
    app = App(repo)
    app.mainloop()
    repo.close()


if __name__ == "__main__":
    main()
