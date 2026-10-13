"""Utilidades de parseo de fechas, horas y valores del libro de Excel."""

from __future__ import annotations

import datetime
import re
from typing import Optional

# dd/mm/aaaa  [ HH:MM[:SS] ]
_DT_RE = re.compile(
    r"^\s*(\d{1,2})/(\d{1,2})/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?\s*$"
)
# HH:MM[:SS]
_TIME_RE = re.compile(r"^\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*$")


def parse_date_text(value) -> Optional[datetime.date]:
    """Convierte fechas de texto dd/mm/aaaa (con hora opcional) o datetime a date."""
    if value is None:
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    if isinstance(value, str):
        m = _DT_RE.match(value)
        if m:
            day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
            try:
                return datetime.date(year, month, day)
            except ValueError:
                return None
    return None


def parse_time_text(value) -> Optional[datetime.time]:
    """Convierte horas de texto HH:MM (24h) o valores nativos a time."""
    if value is None:
        return None
    if isinstance(value, datetime.time):
        return value
    if isinstance(value, datetime.datetime):
        return value.time()
    if isinstance(value, str):
        m = _TIME_RE.match(value)
        if m:
            hour, minute = int(m.group(1)), int(m.group(2))
            if 0 <= hour <= 23 and 0 <= minute <= 59:
                return datetime.time(hour, minute)
    return None


def minutes_of(value) -> Optional[int]:
    """Minutos desde medianoche de una hora (texto o nativa), para ordenar/comparar."""
    t = parse_time_text(value)
    if t is None:
        return None
    return t.hour * 60 + t.minute


def time_to_fraction(value: datetime.time) -> float:
    """Convierte time a fraccion de dia (lo que espera Excel para celdas de hora)."""
    return (value.hour * 3600 + value.minute * 60 + value.second) / 86400.0


# Base de fechas de Excel (1899-12-30); valida para fechas posteriores a 1900-03-01.
EXCEL_EPOCH = datetime.date(1899, 12, 30)


def date_to_serial(value: datetime.date) -> float:
    """Convierte date al numero de serie que Excel usa internamente."""
    if isinstance(value, datetime.datetime):
        base = value.date()
        fraction = time_to_fraction(value.time())
        return float((base - EXCEL_EPOCH).days) + fraction
    return float((value - EXCEL_EPOCH).days)


def clean_text(value) -> Optional[str]:
    """Normaliza texto: quita espacios sobrantes (incluye NBSP) y convierte vacios a None."""
    if value is None:
        return None
    if isinstance(value, str):
        text = value.replace("\xa0", " ").strip()
        return text if text else None
    return value


def clean_text_multiline(value) -> Optional[str]:
    """Como clean_text pero conservando los saltos de linea internos (estilo LF)."""
    if value is None:
        return None
    if isinstance(value, str):
        text = value.replace("\xa0", " ").replace("\r\n", "\n").replace("\r", "\n")
        text = "\n".join(line.rstrip() for line in text.split("\n"))
        text = text.strip()
        return text if text else None
    return value


def as_int(value) -> Optional[int]:
    if value is None:
        return None
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return None


def normalize_number_or_text(value):
    """Devuelve numeros como int/float y texto limpio; vacios como None."""
    value = clean_text(value)
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def to_cell_value(value):
    """Convierte un valor para escribirlo en Excel (conserva tipos basicos)."""
    if value is None:
        return None
    if isinstance(value, (int, float, str)):
        return value
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        return value
    return str(value)
