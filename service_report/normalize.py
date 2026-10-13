"""Carga de reglas de negocio y funciones de normalizacion (alias, equivalencias)."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Optional

DEFAULT_RULES_PATH = Path(__file__).resolve().parent.parent / "config" / "rules.json"


class Rules:
    def __init__(self, data: dict):
        self.raw = data

    # -- acceso general -------------------------------------------------
    def get(self, *keys, default=None):
        node = self.raw
        for key in keys:
            if not isinstance(node, dict) or key not in node:
                return default
            node = node[key]
        return node

    # -- TYPE -----------------------------------------------------------
    def type_for_occurrence(self, occurrence: Optional[str]) -> str:
        """TAG... y PRODUCT DELIVERY => FMS; todo lo demas => MAINTENANCE."""
        rules = self.get("tipo", "reglas", default=[]) or []
        default = self.get("tipo", "por_defecto", default="MAINTENANCE")
        occ = (occurrence or "").strip().upper()
        for rule in rules:
            kind = rule.get("tipo_regla")
            value = str(rule.get("valor", "")).upper()
            if kind == "prefijo" and occ.startswith(value):
                return rule.get("resultado", default)
            if kind == "exacto" and occ == value:
                return rule.get("resultado", default)
        return default

    # -- equivalencias --------------------------------------------------
    def map_location(self, location: Optional[str]) -> Optional[str]:
        if location is None:
            return None
        table = self.get("equivalencias_ubicacion", default={}) or {}
        for key, value in table.items():
            if key.startswith("_"):
                continue
            if _norm_key(key) == _norm_key(location):
                return value
        return location

    def map_department(self, department: Optional[str]) -> Optional[str]:
        if department is None:
            return None
        table = self.get("equivalencias_departamento", default={}) or {}
        for key, value in table.items():
            if key.startswith("_"):
                continue
            if _norm_key(key) == _norm_key(department):
                return value
        return department

    def map_service_type(self, occurrence: Optional[str]) -> Optional[str]:
        if occurrence is None:
            return None
        table = self.get("unificacion_service_type", default={}) or {}
        for key, value in table.items():
            if key.startswith("_"):
                continue
            if _norm_key(key) == _norm_key(occurrence):
                return value
        return occurrence

    def map_technician(self, name: Optional[str]) -> Optional[str]:
        if name is None:
            return None
        table = self.get("alias_tecnicos", default={}) or {}
        key = _norm_key(name)
        for alias, canonical in table.items():
            if alias.startswith("_"):
                continue
            if _norm_key(alias) == key:
                return canonical
        return name.strip()


def _norm_key(text: str) -> str:
    """Clave de comparacion: minusculas y espacios colapsados."""
    return re.sub(r"\s+", " ", str(text).strip()).lower()


def load_rules(path=None) -> Rules:
    path = Path(path) if path else DEFAULT_RULES_PATH
    if not path.exists():
        raise FileNotFoundError(f"No se encontro el archivo de reglas: {path}")
    with open(path, encoding="utf-8") as handle:
        return Rules(json.load(handle))
