"""Load the sourced input files. Nothing here is typed in by hand."""
from __future__ import annotations

import json
from functools import lru_cache
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"

HIST_YEARS = ["FY2022", "FY2023", "FY2024", "FY2025", "FY2026"]
H1 = "H1FY2027"


@lru_cache(maxsize=None)
def financials() -> dict:
    return json.loads((DATA / "financials.json").read_text(encoding="utf-8"))


@lru_cache(maxsize=None)
def market() -> dict:
    return json.loads((DATA / "market.json").read_text(encoding="utf-8"))


@lru_cache(maxsize=None)
def supplementary() -> dict:
    return json.loads((DATA / "supplementary.json").read_text(encoding="utf-8"))


def year(fy: str) -> dict:
    return financials()["years"][fy]


def item(fy: str, statement: str, field: str) -> float:
    return year(fy)[statement][field]


def segment(fy: str, seg: str, field: str) -> float:
    return year(fy)["segments"][seg][field]


def source_of(fy: str, statement: str, field: str) -> str:
    return financials()["field_sources"].get(f"{fy}.{statement}.{field}", "")


def peers() -> list[dict]:
    """The four listed peers (Safaricom's own reference row is left out)."""
    return [p for p in market()["peers"] if not p["name"].startswith("Safaricom")]
