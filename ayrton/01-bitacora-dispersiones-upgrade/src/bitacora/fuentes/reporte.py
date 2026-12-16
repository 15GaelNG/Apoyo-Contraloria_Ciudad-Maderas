"""CRM › Reportes › Reporte de ventas (Reestructura) (`dl crm restructure-sales`)."""

from pathlib import Path

from .base import jsonl

SISTEMA, CARPETA, TERMINADA = "crm", "reestructura", "manifiesto.json"  # se escribe al final; filas.jsonl aparece desde el inicio


def leer(carpeta: Path) -> dict[str, list[dict]]:
    """id de lote -> renglones del reporte (un lote puede tener varios procesos)."""
    out: dict[str, list[dict]] = {}
    for o in jsonl(carpeta / "filas.jsonl"):
        out.setdefault(str(o["idLote"]), []).append(o)
    return out
