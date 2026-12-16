"""Botón "HISTORIAL PROCESO" del reporte (`dl crm restructure-process-history`).

De aquí sale la fecha de jurídico: el movimiento más reciente "Elaboración de contrato y
rescisión" hecho por un usuario de Jurídico (validado contra la columna Z de Bere: 70/70).
"""

from pathlib import Path

from .base import jsonl

SISTEMA, CARPETA, TERMINADA = "crm", "reestructura_historial_proceso", "manifiesto.json"  # se escribe al final; filas.jsonl aparece desde el inicio


def leer(carpeta: Path) -> dict[str, list[dict]]:
    out: dict[str, list[dict]] = {}
    for o in jsonl(carpeta / "filas.jsonl"):
        out.setdefault(o["LOTE"], []).append(o)
    return out
