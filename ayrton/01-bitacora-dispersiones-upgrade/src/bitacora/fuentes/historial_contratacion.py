"""Botón "VER MÁS INFORMACIÓN" del reporte (`dl crm restructure-history`).

Los comentarios de los pasos traen la leyenda "pagar comisión hasta la 2ª/3ª mensualidad".
Ojo: la numeración de los estatus cambia entre lotes; se compara por texto.
"""

from pathlib import Path

from .base import jsonl

SISTEMA, CARPETA, TERMINADA = "crm", "reestructura_historial", "manifiesto.json"  # se escribe al final; filas.jsonl aparece desde el inicio


def leer(carpeta: Path) -> dict[str, list[dict]]:
    out: dict[str, list[dict]] = {}
    for o in jsonl(carpeta / "filas.jsonl"):
        out.setdefault(o["LOTE"], []).append(o)
    return out
