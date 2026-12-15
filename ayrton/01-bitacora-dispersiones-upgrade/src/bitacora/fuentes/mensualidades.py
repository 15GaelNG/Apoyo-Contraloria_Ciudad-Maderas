"""Botón "Verificar montos" (`dl crm restructure-payments`): mensualidades según Neodata.

Ojo: MenPagadas cuenta todo el contrato (también el plan viejo); no sirve para la retención.
"""

from pathlib import Path

from .base import jsonl

SISTEMA, CARPETA, TERMINADA = "crm", "reestructura_mensualidades", "manifiesto.json"  # se escribe al final; filas.jsonl aparece desde el inicio


def leer(carpeta: Path) -> dict[str, dict]:
    return {o["LOTE"]: o for o in jsonl(carpeta / "filas.jsonl")}
