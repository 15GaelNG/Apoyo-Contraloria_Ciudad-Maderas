"""CRM › Comisiones › Dispersión (`dl crm dispersion`). Solo los lotes de Reestructura."""

from pathlib import Path

from .base import jsonl

SISTEMA, CARPETA, TERMINADA = "crm", "dispersion", "manifiesto.json"  # se escribe al final; filas.jsonl aparece desde el inicio


def leer(carpeta: Path) -> dict[str, dict]:
    """id de lote -> renglón del panel."""
    return {str(o["idLote"]): o for o in jsonl(carpeta / "filas.jsonl") if o.get("tipo_venta") == "Reestructura"}
