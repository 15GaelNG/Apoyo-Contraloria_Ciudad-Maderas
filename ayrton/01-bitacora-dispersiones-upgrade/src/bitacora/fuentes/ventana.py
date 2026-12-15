"""Ventana del lote en el panel de Dispersión (`dl crm dispersion-detail`).

Deja tres tablas: saldos (una fila por lote), depósitos (una por folio) y usuarios
(una por comisionista). De la respuesta cruda de cada lote (`respuestas/<LOTE>_<idLote>.json`)
salen además las dos partes del panel CRM › Comisiones › Totales lote:
- `bolsasDispersion.pagadoOrigen`: "ABONADO PASADO" (lo que pagaron los ejecutivos senior en la 1ª venta)
- `fila_lista.abonadoAnterior`: "TOTAL PAGADO" (lo dispersado en este lote)
"""

import json
import re
from pathlib import Path

from .base import num, tabla_xlsx

SISTEMA, CARPETA, TERMINADA = "crm", "dispersion_detalle", "ventana_saldos.xlsx"


def _totales(carpeta: Path) -> dict[str, dict]:
    out: dict[str, dict] = {}
    for f in sorted((carpeta / "respuestas").glob("*.json")):
        try:
            j = json.loads(f.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        bolsas, fila = j.get("bolsasDispersion") or {}, j.get("fila_lista") or {}
        if "pagadoOrigen" in bolsas or "abonadoAnterior" in fila:
            # nombreLoteReub = "LOTE</b> <i>(ORIGEN)</i>": de qué lote(s) viene (reubicación) o el mismo (reestructura)
            origen = re.findall(r"[A-ZÑ]{6}-[A-ZÑ]{2,5}-\d{2,3}", re.sub(r"^.*?\(", "", str(fila.get("nombreLoteReub") or ""), count=1))
            out[j.get("LOTE") or f.stem.rsplit("_", 1)[0]] = {
                "pagado_primera_venta": num(bolsas.get("pagadoOrigen")), "pagado_lote": num(fila.get("abonadoAnterior")),
                "origen": ",".join(origen), "plan_pct": num(bolsas.get("planPorcentajeTotal")),
                "pagos_casas": num(fila.get("pagosCasas")), "registro_casas": bool(fila.get("registroComisionCasas")),
                "esquema_casas": str(fila.get("esquemaCreditoCasas") or "")}
    return out


def lotes_en(carpeta: Path) -> set[str]:
    """Lotes con ventanita en ese día (por los nombres de respuestas/<LOTE>_<idLote>.json; es rápido)."""
    return {f.stem.rsplit("_", 1)[0] for f in (carpeta / "respuestas").glob("*.json")}


def leer(carpeta: Path) -> dict[str, dict]:
    """lote -> {"saldos": dict, "depositos": [dict], "usuarios": [dict], "totales": dict | None}"""
    out: dict[str, dict] = {}

    def lote(nombre):
        return out.setdefault(nombre, {"depositos": [], "usuarios": [], "totales": None})

    for r in tabla_xlsx(carpeta / "ventana_saldos.xlsx"):
        lote(r["LOTE"])["saldos"] = r
    for r in tabla_xlsx(carpeta / "depositos.xlsx"):
        lote(r["LOTE"])["depositos"].append(r)
    for r in tabla_xlsx(carpeta / "ventana_usuarios.xlsx"):
        lote(r["LOTE"])["usuarios"].append(r)
    for nombre, t in _totales(carpeta).items():
        if nombre in out:
            out[nombre]["totales"] = t
    return out
