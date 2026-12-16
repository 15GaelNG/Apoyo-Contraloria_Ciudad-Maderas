"""Esquema común de los estados de cuenta, sin importar de qué sistema vengan (Neodata o GPH).

Cada origen (`estados_cuenta_neo`, `estados_cuenta_gph`) traduce su descarga a una lista de `PagoEC` por lote.
Las reglas solo ven este esquema (vía `expediente` → `modelo.Pago`), así que cambiar de sistema no las toca.
Comprobado el 24-nov con CAMH-151, CLMH-102 y SACH-070: los dos sistemas dan los mismos pagos al centavo.
"""

from __future__ import annotations

import re
from typing import TypedDict


class PagoEC(TypedDict):
    """Un pago aplicado del estado de cuenta."""
    fecha: str      # AAAA-MM-DD de aplicación
    folio: str      # folio de depósito
    plan: str       # plan del renglón, sin el número de mensualidad ("PLAN DE CREDITO REFINANCIAMIENTO UPG 1")
    capital: float  # lo aplicado a capital (las reglas de mensualidad cuentan esto)
    total: float    # lo aplicado en total (capital + intereses + moratorios)


_NUMERO_FINAL = re.compile(r"\s*-\s*\d+\s*$")


def plan_de(concepto: str) -> str:
    """'PLAN DE CREDITO REFINANCIAMIENTO UPG 1- 3' -> 'PLAN DE CREDITO REFINANCIAMIENTO UPG 1'."""
    return _NUMERO_FINAL.sub("", str(concepto or "")).strip()


def pago(fecha: str, folio: str, concepto: str, capital: float, total: float) -> PagoEC:
    return PagoEC(fecha=str(fecha)[:10], folio=str(folio).strip(), plan=plan_de(concepto),
                  capital=round(float(capital), 2), total=round(float(total), 2))
