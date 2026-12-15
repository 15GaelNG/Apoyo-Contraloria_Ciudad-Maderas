"""Origen Neodata de los estados de cuenta (`dl neo statements`): filas.jsonl -> `PagoEC` por lote.

Es uno de los ORIGENES de `fuentes.estados_cuenta` (el otro es el GPH). Lee
<descargas>/neo/estados_cuenta/<día>/filas.jsonl: un renglón por documento de la tabla de amortización de cada
contrato. Solo los que tienen folio, fecha de aplicación y algo aplicado son pagos; los demás (la mayoría) son
mensualidades por pagar.

Equivalencias comprobadas contra el GPH (24-nov, CAMH-151 / CLMH-102 / SACH-070, 0 diferencias):
    capital = MontoBase      total = TotalAplicado      plan = Concepto sin el número de mensualidad
Excepción (10-dic, FLAH-057): el renglón «ABONO CAPITAL» trae MontoBase en 0 y el monto en MontoAbonoCapital, así que
capital = MontoBase + MontoAbonoCapital (en las mensualidades MontoAbonoCapital viene en 0).

Plan UPG por pagar (10-dic, LAVH-025 / DURH-135): Neodata trae el calendario COMPLETO. En una reestructura las
mensualidades del plan nuevo se llaman «…REFINANCIAMIENTO UPG n» desde el día uno, aunque aún no haya pagos; en las
reubicaciones (198 de 198 revisadas) ningún renglón dice UPG. Si el lote tiene renglones UPG por pagar y ninguno
pagado, se agrega UN renglón testigo (sin folio, capital 0) con ese plan: así las reglas saben que el plan nuevo es
el UPG y no cuentan como nuevas las mensualidades del plan viejo.

Datos personales: el renglón trae cliente_* (nombre, dirección, teléfono…). Aquí se lee una LISTA BLANCA de campos
y nada de eso pasa al motor.
"""

from __future__ import annotations

from pathlib import Path

from .base import Origen, jsonl, num
from .estados_cuenta_comun import PagoEC, pago, plan_de

SISTEMA, CARPETA, TERMINADA = "neo", "estados_cuenta", "estados_cuenta.xlsx"
ARCHIVO = "filas.jsonl"
CAMPOS = ("LOTE", "FolioDeposito", "FechaAplicacion", "Concepto", "MontoBase", "MontoAbonoCapital", "TotalAplicado")


def pago_de_fila(fila: dict) -> PagoEC | None:
    """El pago de un renglón, o None si el renglón no es un pago aplicado (mensualidad por pagar)."""
    f = {k: fila.get(k) for k in CAMPOS}
    folio, fecha, total = str(f["FolioDeposito"] or "").strip(), str(f["FechaAplicacion"] or "").strip(), num(f["TotalAplicado"])
    if not folio or not fecha or total <= 0:
        return None
    return pago(fecha, folio, f["Concepto"], num(f["MontoBase"]) + num(f["MontoAbonoCapital"]), total)


def leer(carpeta: Path) -> dict[str, list[PagoEC]]:
    out: dict[str, list[PagoEC]] = {}
    upg_por_pagar: dict[str, str] = {}
    archivo = carpeta / ARCHIVO
    if not archivo.is_file():
        return out
    for fila in jsonl(archivo):
        lote = str(fila.get("LOTE") or "").strip().upper()
        if not lote:          # consultas directas por contrato (--id EMPRESA:ID) no traen lote
            continue
        out.setdefault(lote, [])            # el lote se descargó aunque aún no tenga pagos aplicados
        p = pago_de_fila(fila)
        if p is not None:
            out[lote].append(p)
        elif "UPG" in str(fila.get("Concepto") or "").upper():
            upg_por_pagar.setdefault(lote, plan_de(fila.get("Concepto")))
    for lote, plan in upg_por_pagar.items():
        if not any("UPG" in p["plan"].upper() for p in out[lote]):
            out[lote].append(testigo_upg(plan))
    return out


def testigo_upg(plan: str) -> PagoEC:
    """Renglón testigo: el plan nuevo (UPG) existe en el calendario pero aún no tiene pagos."""
    return PagoEC(fecha="", folio="", plan=plan, capital=0.0, total=0.0)


ORIGEN = Origen(SISTEMA, CARPETA, TERMINADA, leer)
