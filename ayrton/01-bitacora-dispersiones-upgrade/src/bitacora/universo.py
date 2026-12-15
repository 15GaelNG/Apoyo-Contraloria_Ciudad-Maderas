"""Qué lotes lleva la pestaña del día: los que HOY están en el panel de Dispersión (Reestructura).

Antes del 3-dic el motor solo trabajaba con los lotes de la pestaña anterior: los que entraban al panel nunca se
agregaban y los que salían se quedaban para siempre como YA DISPERSADO (del 1 al 3-dic: 40 lotes nuevos sin revisar y
76 que ya no estaban). Ahora se hace lo que hacía Bere a mano (pestañas del 5 al 26-nov):
- el lote que ya no aparece en el panel se QUITA (casi siempre era «OK»: ya se dispersó);
- el lote nuevo del panel se AGREGA al final, con ASIGNADO A = BERE, FECHA DE ASIGNACION y FECHA EN QUE APARECE EN
  PANEL = hoy (como ella: 125 el 11-nov, 48 el 20-nov, 40 el 26-nov). Las columnas A–AA salen del panel.

Seguridad: si el panel no se bajó, viene vacío o comparte menos de la mitad de los lotes de la pestaña (descarga
incompleta, filtro raro), no se agrega ni se quita nada y queda un aviso.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime

from .fuentes.base import formula_fecha
from .fuentes.bitacora_bere import Bitacora

ASIGNAR_NUEVOS = "BERE"
MINIMO_EN_COMUN = 0.5    # fracción de la pestaña que debe seguir en el panel para confiar en él


@dataclass
class Cambios:
    nuevos: list[str] = field(default_factory=list)     # id de lote
    quitados: list[str] = field(default_factory=list)
    aviso: str = ""


def ajustar(bit: Bitacora, panel: dict[str, dict], hoy: date | None = None,
            asignar_a: str = ASIGNAR_NUEVOS) -> Cambios:
    """Deja en `bit.filas` solo los lotes del panel y agrega los nuevos. Modifica `bit` y dice qué cambió."""
    c = Cambios()
    if not panel:
        c.aviso = "No hay panel de Dispersión: la hoja lleva los mismos lotes que la pestaña anterior"
        return c
    en_comun = sum(1 for k in bit.filas if k in panel)
    if bit.filas and en_comun < MINIMO_EN_COMUN * len(bit.filas):
        c.aviso = (f"El panel solo trae {en_comun} de los {len(bit.filas)} lotes de la pestaña: parece incompleto, "
                   "así que no se agregan ni se quitan lotes hoy")
        return c
    c.quitados = [k for k in bit.filas if k not in panel]
    for k in c.quitados:
        del bit.filas[k]
    hoy_f = datetime.combine(hoy or date.today(), datetime.min.time())
    ultima = max((f["_fila"] for f in bit.filas.values()), default=0)
    nuevos = sorted((k for k in panel if k not in bit.filas),
                    key=lambda k: str(panel[k].get("nombreLote") or ""))
    for n, k in enumerate(nuevos, start=1):
        # C: el nombre del lote (el expediente lo busca así en el resto de las fuentes); el esqueleto lo completa
        # después con el origen, «DESTINO (ORIGEN)», como Bere.
        bit.filas[k] = {"C": str(panel[k].get("nombreLote") or "").strip(), "E": k, "AD": asignar_a, "AE": formula_fecha(hoy_f), "AS": formula_fecha(hoy_f),
                        "_fila": ultima + n, "_nuevo": True}
    c.nuevos = nuevos
    return c


def texto(c: Cambios) -> str:
    if c.aviso:
        return c.aviso
    return (f"{len(c.nuevos)} lotes nuevos en el panel (se agregan al final, asignados a {ASIGNAR_NUEVOS}) · "
            f"{len(c.quitados)} ya no están en el panel (se quitan)")
