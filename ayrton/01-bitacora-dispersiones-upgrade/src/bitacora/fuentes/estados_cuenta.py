"""Fuente lógica «estados de cuenta»: los pagos aplicados de cada lote, de Neodata o del GPH.

Tiene dos ORIGENES con el mismo esquema (`estados_cuenta_comun.PagoEC`). `fuentes.base.leer_varias` toma, de cada
lote, la descarga más reciente de cualquiera de los dos; en empate de día gana el sistema que diga la config
(`[pc] estados_cuenta = "neodata" | "gph"`). Así, cambiar de sistema no obliga a volver a bajar lo que ya está al
día, y si un sistema no encuentra un lote se usa lo que haya del otro.

Agregar otro sistema = un módulo `estados_cuenta_<sistema>.py` con su `ORIGEN` y una línea en ORIGENES.
"""

from __future__ import annotations

from . import estados_cuenta_gph, estados_cuenta_neo
from .estados_cuenta_comun import PagoEC, pago, plan_de

ORIGENES = [estados_cuenta_neo.ORIGEN, estados_cuenta_gph.ORIGEN]

# Nombre de la config -> sistema del Downloader.
SISTEMA_DE_CONFIG = {"neodata": "neo", "gph": "gph"}

# Compatibilidad: quien importaba el lector del GPH desde aquí.
pagos_de_html = estados_cuenta_gph.pagos_de_html

__all__ = ["ORIGENES", "SISTEMA_DE_CONFIG", "PagoEC", "pago", "plan_de", "pagos_de_html"]
