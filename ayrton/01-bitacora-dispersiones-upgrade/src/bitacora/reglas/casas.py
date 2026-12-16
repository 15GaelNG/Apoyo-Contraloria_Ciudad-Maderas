"""0. Lote de Casas -> CASAS (la comisión la maneja el área de Casas; Upgrade no la dispersa).

Pista fuerte (23-nov): el CRM trae pagos de casas o comisión de Casas registrada. Apareció en 4 de los 13 lotes que
Bere marcó CASAS y en ningún otro de 442. Los otros 9 (fusiones con un lote de casa, reubicaciones de una casa) no
traen pista: ahí manda el chip que pone Bere (decisión manual, ver motor.evaluar). "Esquema de crédito de casas"
solo NO alcanza (salió en 5 lotes que no son de Casas): es solo alerta.
"""

from ..modelo import Etiqueta, Hallazgo
from .base import pesos


def casas(e, ctx):
    v = e.ventana
    if not v or not (v.pagos_casas > 1 or v.registro_casas):
        return None
    detalle = f"pagos de casas {pesos(v.pagos_casas)}" if v.pagos_casas > 1 else "comisión de Casas registrada"
    return Hallazgo("casas", Etiqueta.CASAS, f"LOTE DE CASAS: el CRM trae {detalle}; la comisión le toca al área de Casas")
