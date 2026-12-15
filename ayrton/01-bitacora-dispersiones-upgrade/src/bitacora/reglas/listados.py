"""0. Listados del Control UPGRADE con la comisión DETENIDA hasta que Ventas comparta el esquema.

Bere, 25-nov (Ronda 5): los lotes de «Reubicacion sin beneficios» (origen fuera del catálogo, con autorización de DG)
y de «LOTES CPCQRO» («reubicación especial origen CPCQRO») no se dispersan con los esquemas de siempre: «se siguen
dejando así hasta que nos lo pasen». El lote puede aparecer como origen o como destino (cli._cargar cruza los dos).
"""

from ..modelo import Etiqueta, Hallazgo


def listados(e, ctx):
    if not e.listado:
        return None
    etiqueta = Etiqueta.LOTE_SIN_BENEFICIOS if "SIN BENEFICIOS" in e.listado else Etiqueta.NO_DISPERSAR
    return Hallazgo("listados", etiqueta,
                    f"LOTE EN EL LISTADO «{e.listado}» DEL CONTROL UPGRADE: NO SE DISPERSA HASTA QUE VENTAS COMPARTA "
                    f"EL ESQUEMA DE COMISIÓN")
