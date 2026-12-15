"""0. El lote no está en el panel de Dispersión del CRM de hoy -> REVISAR (FINAL: no hay datos del CRM para lo demás).

Hasta el 3-dic esta regla ponía YA DISPERSADO. Desde ese día la hoja lleva solo los lotes del panel (`universo`): el que
salió se quita antes de evaluar, así que esta regla solo se activa si el panel vino incompleto (el seguro de
`universo.ajustar` no quitó nada) o en la segunda corrida del día de un lote que salió entre corridas. En esos casos el
motor no puede saber si se dispersó: lo deja para que Bere lo vea.
"""

from ..modelo import Etiqueta, Hallazgo

REGLA = "fuera_del_panel"


def fuera_del_panel(e, ctx):
    if e.panel:
        return None
    return Hallazgo(REGLA, Etiqueta.REVISAR,
                    revisar="NO APARECE EN EL PANEL DE DISPERSION DE HOY: SI YA SE DISPERSO, PONER OK; SI NO, "
                            "REVISAR EN EL CRM (PUEDE QUE EL PANEL NO SE HAYA BAJADO COMPLETO)")
