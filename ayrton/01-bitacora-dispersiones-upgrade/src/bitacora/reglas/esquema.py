"""3. Reubicación: costo de operación vs excedente.

Dos criterios, y solo se acusa un error del CRM cuando COINCIDEN en contra de lo que tiene el CRM:
- Superficie (regla del 5%, corrida de Bere 18-nov 1:31): destino > origen × 1.05 → excedente.
- Precio: en un costo de operación el costo total destino es el mismo que el del lote origen; en un excedente
  es mayor y la ventanita cobra «% L.O. + % E.» (Bere 18-nov 1:42; AREH-014: superficie ×1.050 pero costo
  $557,140.31 contra origen $520,852.31, excedente $36,288 → Bere lo validó como excedente CORRECTO).
Si los criterios se contradicen (la superficie no pasa del 5% pero el lote nuevo cuesta más, o al revés), el CRM
lo clasifica de las dos formas en la bitácora (24-nov: 7 y 4 casos), así que el motor no lo acusa ni pide revisarlo
(pregunta pendiente para Bere: ¿manda el precio o la superficie?).
"""

from ..modelo import Etiqueta, Hallazgo
from .base import pesos


def esquema(e, ctx):  # noqa: C901
    if not (e.panel and e.superficie_destino and e.superficie_origen) or e.es_fusion:
        return None
    if any(x in e.tipo_proceso.lower() for x in ("reestructura", "fusi")):
        return None
    razon = e.superficie_destino / e.superficie_origen
    por_sup = "COSTO DE OPERACIÓN" if razon <= ctx.config.factor_superficie + 1e-9 else "EXCEDENTE"
    tiene = "EXCEDENTE" if "EXCEDENTE" in str(e.panel.get("plan_descripcion", "")).upper() else "COSTO DE OPERACIÓN"
    total = float(e.panel.get("totalNeto2") or 0)
    origen = e.precio_origen or 0.0
    por_precio = ("EXCEDENTE" if total > origen + 1 else "COSTO DE OPERACIÓN") if origen else por_sup
    datos = (f"superficie destino {e.superficie_destino:.2f} vs origen {e.superficie_origen:.2f}, x{razon:.3f}"
             + (f"; costo destino {pesos(total)} vs origen {pesos(origen)}" if origen else ""))
    # Segundo proceso / destino reubicado (Bere, 25-nov; ACEH-063): el 5% gratis se da UNA sola vez. Si ya se dio en el
    # primer proceso, la corrida va x1.00 y cualquier metro de más es excedente. Entre x1.00 y x1.05 depende del primer
    # proceso (si fue adendum o misma superficie, sí lleva el 5%): se confirma el excedente o se pide revisar, sin acusar.
    if (e.control or {}).get("tipo_origen") in ("2do", "destino_reubicado") and 1.0 + 1e-9 < razon <= ctx.config.factor_superficie + 1e-9:
        # 10-dic: el primer proceso se busca en los Control (el lote de origen como destino). Adendum / reestructura /
        # reubicación sin aumento → no tuvo el 5% → este SÍ lo lleva: costo de operación (los 14 CMNQRO del 10-dic).
        pp = e.primer_proceso
        if pp and all(p["beneficio"] is False for p in pp):
            cual = pp[-1]["detalle"]
            if tiene != "EXCEDENTE":
                return Hallazgo("esquema", motivo=f"SEGUNDO PROCESO: COSTO DE OPERACIÓN CORRECTO, EL PRIMER PROCESO NO TUVO "
                                                  f"BENEFICIO DE SUPERFICIE ({cual})")
            return Hallazgo("esquema", revisar=f"segundo proceso ({datos}): el primer proceso no tuvo beneficio de superficie "
                                               f"({cual}), así que este lleva el 5% y debería ser COSTO DE OPERACIÓN; el CRM "
                                               "lo tiene como EXCEDENTE")
        if pp and any(p["beneficio"] for p in pp) and tiene != "EXCEDENTE":
            cual = next(p["detalle"] for p in pp if p["beneficio"])
            return Hallazgo("esquema", revisar=f"segundo proceso ({datos}): el primer proceso YA tuvo el 5% ({cual}); debe ser "
                                               "EXCEDENTE y el CRM lo tiene como COSTO DE OPERACIÓN")
        if tiene == "EXCEDENTE":
            return Hallazgo("esquema", motivo=f"SEGUNDO PROCESO: EXCEDENTE CORRECTO, EL 5% DE SUPERFICIE YA SE DIO EN EL "
                                              f"PRIMER PROCESO ({datos})")
        return Hallazgo("esquema", revisar=f"segundo proceso ({datos}): si el primer proceso ya tuvo el 5% de beneficio, "
                                           f"debe ser EXCEDENTE y el CRM lo tiene como {tiene}; confirmar en Control › Lotes 2da reub")
    if por_sup == por_precio != tiene:
        return Hallazgo("esquema", Etiqueta.MODIFICACION_CONTRALORIA,
                        f"ESQUEMA CORRECTO: {por_sup} ({datos}); en CRM está {tiene}")
    # Si superficie y precio se contradicen, el CRM ha ido de los dos lados: no se acusa ni se pide revisar
    # (pregunta pendiente para Bere: ¿manda el precio o la superficie?).
    return None
