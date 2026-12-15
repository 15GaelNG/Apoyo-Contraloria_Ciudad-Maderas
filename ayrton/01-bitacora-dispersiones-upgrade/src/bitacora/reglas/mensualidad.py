"""4. Retención: "pagar comisión hasta la 2ª/3ª mensualidad".

Solo cuentan los pagos del plan nuevo (REFINANCIAMIENTO UPG), medidos por CAPITAL (los moratorios
no cuentan). La mensualidad n-ésima tiene que estar COMPLETA: no basta con haber hecho n pagos
(Bere, 20-nov, FORH-109: mensualidad $2,454.37 y la 3ª solo trae $1,619.29 a capital).
La mensualidad = el monto de capital que más se repite.

Reubicaciones (10-dic, EVEH-033, CAMH-053 y 8 más): el lote NUEVO tiene su propio contrato; su plan se llama «PLAN DE
CREDITO 1» (no lleva «UPG», eso solo pasa en las reestructuras, que refinancian el MISMO lote). Ahí el plan nuevo son
todos los pagos del lote nuevo menos el ENGANCHE (el traspaso del lote viejo) y los ABONOS A CAPITAL (no son
mensualidades). Antes salían 2ª/3ª MENSUALIDAD lotes que ya llevaban de 4 a 8 mensualidades.

Cuál de las dos reglas (10-dic): manda el ESTADO DE CUENTA, no la clasificación del lote. Si algún renglón dice UPG
(pagado o, en Neodata, por pagar: `estados_cuenta_neo.testigo_upg`) es reestructura y solo cuenta lo UPG; LAVH-025
lleva 34 mensualidades del plan VIEJO y 0 del UPG: contarlas sería pagar antes de tiempo. Si es de Neodata y nada
dice UPG, es reubicación. Del GPH sin UPG (no trae lo por pagar) se usa la clasificación del lote.

La leyenda es la mayor de tres fuentes: historial del CRM, comentarios de Bere y el Control UPGRADE (columnas APLICA
2DA / 3ERA MENS). Si el Control no coincide con las otras dos, se avisa.
"""

from collections import Counter

from ..modelo import Etiqueta, Hallazgo
from .base import pesos


def es_del_plan_nuevo(p, reubicacion: bool = False) -> bool:
    """¿Cuenta como mensualidad del plan nuevo? Reestructura: solo los «UPG». Reubicación: lo del lote nuevo menos el
    enganche (traspaso) y los abonos a capital."""
    if p.plan_nuevo:
        return True
    plan = p.plan.upper()
    return reubicacion and "ENGANCHE" not in plan and "ABONO" not in plan


def mensualidades_plan_nuevo(pagos, tol: float = 1.0, reubicacion: bool = False) -> tuple[int, float, float]:
    """(mensualidades completas, capital total del plan nuevo, mensualidad)."""
    nuevos = [p for p in pagos if es_del_plan_nuevo(p, reubicacion) and p.capital > 0]
    if not nuevos:
        return 0, 0.0, 0.0
    total = sum(p.capital for p in nuevos)
    montos = Counter(round(p.capital) for p in nuevos)
    redondeada = max(montos, key=lambda m: (montos[m], m))
    mensualidad = max(p.capital for p in nuevos if round(p.capital) == redondeada)
    return (int((total + tol) / mensualidad) if mensualidad else 0), total, mensualidad


def es_reubicacion(e) -> bool:
    """¿Se cuentan las mensualidades como reubicación (todo el lote nuevo) o como reestructura (solo UPG)?"""
    if any(p.plan_nuevo for p in e.pagos):
        return False
    if e.pagos_origen == "neo" and e.pagos:
        return True
    return bool(e.reubicada_de)


def _fuente(n: int | None) -> str:
    return f"{n}ª mensualidad" if n else "sin leyenda"


def mensualidad(e, ctx):
    aviso = None
    if e.leyenda_control is not None and e.leyenda_control != e.leyenda_crm:
        aviso = Hallazgo("mensualidad", revisar=f"la leyenda no coincide: Control UPGRADE dice {_fuente(e.leyenda_control)}"
                                                f" y CRM/comentarios {_fuente(e.leyenda_crm)}; se toma la mayor")
    r = _mensualidad(e, ctx)
    return [h for h in (r, aviso) if h] or None


def _mensualidad(e, ctx):
    n = e.leyenda_mensualidad
    if not n:
        return None
    if not e.pagos:
        return Hallazgo("mensualidad", revisar=f"leyenda de pago hasta la {n}ª mensualidad y no hay estado de cuenta "
                                               f"para contarlas: verificar en Neodata si ya completó la {n}ª mensualidad "
                                               "del plan nuevo (REFINANCIAMIENTO UPG)")
    reub = es_reubicacion(e)
    llevadas, total, mens = mensualidades_plan_nuevo(e.pagos, ctx.config.tolerancia_pesos, reub)
    plan = "plan del lote nuevo" if reub else "plan nuevo (REFINANCIAMIENTO UPG)"
    etiqueta = Etiqueta.TERCERA_MENSUALIDAD if n == 3 else Etiqueta.SEGUNDA_MENSUALIDAD
    if not mens:
        planes = ", ".join(sorted({p.plan for p in e.pagos if p.plan})) or "ninguno"
        return Hallazgo("mensualidad", etiqueta,
                        f"leyenda: pago de comisión hasta la {n}ª mensualidad; ningún pago aplicado al {plan}. "
                        f"Planes en el estado de cuenta: {planes}")
    if llevadas < n:
        falta = n * mens - total
        return Hallazgo("mensualidad", etiqueta,
                        f"{n}ª mensualidad incompleta: lleva {llevadas} completas con el {plan} "
                        f"({pesos(total)} a capital de {pesos(n * mens)}; mensualidad {pesos(mens)}, faltan {pesos(falta)})")
    return Hallazgo("mensualidad", motivo=f"leyenda de {n}ª mensualidad cumplida ({llevadas} completas con el {plan})")
