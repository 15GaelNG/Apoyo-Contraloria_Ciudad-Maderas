"""Aplica la cadena de reglas a cada expediente.

La primera regla que bloquea decide la etiqueta. Si ninguna bloquea y hay saldo, el lote
queda REVISADO SIN DISPERSAR (listo para dispersar lo que muestra la ventana).
"""

from __future__ import annotations

import unicodedata

from .modelo import MANUALES, Etiqueta, Expediente, Hallazgo, Resultado
from .reglas import REGLAS
from .reglas.base import Contexto, pesos

# Reglas que cierran la evaluación: las siguientes ya no aplican (no hay datos del CRM para ellas).
FINALES = {"fuera_del_panel"}


def evaluar(e: Expediente, ctx: Contexto) -> Resultado:
    """Aplica la cadena. Si Bere tenía una decisión manual (NO DISPERSAR, CASAS…), se respeta en la
    etiqueta y lo que calculó el motor queda en `calculo` (y en las notas)."""
    r = _calcular(e, ctx)
    if norm_etiqueta(e.bere.get("AB")) == Etiqueta.OK and e.panel:
        r = _revisar_ok(e, r, ctx)
    et = decision_de_bere(e)
    if et is not None:
        h = Hallazgo("manual", et, f"DECISIÓN MANUAL DE BERE ({et}): se respeta; el motor calculó {r.etiqueta}")
        return Resultado(e, et, [h] + r.hallazgos, calculo=r)
    return r


def decision_de_bere(e: Expediente) -> Etiqueta | None:
    """La etiqueta de COMENTARIO (AB) que es decisión de Bere y no del motor.

    - Si la pestaña que se lee la escribió el motor (`e.escrito`, libro real desde el 25-nov): es de Bere lo que ella
      CAMBIÓ respecto a lo que escribió el motor, cualquier etiqueta, y lo que ya estaba fijado y no ha cambiado. Lo
      que el motor escribió y ella dejó igual NO es decisión suya: se vuelve a calcular cada día.
    - Si no (pestaña hecha a mano): solo las etiquetas manuales (NO DISPERSAR, CASAS…), como antes.
    """
    ab = norm_etiqueta(e.bere.get("AB"))
    if not ab:                  # vacía o REVISAR: nadie ha decidido
        return None
    try:
        et = Etiqueta(ab)
    except ValueError:
        return None
    if et == Etiqueta.OK:       # «ya lo dispersé HOY»: vale un día (3-dic). Mañana, si el lote sigue en el panel
        return None             # (dispersión parcial), el motor vuelve a decidir; ver `_revisar_ok`.
    if e.escrito is None:
        return et if et in MANUALES else None
    escrito = norm_etiqueta(e.escrito.get("etiqueta"))
    return et if ab != escrito or e.escrito.get("fijado") else None


def _revisar_ok(e: Expediente, r: Resultado, ctx: Contexto) -> Resultado:
    """Bere puso OK ayer y el lote SIGUE en el panel (3-dic). Si lo abonado en el CRM subió, fue una dispersión parcial:
    queda lo que el motor calculó hoy (CPPYUC-IRIH-002: se abonaron $1,973.40, hoy SIN SALDO). Si NO subió, el CRM no
    registra la dispersión (CPPYUC-NINH-047: abonado igual del 1 al 3-dic, pendiente $1,588.69): REVISAR."""
    from .fuentes.base import num
    if e.hoja_de_hoy:
        return r                # segunda corrida del día: el OK lo puso HOY y el CRM suele reflejarlo hasta el día
                                # siguiente (10-dic: 10 lotes de Bere salían REVISAR de más)
    if e.bere.get("U") in (None, "") or e.panel.get("tblComisionAbonada") is None:
        return r                # sin el dato de ayer o de hoy no se puede comparar
    if e.escrito is None or norm_etiqueta(e.escrito.get("etiqueta")) == Etiqueta.OK:
        return r                # el OK viene arrastrado de días anteriores (foto «FIJADO BERE: OK»): lo abonado de
                                # ayer ya incluía esa dispersión, compararlo daría un falso «no se registró» (IRIH-002)
    antes, hoy = num(e.bere.get("U")), num(e.panel.get("tblComisionAbonada"))
    if hoy - antes > ctx.config.tolerancia_pesos:
        return r
    h = Hallazgo("ok_sin_registro", Etiqueta.REVISAR,
                 revisar=f"AYER SE PUSO OK PERO EL CRM NO REGISTRA LA DISPERSION: LO ABONADO SIGUE EN {pesos(hoy)} "
                         f"(PENDIENTE {pesos(num(e.panel.get('tblComisionPendiente')) or 0)}). REVISAR SI SE APLICO")
    return Resultado(e, Etiqueta.REVISAR, [h] + r.hallazgos)


def norm_etiqueta(t) -> str:
    """Etiqueta de COMENTARIO comparable: mayúsculas sin acentos, nombres viejos con su nombre del catálogo
    («VENTAS» → «CONFIRMAR CON VENTAS») y REVISAR = vacía (el motor la escribe cuando nadie ha decidido)."""
    from .salidas.catalogo import canonica
    ab = canonica(unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().strip().upper())
    return "" if ab == Etiqueta.REVISAR else ab


def _calcular(e: Expediente, ctx: Contexto) -> Resultado:
    hallazgos: list[Hallazgo] = []
    for regla in REGLAS:
        h = regla(e, ctx)
        hallazgos += h if isinstance(h, list) else ([h] if h else [])
        if any(x.regla in FINALES for x in hallazgos):
            break   # sin datos del CRM para las demás reglas
    etiqueta = next((h.etiqueta for h in hallazgos if h.etiqueta), None)
    if etiqueta is None:
        if e.por_dispersar > ctx.config.tolerancia_pesos:
            etiqueta = Etiqueta.REVISADO_SIN_DISPERSAR
            origen = "Neodata − total pagado" if e.tipo_dispersion == "VENTAS" else "disponible de la ventana CRM"
            hallazgos.insert(0, Hallazgo("ok", motivo=f"TODO OK PARA DISPERSAR {pesos(e.por_dispersar)} ({origen})"))
        else:
            etiqueta = Etiqueta.REVISAR
    return Resultado(e, etiqueta, hallazgos)


def evaluar_todos(expedientes: list[Expediente], ctx: Contexto) -> list[Resultado]:
    return [evaluar(e, ctx) for e in expedientes]
