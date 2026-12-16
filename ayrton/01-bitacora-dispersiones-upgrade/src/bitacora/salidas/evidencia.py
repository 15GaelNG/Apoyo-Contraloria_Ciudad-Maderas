"""Presentador de las pestañas de evidencia (una fila por movimiento, solo lotes asignados).

Sirven para validar a mano los casos raros sin abrir el CRM ni el GPH.
"""

from __future__ import annotations

from ..fuentes import Datos
from ..modelo import Resultado


# id_rol del CRM -> puesto (visto en la ventana: 1 Rigel Silva, 2 subdirector / subdirector regional,
# 3 gerente, 7 asesor). Lo que no esté aquí se muestra como "Rol N".
PUESTOS = {"1": "Director", "2": "Subdirector", "3": "Gerente", "7": "Asesor"}


def tablas(resultados: list[Resultado], datos: Datos) -> dict[str, list[list]]:
    exps = [r.expediente for r in resultados]
    t: dict[str, list[list]] = {}

    t["VENTANA"] = [["LOTE", "DISPONIBLE", "ENGANCHE (TRASPASO)", "CTA ANTERIOR APLICADO", "CTA NUEVA APLICADO",
                     "ATORADO (ANT − ENG)", "MENSAJE CRM", "MENS. PAGADAS (NEODATA)", "MONTO PAGADO (NEODATA)",
                     "TIPO", "APORTADO NEODATA", "PAGADO 1ª VENTA (TOTALES LOTE)", "PAGADO ESTE LOTE (TOTALES LOTE)",
                     "NEODATA − TOTAL PAGADO"]]
    for e in exps:
        v, m = e.ventana, datos["mensualidades"].get(e.lote, {})
        if v:
            t["VENTANA"].append([e.lote, v.disponible, v.enganche, v.cuenta_anterior_aplicado, v.cuenta_nueva_aplicado,
                                 round(v.atorado, 2), v.mensaje, m.get("MenPagadas", ""), m.get("MontoTotalPagado", ""),
                                 e.tipo_dispersion, v.aportado,
                                 *((v.pagado_primera_venta, v.pagado_lote, v.disponible_real) if v.con_totales else ("", "", ""))])

    t["DEPOSITOS"] = [["LOTE", "CUENTA", "FOLIO", "FOLIO TAMBIÉN EN CUENTA ANTERIOR", "APLICADO (TOTAL DE LA CUENTA)", "FECHA PÓLIZA"]]
    for e in exps:
        for d in e.depositos:
            t["DEPOSITOS"].append([e.lote, "ANTERIOR (TRASPASO)" if d.cuenta_anterior else "NUEVA",
                                   d.folio, "SÍ" if d.folio_tambien_en_anterior else "", d.aplicado_cuenta, d.fecha_poliza])

    # ORIGEN y DÍA van al final: la pestaña de consulta lee A:F por posición.
    t["PAGOS_GPH"] = [["LOTE", "FECHA", "FOLIO", "PLAN", "CAPITAL", "PLAN NUEVO (UPG)", "ORIGEN", "DÍA DE DESCARGA"]]
    sistemas = {"neo": "NEODATA", "gph": "GPH"}
    for e in exps:
        for p in e.pagos:
            t["PAGOS_GPH"].append([e.lote, p.fecha, p.folio, p.plan, p.capital, "SÍ" if p.plan_nuevo else "",
                                   sistemas.get(e.pagos_origen, e.pagos_origen.upper()), e.pagos_fecha])

    t["HISTORIAL"] = [["LOTE", "FUENTE", "FECHA", "USUARIO", "MOVIMIENTO / ESTATUS", "COMENTARIO"]]
    for e in exps:
        for h in datos["historial_proceso"].get(e.lote, []):
            t["HISTORIAL"].append([e.lote, "PROCESO", str(h.get("fechaEstatus") or "")[:16], h.get("nombreUsuario") or "",
                                   h.get("movimiento") or "", (h.get("comentario") or "").strip()])
        for h in datos["historial_contratacion"].get(e.lote, []):
            t["HISTORIAL"].append([e.lote, "CONTRATACIÓN", str(h.get("modificado") or "")[:16], h.get("usuario") or "",
                                   f"{h.get('nombreStatus') or ''} · {h.get('descripcion') or ''}", (h.get("comentario") or "").strip()])

    t["REPARTO"] = [["LOTE", "PUESTO", "NOMBRE", "%", "COMISIÓN TOTAL", "ABONADO", "PENDIENTE"]]
    for e in exps:
        for c in e.comisionistas:
            t["REPARTO"].append([e.lote, PUESTOS.get(c.puesto, f"Rol {c.puesto}"), c.nombre, c.porcentaje, c.total, c.abonado, c.pendiente])
    return t
