"""ALERTA SISTEMAS: problemas de los SISTEMAS (CRM, Neodata, panel), no del lote.

No cambian la etiqueta: sirven para cotejar y para llevarle a TI / Admon casos concretos con números
(regularizar los sistemas, no solo automatizar). Las reglas de negocio (anticipo, mensualidades,
primera venta) NO son alerta.
"""

from __future__ import annotations

from ..modelo import Etiqueta, Resultado
from .base import pesos
from ..fuentes.base import num


def alertas(r: Resultado) -> list[str]:
    e = r.expediente
    v = e.ventana
    out: list[str] = []
    if not v and e.panel and str(e.panel.get("enMaderasFlex")) != "1" and "id_sede" in e.panel and not e.panel["id_sede"]:
        out.append("SIN SEDE EN CRM: NO APARECE EL BOTÓN DE DISPERSIÓN")
    if not e.panel or not v:
        return out
    # 10-dic (TUNH-031, PUMH-096): el panel dice que la comisión ya se pagó toda, pero la ventanita trae comisionistas
    # con $0 cobrado y hay disponible: si se dispersa, se reparte como si nadie hubiera cobrado. No cambia la etiqueta
    # (Bere, 25-nov: «liquidada» del panel no es dato por sí solo); se avisa para revisarlo con TI / Admon.
    abonada, pendiente = num(e.panel.get("tblComisionAbonada")), e.panel.get("tblComisionPendiente")
    if (pendiente is not None and num(pendiente) <= 1 and abonada > 1 and e.comisionistas
            and sum(c.abonado for c in e.comisionistas) <= 1 and v.disponible > 1):
        out.append(f"PANEL LIQUIDADO ({pesos(abonada)}) Y COMISIONISTAS EN $0")
    if e.tipo_dispersion == "VENTAS":
        real = v.disponible_real if v.disponible_real > 0 else 0.0
        # En reubicaciones el lote nuevo en $0 es normal (el dinero vino en el traspaso).
        if v.con_totales and v.aportado <= 1 and v.total_pagado > 1 and not e.reubicada_de:
            from ..fuentes.neodata_catalogo import resumen_corto
            out.append(resumen_corto(e.lote, e.contratos_neodata))
        elif e.primera_comision_liquidada and sum(c.pendiente for c in e.comisionistas) <= 1 and real > 1:
            # «Liquidada» no es dato (Bere, 25-nov 2:04–2:11): solo se alerta cuando cambia la decisión, o sea, hay
            # dinero y la ventanita no trae comisión pendiente → el panel perdió el registro (TICKET, SACH-070). Con
            # reparto en la ventanita el $0 del panel es cosmético (ANDH-012) y sin dinero no importa.
            out.append("PANEL SIN COMISIÓN REGISTRADA")
        elif v.con_totales and v.disponible - v.disponible_real > 1:
            out.append(f"CRM INFLADO: MUESTRA {pesos(v.disponible)}, REAL {pesos(real)}")
        bere_total = num(e.bere.get("AO"))
        if bere_total and e.precio_origen and v.plan_pct and abs(bere_total - e.precio_origen * v.plan_pct / 100) > 1:
            pct_bere = bere_total / e.precio_origen * 100
            out.append(f"% DEL PLAN: CRM {v.plan_pct:g}% Y BERE {pct_bere:.1f}% (TOTAL DE COMISIÓN)")
    else:
        nuevos = [d for d in e.depositos if not d.cuenta_anterior]
        a = e.absorbido_traspaso
        if v.atorado > 1 and not nuevos:
            out.append("CUENTA NUEVA SIN ABRIR EN NEODATA (TICKET 159231)")
        elif a and a[2] > 1:
            out.append(f"TRASPASO ABSORBIÓ {pesos(a[2])}")
        elif nuevos and all(d.folio_tambien_en_anterior for d in nuevos):
            out.append("DINERO NUEVO CON FOLIO DEL TRASPASO")
    if v.esquema_casas == "2" and r.etiqueta != Etiqueta.CASAS:
        out.append("ESQUEMA DE CRÉDITO DE CASAS: ¿ES DE CASAS?")
    for h in r.hallazgos:
        if h.regla == "comisionistas" and h.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA:
            out.append("GERENTE DESACTUALIZADO EN PANEL CRM")
        elif h.regla == "comisionistas" and h.etiqueta == Etiqueta.TICKET:
            out.append("PUESTO VACANTE EN DIRECTORIO (TICKET TI)")
        elif h.regla == "tipo" and h.revisar.startswith("la ventana del CRM parece"):
            out.append("TIPO EN DETALLES (W) ≠ CRM")
    return out
