"""Builder: junta lo de todas las fuentes en un `Expediente` por lote asignado.

Aquí solo se INTERPRETAN datos (fechas, montos, banderas). Las decisiones de negocio
(qué etiqueta va) viven en `bitacora.reglas`.
"""

from __future__ import annotations

import re

from .fuentes import Datos
from .fuentes.base import LOTE_RE, a_fecha, num
from .fuentes.bitacora_bere import Bitacora
from .modelo import Comisionista, Deposito, Expediente, Pago, Ventana

# El CRM escribe "resicisión" en lotes de 2023 y, desde 2026, también «Elaboración de CORRIDAS, contrato y rescisión»
# (10-dic, ENEH-056: Jurídico «TRÁMITE LISTO» el 13-ago; 18 lotes salían SIN FECHA DE JURÍDICO).
_JURIDICO_MOV = re.compile(r"Elaboraci.n de (corridas, )?contrato y resi?cisi.n", re.I)
_JURIDICO_USR = re.compile(r"Jur.dico", re.I)
_LEYENDA_3 = re.compile(r"(TERCERA|3RA|3ERA|3ER|3A\.?)\s+MENS|A TERCERA", re.I)
_LEYENDA_2 = re.compile(r"(SEGUNDA|2DA|2A\.?)\s+MENS|A SEGUNDA", re.I)
_DIRECTOR_UPGRADE = "GONZALEZ DAVALOS"   # director de proyectos especiales: figura en todas las Upgrade (EEC)


def construir(bitacora: Bitacora, datos: Datos, asignados: tuple[str, ...] | None) -> list[Expediente]:
    """asignados=None: todos los lotes de la pestaña (de Bere y de cualquiera)."""
    filas = sorted((f for f in bitacora.filas.values()
                    if asignados is None or str(f.get("AD", "")).strip().upper() in asignados),
                   key=lambda f: f["_fila"])
    return [_expediente(f, bitacora, datos) for f in filas]


def _expediente(fila: dict, bitacora: Bitacora, datos: Datos) -> Expediente:
    id_lote = re.match(r"\d+", str(fila["E"])).group()
    m = LOTE_RE.match(str(fila.get("C", "")))
    lote = m.group() if m else str(fila.get("C", ""))
    e = Expediente(lote=lote, id_lote=id_lote, asignado=str(fila.get("AD", "")).strip().upper(), bere=fila,
                   panel=datos["panel"].get(id_lote), indicacion=bitacora.indicaciones.get(lote, ""))
    if e.panel and str(e.panel.get("idStatusContratacion", "")).isdigit():
        e.estatus_contratacion = int(e.panel["idStatusContratacion"])
    _juridico(e, datos["historial_proceso"].get(lote, []), fila.get("Z"))
    _reporte(e, datos["reporte"].get(id_lote, []))
    # La leyenda viene del historial del CRM o de lo que Bere ya anotó (AB/AC se heredan día a día,
    # p. ej. FORH-109: "3ER MENS POR ACUSE 29/10/2025").
    e.leyenda_mensualidad = e.leyenda_crm = max(_leyenda(datos["historial_contratacion"].get(lote, [])),
                                                _leyenda([{"comentario": fila.get("AB")}, {"comentario": fila.get("AC")}]))
    w = str(fila.get("W") or "").upper()
    e.tipo_bere = "VENTAS" if "VENTAS" in w else "EEC" if "EEC" in w else ""
    _ventana(e, datos["ventana"].get(lote))
    e.ventana_fecha = getattr(datos, "fechas_ventana", {}).get(lote, "")
    e.pagos = [Pago(p["fecha"], p["folio"], p["plan"], p["capital"]) for p in datos["estados_cuenta"].get(lote, [])]
    e.pagos_fecha = getattr(datos, "fechas", {}).get("estados_cuenta", {}).get(lote, "")
    e.pagos_origen = getattr(datos, "origen", {}).get("estados_cuenta", {}).get(lote, "")
    return e


def _juridico(e: Expediente, movimientos: list[dict], z_bere) -> None:
    """Fecha de jurídico = último 'Elaboración de contrato y rescisión' de Jurídico; si no hay, la Z de Bere."""
    e.fecha_juridico_bere = a_fecha(z_bere)
    candidatos = [m for m in movimientos if _JURIDICO_MOV.search(m.get("movimiento") or "") and _JURIDICO_USR.search(m.get("nombreUsuario") or "")]
    if candidatos:
        ultimo = max(candidatos, key=lambda m: m.get("fechaEstatus") or "")
        e.fecha_juridico, e.juridico_usuario = a_fecha(ultimo["fechaEstatus"]), ultimo.get("nombreUsuario", "")
    else:
        e.fecha_juridico, e.juridico_usuario = a_fecha(z_bere), "(columna Z de la bitácora)" if a_fecha(z_bere) else ""
        # 10-dic (ENEH-056): si Jurídico SÍ tiene movimientos pero ninguno se reconoce, el «sin fecha» puede ser falso
        # (el CRM renombró el paso). Se guardan para avisarlo con nombre, fecha y usuario.
        e.juridico_sin_reconocer = [m for m in movimientos if _JURIDICO_USR.search(m.get("nombreUsuario") or "")
                                    and not re.match(r"Revisi.n de propuestas", m.get("movimiento") or "", re.I)]
    # Regla (Ayrton, 23-nov): se usa la MÁS RECIENTE. Si la de Bere es más nueva que la del CRM, gana la de Bere.
    zb = e.fecha_juridico_bere
    if zb and e.fecha_juridico and zb > e.fecha_juridico and (zb - e.fecha_juridico).days >= 1:
        e.fecha_juridico, e.juridico_usuario = zb, "(columna Z de la bitácora: más reciente que la del CRM)"


def _reporte(e: Expediente, renglones: list[dict]) -> None:
    if not renglones:
        return
    e.primera_comision_liquidada = not any(str(r.get("validaLiquidadas")) == "0" for r in renglones)
    r = renglones[0]
    e.superficie_destino = num(r.get("sup")) or None
    e.superficie_origen = num(r.get("supSumLoteOrigen")) or None
    e.precio_origen = num(str(r.get("totalNeto2Origen") or "").split(" ")[0])
    e.tipo_proceso = r.get("tipoProceso") or ""


def _leyenda(pasos: list[dict]) -> int:
    n = 0
    for p in pasos:
        t = str(p.get("comentario") or "")
        n = max(n, 3 if _LEYENDA_3.search(t) else 2 if _LEYENDA_2.search(t) else 0)
    return n


def _ventana(e: Expediente, v: dict | None) -> None:
    if not v or "saldos" not in v:
        return
    s, t = v["saldos"], v.get("totales")
    e.ventana = Ventana(disponible=num(s.get("suma disponible usuarios")), enganche=num(s.get("Enganche")),
                        cuenta_anterior_aplicado=num(s.get("cuenta anterior: aplicado")),
                        cuenta_nueva_aplicado=num(s.get("cuenta nueva: aplicado")), mensaje=str(s.get("mensajes") or ""),
                        aportado=num(s.get("Aportado (Neodata)")),
                        pagado_primera_venta=t["pagado_primera_venta"] if t else 0.0,
                        pagado_lote=t["pagado_lote"] if t else 0.0, con_totales=bool(t),
                        origen=t.get("origen", "") if t else "", plan_pct=t.get("plan_pct", 0.0) if t else 0.0,
                        pagos_casas=t.get("pagos_casas", 0.0) if t else 0.0,
                        registro_casas=t.get("registro_casas", False) if t else False,
                        esquema_casas=t.get("esquema_casas", "") if t else "")
    e.depositos = [Deposito(folio=str(d.get("folio") or ""), cuenta_anterior="anterior" in str(d.get("cuenta") or "").lower(),
                            folio_tambien_en_anterior=str(d.get("folio_tambien_en_cuenta_anterior")) in ("1", "True"),
                            aplicado_cuenta=num(d.get("cuenta_Aplicado")), fecha_poliza=str(d.get("cuenta_fpoliza") or "")[:16])
                   for d in v["depositos"]]
    # La ventana trae a los comisionistas en forma "porcentajes" (sin abonos) o "abonado" (ya se les
    # pagó algo); los campos son los mismos. La fila "EMPRESA 20%" viene en 0 y no es comisionista.
    e.comisionistas = [Comisionista(puesto=str(u.get("id_rol") or ""), nombre=str(u.get("nombre") or "").strip(),
                                    porcentaje=num(u.get("porcentaje")), total=num(u.get("comision_total")),
                                    abonado=num(u.get("comision_abonada")), pendiente=num(u.get("comision_pendiente")))
                       for u in v["usuarios"] if u.get("forma") in ("porcentajes", "abonado") and num(u.get("porcentaje")) > 0]
    if e.comisionistas:
        if any(_DIRECTOR_UPGRADE in c.nombre.upper() for c in e.comisionistas):
            e.tipo_ventana = "EEC"
        elif sum(c.porcentaje for c in e.comisionistas) >= 7.9:
            e.tipo_ventana = "VENTAS"
