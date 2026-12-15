"""Pestaña BASE del reporte de eficiencia: una fila por asesor y venta del mes, más los asesores sin ventas.

Reglas (medidas contra los reportes de Silvia; ver `02 Eficiencia casas/HALLAZGOS.md` §7–8):
- Ventas del mes: fechaApartado en el mes, sin la migración del 21/03/2026; más/menos las excepciones de lote.
- ESTATUS EXPEDIENTE: cancelados → CANCELADO; finalizados → CONTRATADO; en proceso → APARTADO (como estaban el día de
  la foto).
- TIPO DE VENTA: `casa` = 2 → CASA + LOTE; si no, CONSTRUCCIÓN CASA.
- MONTO VENTA (fórmula de Silvia): CONSTRUCCIÓN CASA → PRECIO CASA; CASA + LOTE → PRECIO FINAL; solo si APARTADO o
  CONTRATADO. MONTO COMISIONABLE = MONTO VENTA / # ASESOR. Precio casa = F5 de la corrida; precio final = F11.
  Sin corrida ni orden de compra ni monto manual → PENDIENTE (no un 0 silencioso).
- Puesto, tipo y estatus del asesor: su estado al día 1 del mes siguiente.
- SEDE DEL ASESOR = sede + grupoSede («GRUPO A/B»); DIRECTOR REGIONAL por la tabla subdirector → DR.
- Sin ventas: plantilla al día 1 del mes siguiente (tipo CASAS o CASAS-TERRENOS, rol asesor, estatus Activo) que no
  vendió en el mes, menos las excepciones «Excluir del reporte».
- APLICA / NO APLICA, en este orden: excepción de Silvia; sin asesor; simbólico; alta en el mes o después → NUEVO
  INGRESO; cambio de rol en el mes → CAMBIO DE PUESTO; cambio de estatus en el mes → CAMBIO DE ESTATUS; si no, SÍ APLICA.

Ventas compartidas: una fila por línea; # ASESOR = número de líneas. Cancelados solo trae la línea principal.
"""
from __future__ import annotations

import datetime as dt

from ..excepciones import Reglas
from .fuentes import LINEA
from .usuarios import NOMBRE_ESTATUS, PUESTO_ROL, TIPO, Usuarios

GRUPO = {"1": "GRUPO A", "2": "GRUPO B"}
ESTATUS_FUENTE = {"cancelados": "CANCELADO", "finalizados": "CONTRATADO", "en_proceso": "APARTADO"}
VIVAS = ("APARTADO", "CONTRATADO")


def limites(anio: int, mes: int) -> tuple[dt.datetime, dt.datetime]:
    return dt.datetime(anio, mes, 1), dt.datetime(anio + (mes == 12), mes % 12 + 1, 1)


def ventas_del_mes(anio: int, mes: int, procesos: dict, fuera_migracion: set[str], reglas: Reglas) -> tuple[list[dict], dict]:
    del_mes = [p for p in procesos.values() if p["fecha_apartado"] and (p["fecha_apartado"].year, p["fecha_apartado"].month) == (anio, mes)]
    vts = [p for p in del_mes if str(p["idProceso"]) not in fuera_migracion]
    quitados = [p for p in vts if str(p.get("nombreLote")) in reglas.quitar]
    vts = [p for p in vts if str(p.get("nombreLote")) not in reglas.quitar]
    ya = {str(p["idProceso"]) for p in vts}
    agregados = [p for p in procesos.values() if str(p.get("nombreLote")) in reglas.agregar and str(p["idProceso"]) not in ya]
    vts += agregados
    no_encontrados = sorted(set(reglas.agregar) - {str(p.get("nombreLote")) for p in agregados} - {str(p.get("nombreLote")) for p in vts})
    for l in no_encontrados:
        reglas.avisos.append(f"Lote {l}: la excepción «Agregar lote al mes» no encontró ese lote en las ventas.")
    return vts, {"del_mes": len(del_mes), "migracion_excluidos": len(del_mes) - len([p for p in del_mes if str(p["idProceso"]) not in fuera_migracion]),
                 "agregados_por_excepcion": len(agregados), "quitados_por_excepcion": len(quitados), "ventas": len(vts)}


def sede(e: dict | None, grupo: bool = True) -> str:
    """Sede como la escribe Silvia: «QUERÉTARO», «CIUDAD DE MÉXICOGRUPO B» (sede + grupoSede pegado)."""
    if not e:
        return ""
    return (e.get("sede") or "").upper() + (GRUPO.get(e.get("grupoSede") or "", "") if grupo else "")


def directivos(U: Usuarios, sub: str | None, dr: str | None, fin: dt.datetime, tabla: dict) -> dict:
    """SUBDIRECTOR, SEDE SUB y DIRECTOR REGIONAL. El DR sale de la tabla subdirector → DR (como Silvia); si el
    subdirector no está en la tabla, el regional que trae la venta o la línea."""
    sub = None if str(sub) in ("None", "", "0") else str(sub)
    e = (U.en(sub, fin) or U.lista.get(sub)) if sub else None
    dr_t = tabla.get(sub or "") or tabla.get(U.nombre(sub) if sub else "")
    dr_nombre = (U.nombre(dr_t) if dr_t and dr_t.isdigit() else dr_t) or (U.nombre(dr) if str(dr) not in ("None", "", "0") else "")
    return {"SUBDIRECTOR": U.nombre(sub) if sub else "SIN ESPECIFICAR", "SEDE SUB": sede(e, grupo=False) or "SIN ESPECIFICAR",
            "DIRECTOR REGIONAL": dr_nombre or "SIN ESPECIFICAR"}


def tipo_asesor(e: dict | None) -> str:
    if not e:
        return "SIN ESPECIFICAR"
    t = TIPO.get(e["tipo"] or "", "SIN ESPECIFICAR")
    extra = {"ZONA FRONTERIZA": " ZONA FRONTERIZA", "ESTADOS UNIDOS": " ESTADOS UNIDOS"}.get(e.get("nomRes") or "", "")
    return t + extra


def puesto(e: dict | None, hoy: dict | None = None) -> str:
    """Puesto con el texto de la lista («ASESOR FINANCIERO»…) si el rol no ha cambiado; si cambió, el del rol."""
    if not e:
        return "SIN ESPECIFICAR"
    if hoy and hoy.get("puesto") and hoy.get("id_rol") == e["id_rol"]:
        p = hoy["puesto"]
    else:
        p = PUESTO_ROL.get(e["id_rol"] or "", e.get("puesto") or "SIN ESPECIFICAR")
    return p + {"1": "FACTOR HUMANO", "2": "INCUBADORA FHC"}.get(e.get("fac_humano") or "", "")


def coordina(U: Usuarios, uid: str | None, fecha: dt.datetime) -> bool:
    """Regla de Silvia cuando la venta no trae coordinador: el vendedor se pone como su propio coordinador si en la
    fecha de apartado era coordinador o gerente, o si era asesor con gente a su cargo."""
    if not uid:
        return False
    e = U.en(uid, fecha) or U.lista.get(uid) or {}
    return e.get("id_rol") in ("9", "3") or U.a_cargo(uid, fecha) > 0


def aplica(U: Usuarios, uid: str | None, ini: dt.datetime, fin: dt.datetime, reglas: Reglas | None = None) -> str:
    if reglas and uid in reglas.no_aplica:
        return f"NO APLICA: {reglas.no_aplica[uid]}"
    if reglas and uid in reglas.si_aplica:
        return "SÍ APLICA EVALUACIÓN"
    if not uid or uid in ("0", "None"):
        return "NO SE HA ESPECIFICADO ASESOR"
    hoy = U.lista.get(uid)
    if not hoy:
        return "NO SE HA ESPECIFICADO ASESOR"
    if hoy.get("simbolico") == "1":
        return "NO APLICA POR SER ASESOR SIMBÓLICO"
    if hoy["alta"] and hoy["alta"] >= ini:  # alta en el mes, o después (Silvia arma el reporte semanas más tarde)
        return "NO APLICA POR NUEVO INGRESO"
    cambios = U.cambios_entre(uid, ini, fin)
    if any(c["campo"] == "id_rol" for c in cambios):
        return "NO APLICA POR CAMBIO DE PUESTO"
    if any(c["campo"] == "estatus" for c in cambios):
        return "NO APLICA POR CAMBIO DE ESTATUS"
    return "SÍ APLICA EVALUACIÓN"


def _sin_ventas(uid, e, ln, tipo, estatus, pto, U, ini, fin, tabla, reglas) -> dict:
    return {"ID ASESOR": uid, "ID COORDINADOR": ln["coord"], "ID GERENTE": ln["ger"], "ID SUBDIRECTOR": ln["sub"],
            "ID REGIONAL": ln["dr"], "TIPO DE ASESOR": tipo, "ESTATUS ASESOR": estatus, "PUESTO": pto,
            "TIPO DE CONTRATO": "Sin ventas", "TIPO DE VENTA": "Sin ventas", "ESTATUS EXPEDIENTE": "Sin ventas",
            "MONTO VENTA": 0, "MONTO COMISIONABLE": 0, "MONTO EN PROCESO": 0, "MONTO CONTRATADO": 0,
            "CON MODELO ASIGNADO": 0, "SIN MODELO ASIGNADO": 0, "TRÁMITE EN PROCESO O CONTRATADO": 0,
            "# ASESOR": 1, "APLICA/NO APLICA": aplica(U, uid, ini, fin, reglas),
            "SEDE DEL ASESOR": sede(e), **directivos(U, ln["sub"], ln["dr"], fin, tabla)}


def al_corte(v: dict, estatus: str, hist: dict | None, corte: dt.date) -> tuple[str, str | None, str]:
    """Estatus y proceso actual de una venta como estaban al final del día `corte` (historial del lote).

    - Cancelada después del corte → APARTADO (fechaCancelacion de `dl casas cancelled`).
    - Finalizada después del corte → APARTADO (fecha en que llegó a «Acuse de recibido»; si no hay, su último
      movimiento).
    - Proceso actual = el último paso con fecha ≤ corte.
    Devuelve (estatus, proceso actual o None si no hay historial, motivo del cambio o "")."""
    tope = dt.datetime.combine(corte, dt.time.max)
    motivo = ""
    if estatus == "CANCELADO" and v.get("fecha_cancelacion") and v["fecha_cancelacion"] > corte:
        estatus, motivo = "APARTADO", "cancelada después del corte"
    if v["fuente"] == "finalizados" and hist:
        fin = hist.get("fin") or hist.get("ultimo")
        if fin and dt.datetime.fromisoformat(fin) > tope:
            estatus, motivo = "APARTADO", "contratada después del corte"
    proceso = None
    if hist and hist.get("pasos"):
        antes = [p for t, p in hist["pasos"] if dt.datetime.fromisoformat(t) <= tope]
        proceso = antes[-1] if antes else None
    return estatus, proceso, motivo


def armar(anio: int, mes: int, U: Usuarios, procesos: dict, montos: dict, fuera_migracion: set[str], tabla: dict,
          reglas: Reglas, corte: dt.date | None = None, historial: dict | None = None) -> tuple[list[dict], dict]:
    """BASE del mes. `corte`: el estatus y el proceso actual de cada venta se regresan a ese día (`al_corte`), con el
    historial del lote si lo hay. Sin corte = como estaban el día de la foto."""
    ini, fin = limites(anio, mes)
    vts, res = ventas_del_mes(anio, mes, procesos, fuera_migracion, reglas)
    montos = {**montos, **reglas.montos}          # lo capturado a mano gana
    filas, vendieron = [], set()
    for v in vts:
        lineas = v.get("lineas") or [{k: v.get(k) for k in LINEA}]
        n_ase = len(lineas)
        for ln in lineas:
            uid = str(ln["idAsesor"]) if ln.get("idAsesor") not in (None, "") else None
            e = (U.en(uid, fin) or U.lista.get(uid)) if uid else None
            fa = dt.datetime.combine(v["fecha_apartado"], dt.time(12))
            sin_coord = str(ln.get("idCoordinador")) in ("None", "", "0")
            se_coordina = sin_coord and coordina(U, uid, fa)
            estatus = ESTATUS_FUENTE[v["fuente"]]
            proceso_actual = v.get("nombreProceso")
            if corte:
                h = (historial or {}).get(str(v["idProceso"]))
                estatus, proc_corte, motivo = al_corte(v, estatus, h, corte)
                if proc_corte:
                    proceso_actual = proc_corte
                al = res.setdefault("al_corte", {"con_historial": 0, "sin_historial": 0})
                al["con_historial" if h else "sin_historial"] += 1
                if motivo:
                    al[motivo] = al.get(motivo, 0) + 1
            tipo_venta = "CASA + LOTE" if str(v.get("casa")) == "2" else "CONSTRUCCIÓN CASA"
            m = montos.get(str(v["nombreLote"]))
            precio_casa = m["precio_casa"] if m else None
            precio_final = m["precio_total"] if m else None
            base_monto = precio_casa if tipo_venta == "CONSTRUCCIÓN CASA" else precio_final
            monto = (base_monto or 0) if estatus in VIVAS else 0
            con_modelo = 1 if (v.get("supC") not in (None, "", "0", 0) and estatus in VIVAS) else 0
            sin_modelo = 1 if (not con_modelo and estatus == "APARTADO") else 0
            pendiente = estatus in VIVAS and not base_monto
            filas.append({
                "idProceso": str(v["idProceso"]), "ID LOTE": v["idLote"], "LOTE": v["nombreLote"], "CONDOMINIO": v["condominio"],
                "PROYECTO": v["proyecto"], "ID CLIENTE": v["idCliente"], "ID ÚNICO (CLIENTE)": f"{v['idLote']}-{v['idCliente']}",
                "TIPO DE CONTRATO": (v.get("tipoContrato") or "").capitalize(), "ADITIVAS": m.get("aditivas") if m else None,
                "PRECIO CASA": precio_casa, "PRECIO FINAL": precio_final, "MONTO VENTA": monto, "# ASESOR": n_ase,
                "MONTO COMISIONABLE": monto / n_ase, "FECHA DE APARTADO": v["fecha_apartado"], "ID ASESOR": uid,
                "ID COORDINADOR": uid if se_coordina else ln.get("idCoordinador"), "ID GERENTE": ln.get("idGerente"),
                "ID SUBDIRECTOR": ln.get("idSubdirector"), "ID REGIONAL": ln.get("idRegional"),
                "VENTA COMPARTIDA": "Sí" if n_ase > 1 else "No", "TIPO DE ASESOR": tipo_asesor(e),
                "ESTATUS ASESOR": NOMBRE_ESTATUS.get((e or {}).get("estatus") or "", "SIN ESPECIFICAR"),
                "PUESTO": "COORDINADOR DE VENTAS" if se_coordina else puesto(e, U.lista.get(uid or "")),
                "TIPO DE VENTA": tipo_venta, "PROCESO ACTUAL": proceso_actual, "SUPERFICIE CONSTRUCCIÓN": v.get("supC"),
                "CON MODELO ASIGNADO": con_modelo, "SIN MODELO ASIGNADO": sin_modelo,
                "TRÁMITE EN PROCESO O CONTRATADO": 1 if estatus in VIVAS else 0,
                "MONTO EN PROCESO": monto / n_ase if estatus == "APARTADO" else 0,
                "MONTO CONTRATADO": monto / n_ase if estatus == "CONTRATADO" else 0,
                "ESTATUS EXPEDIENTE": estatus, "APLICA/NO APLICA": aplica(U, uid, ini, fin, reglas),
                "SIN CORRIDA": m is None, "PENDIENTE": pendiente, "FUENTE MONTO": m["fuente"] if m else "",
                "AGREGADO POR EXCEPCIÓN": reglas.agregar.get(str(v["nombreLote"]), ""),
                "SEDE DEL ASESOR": sede(e), **directivos(U, ln.get("idSubdirector"), ln.get("idRegional"), fin, tabla),
            })
            if uid:
                vendieron.add(uid)
    for uid in sorted(U.lista, key=lambda x: int(x) if x.isdigit() else 0):
        if uid in vendieron or uid in reglas.excluir:
            continue
        e = U.en(uid, fin)
        if not e or e["tipo"] not in ("3", "7") or e["id_rol"] != "7" or e["estatus"] != "1":
            continue
        filas.append(_sin_ventas(uid, e, U.linea(uid, fin), tipo_asesor(e), "Activo", puesto(e, U.lista.get(uid)),
                                 U, ini, fin, tabla, reglas))
    res.update({"filas": len(filas), "con_venta": len(vendieron),
                "sin_corrida": sum(1 for f in filas if f.get("SIN CORRIDA")),
                "pendientes": sum(1 for f in filas if f.get("PENDIENTE"))})
    return filas, res
