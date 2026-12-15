"""Pestañas ASESORES, COORDINADORES, GERENTES y SUBDIRECTORES a partir de la BASE (como las tablas dinámicas de Silvia).

Reglas (manual págs. 11–15 y sus reportes; validadas en `validar_pestanas.py`):
- Cada pestaña junta las filas de BASE por la persona (asesor, coordinador, gerente o subdirector de la línea) y suma
  monto en proceso, monto contratado, con y sin modelo. TOTAL = en proceso + contratado; TRÁMITES = sin + con modelo.
- ¿GENERÓ VENTAS?:
  - NO APLICA si la persona no aplica en el mes (nuevo ingreso, cambio de puesto o estatus, simbólico);
  - NO APLICA POR SER COORDINADOR si solo tuvo ventas canceladas hechas como coordinador;
  - SÍ si tiene al menos una venta apartada o contratada;
  - NO en otro caso (las canceladas solas no cuentan: así lo hace en ene, feb y abr; en marzo las contó).
- control (ASESORES): VENTA COORDINADOR si vendió con puesto de coordinador; si no, VENTA ASESOR.
- NO GENERÓ VENTAS (MES) = 1 si ¿GENERÓ VENTAS? = NO.
- COORDINADORES: ventas compartidas (con otro coordinador), ventas hechas «como asesor» y número de asesores a cargo
  (distintos, en BASE). GERENTES: número de asesores a cargo.
- Las columnas de comentarios quedan vacías: las llenan Comercialización y Contraloría en la retroalimentación.
"""
from __future__ import annotations

import datetime as dt
from collections import defaultdict

from ..excepciones import Reglas
from .base import VIVAS, aplica, puesto, sede, tipo_asesor
from .usuarios import NOMBRE_ESTATUS, Usuarios

META = "NO SE HAN ESTABLECIDO METAS PARA ESTE PROYECTO"

MOTIVO = {"NO APLICA POR NUEVO INGRESO": "NUEVO INGRESO", "NO APLICA POR CAMBIO DE PUESTO": "CAMBIÓ DE PUESTO EN EL MES A EVALUAR",
          "NO APLICA POR CAMBIO DE ESTATUS": "CAMBIÓ DE ESTATUS EN EL MES A EVALUAR",
          "NO APLICA POR SER ASESOR SIMBÓLICO": "ASESOR SIMBOLICO", "NO SE HA ESPECIFICADO ASESOR": "NO SE HA ESPECIFICADO ASESOR"}


def _sumas(filas):
    s = {k: sum(f.get(k) or 0 for f in filas) for k in ("MONTO EN PROCESO", "MONTO CONTRATADO", "SIN MODELO ASIGNADO", "CON MODELO ASIGNADO")}
    s["TOTAL"] = s["MONTO EN PROCESO"] + s["MONTO CONTRATADO"]
    s["TRÁMITES EN PROCESO O CONTRATADOS"] = s["SIN MODELO ASIGNADO"] + s["CON MODELO ASIGNADO"]
    return s


def generó(filas, aplica_txt, como_coordinador=False):
    """(¿GENERÓ VENTAS?, motivo para COMENTARIOS CONTRALORIA)."""
    if not aplica_txt.startswith("SÍ"):
        return "NO APLICA", MOTIVO.get(aplica_txt, aplica_txt)
    est = {f["ESTATUS EXPEDIENTE"] for f in filas}
    if est & set(VIVAS):
        return "SÍ", "SÍ GENERÓ VENTAS"
    if "CANCELADO" in est and como_coordinador:
        return "NO APLICA", "NO APLICA POR SER COORDINADOR"
    return "NO", "NO GENERÓ VENTAS"


FAC = {"1": "FACTOR HUMANO", "2": "INCUBADORA FHC"}


def _datos(U: Usuarios, uid: str, fin: dt.datetime, fila_base: dict, puesto_fijo: str | None = None) -> dict:
    """Datos generales. SEDE SUB y DIRECTOR REGIONAL salen del primer renglón de BASE de la persona (como el BUSCARV
    de Silvia). En COORDINADORES y GERENTES el puesto es el de la pestaña (+ FACTOR HUMANO), no el rol del CRM."""
    e = U.en(uid, fin) or U.lista.get(uid) or {}
    hoy = U.lista.get(uid) or {}
    p = puesto_fijo + FAC.get(e.get("fac_humano") or "", "") if puesto_fijo else puesto(e, hoy)
    return {"NOMBRE": U.nombre(uid), "FECHA DE ALTA EN CRM": hoy.get("alta"), "PUESTO": p,
            "ESTATUS": NOMBRE_ESTATUS.get(e.get("estatus") or "", "SIN ESPECIFICAR"), "TIPO": tipo_asesor(e or None),
            "SEDE": sede(e) or "SIN ESPECIFICAR", "SEDE SUB": fila_base.get("SEDE SUB") or "SIN ESPECIFICAR",
            "DIRECTOR REGIONAL": fila_base.get("DIRECTOR REGIONAL") or "SIN ESPECIFICAR"}


def _fila(datos, sumas, gen, motivo):
    out = dict(datos)
    out.update(sumas)
    out.update({"¿GENERÓ VENTAS?": gen, "META": META,
                "VALIDACIÓN": {"SÍ": "SÍ GENERÓ VENTAS", "NO": "NO GENERÓ VENTAS"}.get(gen, "NO APLICA"),
                "COMENTARIO FINAL": "", "COMENTARIOS CONTRALORIA": motivo})
    return out


def armar(base: list[dict], anio: int, mes: int, U: Usuarios, reglas: Reglas | None = None) -> dict[str, list[dict]]:
    ini = dt.datetime(anio, mes, 1)
    fin = dt.datetime(anio + (mes == 12), mes % 12 + 1, 1)
    por = {k: defaultdict(list) for k in ("ID ASESOR", "ID COORDINADOR", "ID GERENTE", "ID SUBDIRECTOR", "ID REGIONAL")}
    for f in base:
        for k in por:
            if f.get(k) not in (None, "", "0", "None"):
                por[k][str(f[k])].append(f)

    asesores = []
    for uid, fs in por["ID ASESOR"].items():
        como_coord = any(str(f.get("PUESTO", "")).startswith("COORDINADOR") for f in fs)
        gen, mot = generó(fs, fs[0].get("APLICA/NO APLICA") or "SÍ APLICA EVALUACIÓN", como_coord)
        d = _datos(U, uid, fin, fs[0])
        d["PUESTO"] = fs[0].get("PUESTO") or d["PUESTO"]
        d["SEDE"] = fs[0].get("SEDE DEL ASESOR") or d["SEDE"]
        d["TIPO ASESOR (CRM)"] = fs[0].get("TIPO DE ASESOR") or d.pop("TIPO")
        d.pop("TIPO", None); d.pop("ESTATUS", None)
        fila = _fila({"NOMBRE": d["NOMBRE"], "ID ASESOR": uid, **{k: v for k, v in d.items() if k != "NOMBRE"}}, _sumas(fs), gen, mot)
        fila["¿LLEGÓ A SU META?"] = fila["VALIDACIÓN"]
        fila["control"] = "VENTA COORDINADOR" if como_coord else "VENTA ASESOR"
        fila["NO GENERÓ VENTAS (MES)"] = 1 if gen == "NO" else 0
        asesores.append(fila)

    def jefes(clave, nombre_id, extra, puesto_fijo):
        out = []
        for uid, fs in por[clave].items():
            gen, mot = generó(fs, aplica(U, uid, ini, fin, reglas))
            d = _datos(U, uid, fin, fs[0], puesto_fijo)
            tipo = d.pop("TIPO")
            fila = _fila({"NOMBRE": d.pop("NOMBRE"), nombre_id: uid, **d, f"TIPO {clave.split()[1]} (CRM)": tipo}, _sumas(fs), gen, mot)
            fila.update(extra(uid, fs))
            out.append(fila)
        return out

    def extra_coord(uid, fs):
        vendidas = [f for f in fs if f.get("idProceso")]
        compartidas = {f["idProceso"] for f in vendidas if (f.get("# ASESOR") or 1) > 1 and
                       len({str(g.get("ID COORDINADOR")) for g in base if g.get("idProceso") == f["idProceso"]}) > 1}
        return {"VENTAS COMPARTIDAS": len(compartidas),
                "VENTAS GENERADAS COMO \"ASESOR\"": sum(1 for f in vendidas if str(f.get("ID ASESOR")) == uid and f["ESTATUS EXPEDIENTE"] in VIVAS),
                "NUMERO DE ASESORES POR COORDINADOR": len({str(f["ID ASESOR"]) for f in fs if f.get("ID ASESOR")})}

    coordinadores = jefes("ID COORDINADOR", "ID COORDINADOR", extra_coord, "COORDINADOR DE VENTAS")
    gerentes = jefes("ID GERENTE", "ID GERENTE",
                     lambda uid, fs: {"NUMERO DE ASESORES POR GERENTE": len({str(f["ID ASESOR"]) for f in fs if f.get("ID ASESOR")})},
                     "GERENTE")
    subdirectores = []
    for clave, rol in (("ID SUBDIRECTOR", "SUBDIRECTOR"), ("ID REGIONAL", "DIRECTOR REGIONAL")):
        for uid, fs in por[clave].items():
            d = _datos(U, uid, fin, fs[0])
            s = _sumas(fs)
            subdirectores.append({"NOMBRE": d["NOMBRE"], "ROL": rol, "SEDE": d["SEDE"], "TIPO SUBDIRECTOR (CRM)": d["TIPO"],
                                  "DIRECTOR REGIONAL": d["DIRECTOR REGIONAL"] if rol == "SUBDIRECTOR" else d["NOMBRE"], **s,
                                  "META MENSUAL": META, "COMENTARIO FINAL": "", "_id": uid})
    for lista, k in ((asesores, "TOTAL"), (coordinadores, "TOTAL"), (gerentes, "TOTAL"), (subdirectores, "TOTAL")):
        lista.sort(key=lambda r: -(r.get(k) or 0))
    return {"ASESORES": asesores, "COORDINADORES": coordinadores, "GERENTES": gerentes, "SUBDIRECTORES": subdirectores}
