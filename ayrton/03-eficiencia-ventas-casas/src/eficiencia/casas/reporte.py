"""Arma un mes de Casas a partir de su foto: BASE → pestañas → Excel, más el resumen y la lista de pendientes.

No pide nada al CRM ni lee las carpetas del Downloader: todo sale de la foto (`eficiencia.foto`), de las excepciones
(`datos/excepciones.json`) y de la tabla subdirector → DR (`datos/tabla_dr.csv`).
"""
from __future__ import annotations

import datetime as dt
import json
from collections import Counter
from pathlib import Path

from .. import excepciones as exc_mod
from .. import foto as foto_mod
from ..config import Config
from . import base as base_mod
from . import excel, pestanas, tabla_dr
from .fuentes import MIGRACION
from .usuarios import Usuarios

PESTANAS = ("BASE", "ASESORES", "COORDINADORES", "GERENTES", "SUBDIRECTORES")


def armar(cfg: Config, anio: int, mes: int, foto: dict | None = None, corte: dt.date | None = None) -> dict:
    foto = foto or foto_mod.cargar(cfg, anio, mes)
    U = Usuarios(foto["usuarios"], foto["historial"], foto["revisados"])
    excepciones, montos_manuales, avisos = exc_mod.cargar(cfg.datos)
    reglas = exc_mod.para_mes(excepciones, anio, mes, montos_manuales, avisos)
    tabla = tabla_dr.cargar(cfg.datos)
    if not tabla:
        reglas.avisos.append("No hay tabla subdirector → director regional: el DR sale del CRM (menos confiable).")
    base, res = base_mod.armar(anio, mes, U, foto["procesos"], foto["montos"], foto["migracion"]["fuera"], tabla,
                               reglas, corte=corte, historial=foto.get("historial_procesos"))
    if foto["migracion"].get("falta_historial") and (anio, mes) == (MIGRACION.year, MIGRACION.month):
        reglas.avisos.append(f"{len(foto['migracion']['falta_historial'])} ventas del 21/03/2026 sin historial: "
                             "no se sabe si son de la migración.")
    tabs = pestanas.armar(base, anio, mes, U, reglas)
    return {"anio": anio, "mes": mes, "foto": foto, "U": U, "base": base, "tabs": tabs, "res": res, "reglas": reglas}


def resumen(r: dict) -> dict:
    """Conteos para la persona y para la pestaña «Meses» del Sheet (sin nombres)."""
    base, tabs = r["base"], r["tabs"]
    cnt = lambda filas, k: dict(Counter(f.get(k) for f in filas))
    pend = [f for f in base if f.get("PENDIENTE")]
    return {
        "mes": f"{r['anio']}-{r['mes']:02d}", "generado": dt.datetime.now().isoformat(timespec="seconds"),
        "foto": foto_mod.resumen(r["foto"]),
        "ventas": r["res"]["ventas"], "ventas_del_mes": r["res"]["del_mes"],
        "fuera_por_migracion": r["res"]["migracion_excluidos"],
        "agregados_por_excepcion": r["res"]["agregados_por_excepcion"], "quitados_por_excepcion": r["res"]["quitados_por_excepcion"],
        "renglones_base": len(base), "asesores_con_venta": r["res"]["con_venta"],
        "estatus": cnt(base, "ESTATUS EXPEDIENTE"),
        "asesores": cnt(tabs["ASESORES"], "¿GENERÓ VENTAS?"), "coordinadores": cnt(tabs["COORDINADORES"], "¿GENERÓ VENTAS?"),
        "gerentes": cnt(tabs["GERENTES"], "¿GENERÓ VENTAS?"), "subdirectores": cnt(tabs["SUBDIRECTORES"], "ROL"),
        "monto_comisionable": round(sum(f.get("MONTO COMISIONABLE") or 0 for f in base), 2),
        "pendientes": {"renglones": len(pend), "lotes": len({f.get("LOTE") for f in pend})},
        "excepciones_aplicadas": {"excluidos": len(r["reglas"].excluir), "no_aplica": len(r["reglas"].no_aplica),
                                  "si_aplica": len(r["reglas"].si_aplica), "agregar": len(r["reglas"].agregar),
                                  "quitar": len(r["reglas"].quitar), "montos_manuales": len(r["reglas"].montos)},
        "avisos": r["reglas"].avisos,
    }


def pendientes(r: dict) -> list[dict]:
    """Un renglón por lote con monto pendiente (para la pestaña Pendientes del Sheet)."""
    vistos, out = set(), []
    for f in r["base"]:
        if not f.get("PENDIENTE") or f.get("LOTE") in vistos:
            continue
        vistos.add(f.get("LOTE"))
        out.append({"mes": f"{r['anio']}-{r['mes']:02d}", "lote": f.get("LOTE"), "proyecto": f.get("PROYECTO"),
                    "condominio": f.get("CONDOMINIO"), "tipo_venta": f.get("TIPO DE VENTA"),
                    "estatus": f.get("ESTATUS EXPEDIENTE"), "proceso_actual": f.get("PROCESO ACTUAL"),
                    "fecha_apartado": str(f.get("FECHA DE APARTADO") or ""),
                    "necesita": "PRECIO CASA" if f.get("TIPO DE VENTA") == "CONSTRUCCIÓN CASA" else "PRECIO TOTAL"})
    return out


def generar(cfg: Config, anio: int, mes: int, corte: dt.date | None = None) -> dict:
    """Arma el mes desde su foto, guarda el Excel y deja `resultado.json` (resumen + pendientes) junto a la foto."""
    r = armar(cfg, anio, mes, corte=corte)
    destino, r["tablas"] = excel.escribir(cfg.reportes, anio, mes, r["base"], r["tabs"], r["U"], r["foto"]["procesos"],
                                          r["foto"]["clientes"])
    res = resumen(r)
    res["excel"] = str(destino)
    res["lista_pendientes"] = pendientes(r)
    d = cfg.mes_dir(anio, mes)
    d.mkdir(parents=True, exist_ok=True)
    (d / "resultado.json").write_text(json.dumps(res, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    r["resumen"] = res
    return r


def ultimo_resultado(cfg: Config, anio: int, mes: int) -> dict | None:
    p = cfg.mes_dir(anio, mes) / "resultado.json"
    return json.loads(p.read_text(encoding="utf-8")) if p.is_file() else None
