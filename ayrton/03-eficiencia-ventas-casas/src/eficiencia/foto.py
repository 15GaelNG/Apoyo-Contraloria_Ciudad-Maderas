"""La FOTO del mes: todo lo que el reporte necesita, congelado el día del cierre.

Se toma de las descargas de `dl` (con lista blanca) y se guarda en `salida/meses/AAAA-MM/foto.json.gz`. Desde ahí:
- el motor no vuelve a leer las carpetas del Downloader;
- «Regenerar» un mes (por una excepción nueva) da exactamente lo mismo, aunque después haya descargas nuevas;
- se puede explicar cualquier número: la foto dice de qué descarga salió cada cosa.

Lo que guarda (sin CURP/RFC/CLABE ni contactos):
  usuarios   lista del día (CAMPOS_LISTA)            historial   cambios hasta la hora de la lista
  procesos   ventas en proceso/finalizadas/canceladas (CAMPOS_PROCESO)
  clientes   nombre del cliente por idProceso (columna CLIENTE)
  montos     precio casa/total de cada lote (corrida u orden de compra)
  migracion  procesos que no cuentan por la migración del 21/03/2026
  fuentes    carpeta y hora de cada descarga usada
"""
from __future__ import annotations

import datetime as dt
import gzip
import json
from pathlib import Path

from .casas import fuentes
from .casas.usuarios import fecha
from .config import Config

VERSION = 1


def ruta(cfg: Config, anio: int, mes: int) -> Path:
    return cfg.mes_dir(anio, mes) / "foto.json.gz"


def existe(cfg: Config, anio: int, mes: int) -> bool:
    return ruta(cfg, anio, mes).is_file()


def base_anterior(cfg: Config, sin: tuple[int, int]) -> dict | None:
    """La foto más reciente de OTRO mes, tal cual está guardada (sin convertir fechas), o None.

    Es la base de una PC nueva: lo que esa foto ya trae (historial de usuarios, montos de corridas, historial de los
    procesos) no se vuelve a pedir al CRM. Ver `completar_con_base`."""
    for p in sorted((cfg.salida / "meses").glob("*/foto.json.gz"), reverse=True):
        try:
            anio, mes = map(int, p.parent.name.split("-"))
            if (anio, mes) == sin:
                continue
            with gzip.open(p, "rt", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            continue
    return None


def completar_con_base(base: dict | None, hist: dict, revisados: set[str], montos: dict,
                       hproc: dict | None = None) -> None:
    """Llena, EN SU LUGAR, lo que las descargas de esta PC no traen con lo de la foto base. Lo descargado gana.

    En la PC donde se bajó todo, la base es un subconjunto de las descargas y nada cambia. En una PC nueva (instalada
    con los meses de otra), evita pedir otra vez el historial de miles de usuarios y las corridas de cientos de lotes."""
    if not base:
        return
    for u in base.get("revisados", []):
        if u not in revisados:
            revisados.add(u)
            if u in base.get("historial", {}):
                hist[u] = base["historial"][u]
    for lote, m in base.get("montos", {}).items():
        montos.setdefault(lote, m)
    if hproc is not None:
        for pid, h in base.get("historial_procesos", {}).items():
            hproc.setdefault(pid, h)


def tomar(cfg: Config, anio: int, mes: int, corte: dt.date | None = None) -> dict:
    """Arma la foto con las descargas más recientes y la guarda. No pide nada al CRM."""
    d = cfg.descargas
    lista, c_lista = fuentes.lista_usuarios(d)
    hora_lista = fecha(fuentes.fecha_descarga(c_lista))
    hist, revisados = fuentes.historial_usuarios(d, hasta=hora_lista)
    procs, dias = fuentes.procesos(d)
    fuera, falta = fuentes.migracion(d, procs)
    montos = fuentes.montos(d, cfg.pdftotext)
    hproc = fuentes.historial_procesos(d)
    completar_con_base(base_anterior(cfg, (anio, mes)), hist, revisados, montos, hproc)
    foto = {
        "version": VERSION, "reporte": "casas", "anio": anio, "mes": mes,
        "corte": (corte or dt.date.today()).isoformat(), "tomada": dt.datetime.now().isoformat(timespec="seconds"),
        "fuentes": {"usuarios": {"carpeta": str(c_lista), "fecha": fuentes.fecha_descarga(c_lista)},
                    "usuarios_historial": {"carpetas": [str(p) for p in fuentes.carpetas(d / "crm", "usuarios_historial")],
                                           "hasta": hora_lista.isoformat() if hora_lista else None},
                    **{k: {"carpeta": str(v), "fecha": fuentes.fecha_descarga(v)} for k, v in dias.items()}},
        "usuarios": lista, "historial": hist, "revisados": sorted(revisados),
        "procesos": procs, "clientes": fuentes.clientes(dias),
        "montos": montos,
        "historial_procesos": hproc,
        "migracion": {"fuera": sorted(fuera), "falta_historial": falta},
    }
    guardar(cfg, foto)
    return cargar(cfg, anio, mes)


def guardar(cfg: Config, foto: dict) -> Path:
    p = ruta(cfg, foto["anio"], foto["mes"])
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(".tmp")
    with gzip.open(tmp, "wt", encoding="utf-8") as f:
        json.dump(foto, f, ensure_ascii=False, default=str)
    tmp.replace(p)
    return p


def cargar(cfg: Config, anio: int, mes: int) -> dict:
    """Lee la foto y regresa las fechas a su tipo (datetime/date)."""
    p = ruta(cfg, anio, mes)
    if not p.is_file():
        raise FileNotFoundError(f"El mes {anio}-{mes:02d} no tiene foto todavía: hay que generarlo primero.")
    with gzip.open(p, "rt", encoding="utf-8") as f:
        foto = json.load(f)
    for u in foto["usuarios"].values():
        u["alta"] = fecha(u.get("alta"))
    for cambios in foto["historial"].values():
        for c in cambios:
            c["fecha"] = fecha(c.get("fecha"))
    for pr in foto["procesos"].values():
        for k in ("fecha_apartado", "fecha_cancelacion"):
            pr[k] = fuentes.dia(pr.get(k)) if pr.get(k) else None
    foto["revisados"] = set(foto.get("revisados", []))
    foto.setdefault("historial_procesos", {})
    foto["migracion"]["fuera"] = set(foto["migracion"].get("fuera", []))
    foto["corte"] = dt.date.fromisoformat(foto["corte"])
    return foto


def resumen(foto: dict) -> dict:
    """Para mostrar: de qué descargas salió (sin datos personales)."""
    return {"tomada": foto.get("tomada"), "corte": str(foto.get("corte")),
            "usuarios": len(foto["usuarios"]), "con_historial": len(foto["historial"]),
            "procesos": len(foto["procesos"]), "lotes_con_monto": len(foto["montos"]),
            "fuentes": {k: v.get("fecha") or v.get("hasta") for k, v in foto["fuentes"].items()}}
