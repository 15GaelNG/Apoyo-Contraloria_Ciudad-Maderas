"""Lectura de las descargas crudas de `dl` (CRM Terrenos y CRM Casas), con lista blanca de columnas.

Es lo ÚNICO que toca las carpetas del Downloader. `eficiencia.foto` lo usa el día del cierre para congelar todo lo
que el reporte necesita; después el motor trabaja solo con la foto.

  crm/usuarios/<día>/usuarios.xlsx                   `dl crm users`          (trae CURP/RFC/CLABE: aquí se descartan)
  crm/usuarios_historial/<día>/filas.jsonl           `dl crm user-history`   (se juntan todas las carpetas)
  casas/{en_proceso,finalizados,cancelados}/<día>/   `dl casas in-process|finished|cancelled`
  casas/historial/…                                  `dl casas history` (solo para la regla de la migración 21/03/2026)
  casas/archivos/…/<LOTE>/                           `dl casas files` (corridas y órdenes de compra)
"""
from __future__ import annotations

import datetime as dt
import json
from pathlib import Path

import openpyxl

from . import corridas, ordenes
from .usuarios import CAMPOS_HIST, CAMPOS_LISTA, fecha, norm

REPORTES = {"en_proceso": "en_proceso.xlsx", "finalizados": "finalizados.xlsx", "cancelados": "cancelados.xlsx"}
CAMPOS_PROCESO = ("idProceso", "idLote", "nombreLote", "condominio", "proyecto", "idCliente", "idAsesor", "idCoordinador",
                  "idGerente", "idSubdirector", "idRegional", "sedeGerencia", "fechaApartado", "nombreProceso", "noPaso",
                  "supC", "venta_compartida", "casa", "contrato", "tipoContrato", "porcentajeEnganche", "finalizado",
                  "esLineaCompartida", "fechaCancelacion")
LINEA = ("idAsesor", "idCoordinador", "idGerente", "idSubdirector", "idRegional")
MIGRACION = dt.date(2026, 3, 21)


def dia(v) -> dt.date | None:
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    try:
        return dt.date.fromisoformat(str(v)[:10].replace("/", "-"))
    except ValueError:
        return None


def carpetas(raiz: Path, sub: str, archivo: str | None = None) -> list[Path]:
    base = raiz / sub
    if not base.is_dir():
        return []
    return sorted(p for p in base.iterdir() if p.is_dir() and (archivo is None or (p / archivo).exists()))


def ultima(raiz: Path, sub: str, archivo: str) -> Path:
    ds = carpetas(raiz, sub, archivo)
    if not ds:
        raise FileNotFoundError(f"No hay descargas en {raiz / sub}")
    return ds[-1]


def fecha_descarga(carpeta: Path) -> str:
    """Cuándo se bajó (del manifiesto de dl; si no hay, la fecha de la carpeta)."""
    m = carpeta / "manifiesto.json"
    if m.is_file():
        try:
            return str(json.loads(m.read_text(encoding="utf-8"))["ultima"]["fecha"])
        except (KeyError, ValueError, TypeError):
            pass
    return carpeta.name


# ---------- usuarios ----------
def lista_usuarios(descargas: Path, carpeta: Path | None = None) -> tuple[dict[str, dict], Path]:
    carpeta = carpeta or ultima(descargas / "crm", "usuarios", "usuarios.xlsx")
    ws = openpyxl.load_workbook(carpeta / "usuarios.xlsx", read_only=True).active
    filas = ws.iter_rows(values_only=True)
    enc = list(next(filas))
    idx = {c: enc.index(c) for c in CAMPOS_LISTA if c in enc}
    lista = {}
    for r in filas:
        u = {c: (None if r[i] is None else str(r[i]).strip()) for c, i in idx.items()}
        u["lider"] = u.pop("id_lider", None)
        u["alta"] = fecha(u.pop("fecha_creacion", None))
        lista[u["id_usuario"]] = u
    return lista, carpeta


def historial_usuarios(descargas: Path, hasta: dt.datetime | None = None) -> tuple[dict[str, list[dict]], set[str]]:
    """Cambios útiles por usuario de TODAS las carpetas (sin repetir, del más viejo al más nuevo) y los ids a los que
    ya se les pidió el historial. `hasta`: no se toman cambios posteriores (la foto no debe ver el futuro).

    Se lee filas.jsonl: el .xlsx del día puede quedar incompleto si una corrida posterior con --resume lo reescribe.
    """
    enc = ["id_usuario", "fecha_creacion", "parametro_modificado", "nuevo", "anterior"]
    vistos, por, revisados = set(), {}, set()

    def filas_de(d: Path):
        j = d / "filas.jsonl"
        if j.exists():
            for linea in j.open(encoding="utf-8"):
                r = json.loads(linea)
                yield [r.get(k) for k in enc]
            return
        f = d / "usuarios_historial.xlsx"
        if f.exists():
            filas = openpyxl.load_workbook(f, read_only=True).active.iter_rows(values_only=True)
            e = list(next(filas))
            for r in filas:
                yield [r[e.index(k)] for k in enc]

    for d in carpetas(descargas / "crm", "usuarios_historial"):
        h = d / "hechos.txt"
        if h.exists():
            revisados |= {l.strip() for l in h.read_text(encoding="utf-8").splitlines() if l.strip()}
        for uid, f_, param, nuevo, anterior in filas_de(d):
            campo = CAMPOS_HIST.get(str(param or "").strip())
            if not campo:
                continue
            f_ = fecha(f_)
            if hasta and f_ and f_ > hasta:
                continue
            uid = str(uid).strip()
            clave = (uid, str(f_), campo, str(anterior), str(nuevo))
            if clave in vistos:
                continue
            vistos.add(clave)
            por.setdefault(uid, []).append({"fecha": f_, "campo": campo, "antes": norm(campo, anterior),
                                            "despues": norm(campo, nuevo)})
    for cambios in por.values():
        cambios.sort(key=lambda c: c["fecha"] or dt.datetime.min)
    return por, revisados


# ---------- ventas ----------
def procesos(descargas: Path, dias: dict[str, Path] | None = None) -> tuple[dict[str, dict], dict[str, Path]]:
    """{idProceso: proceso} con `lineas` (una por asesor: las compartidas traen 2 a 4) y las carpetas usadas.

    En proceso y finalizados traen las líneas extra de las ventas compartidas con esLineaCompartida = 1. Cancelados no
    las trae: ahí cada venta lleva solo su línea principal.
    """
    dias = dict(dias or {})
    out, extras = {}, {}
    for fuente, archivo in REPORTES.items():
        d = dias.get(fuente) or ultima(descargas / "casas", fuente, archivo)
        dias[fuente] = d
        ws = openpyxl.load_workbook(d / archivo, read_only=True).active
        filas = ws.iter_rows(values_only=True)
        enc = list(next(filas))
        idx = {c: enc.index(c) for c in CAMPOS_PROCESO if c in enc}
        for r in filas:
            p = {c: r[i] for c, i in idx.items()}
            p["fuente"] = fuente
            p["fecha_apartado"] = dia(p.get("fechaApartado"))
            p["fecha_cancelacion"] = dia(p.get("fechaCancelacion"))
            linea = {k: p.get(k) for k in LINEA}
            i = str(p["idProceso"])
            if str(p.get("esLineaCompartida")) == "1":
                if i in out and out[i]["fuente"] == fuente:
                    out[i]["lineas"].append(linea)
                else:
                    extras.setdefault((fuente, i), []).append(linea)
                continue
            if i not in out:
                p["lineas"] = [linea] + extras.pop((fuente, i), [])
                out[i] = p
    return out, dias


def clientes(dias: dict[str, Path]) -> dict[str, str]:
    """idProceso → nombre del cliente (va en la columna CLIENTE del reporte; nunca se imprime)."""
    out = {}
    for sub in ("cancelados", "finalizados", "en_proceso"):
        d = dias.get(sub)
        if not d:
            continue
        for f in d.glob("*.jsonl"):
            for linea in f.open(encoding="utf-8"):
                r = json.loads(linea)
                if r.get("idProceso") is not None:
                    out[str(r["idProceso"])] = (r.get("nombreCliente") or "").strip()
    return out


def migracion(descargas: Path, procs: dict[str, dict]) -> tuple[set[str], list[str]]:
    """Regla de la migración (HALLAZGOS §1): el 21/03/2026 TI pasó pre-procesos de 2025 al sistema nuevo con
    fechaApartado = 21/03/2026. No cuentan si su primer movimiento (`dl casas history`) es anterior a 2026 o si su
    historial se pidió y vino vacío. Devuelve (fuera, falta_historial)."""
    ids = {i for i, p in procs.items() if p["fecha_apartado"] == MIGRACION}
    if not ids:
        return set(), []
    primeros: dict[str, dt.date] = {}
    raiz = descargas / "casas" / "historial"
    for f in (raiz.rglob("*.xlsx") if raiz.is_dir() else ()):
        try:
            ws = openpyxl.load_workbook(f, read_only=True).active
        except Exception:
            continue
        filas = ws.iter_rows(values_only=True)
        enc = list(next(filas, []) or [])
        if "idProceso" not in enc or "fechaMovimiento" not in enc:
            continue
        ip, fm = enc.index("idProceso"), enc.index("fechaMovimiento")
        for r in filas:
            i = str(r[ip])
            if i in ids and (fe := dia(r[fm])):
                primeros[i] = min(primeros.get(i, fe), fe)
    bajados = set()
    for h in (raiz.rglob("hechos.txt") if raiz.is_dir() else ()):
        bajados |= {l.strip() for l in h.read_text(encoding="utf-8").splitlines() if l.strip()}
    fuera = {i for i in ids if (i in primeros and primeros[i].year < 2026) or (i not in primeros and i in bajados)}
    falta = sorted(i for i in ids if i not in primeros and i not in bajados)
    return fuera, falta


FINALES = ("ACUSE DE RECIBIDO", "FINALIZADO")


def historial_procesos(descargas: Path) -> dict[str, dict]:
    """Del historial del lote (`dl casas history`, todas las carpetas): por idProceso, los pasos con su fecha y cuándo
    se finalizó (llegó a «Acuse de recibido»). Sirve para saber el estatus y el proceso actual a cualquier fecha.
    Lista blanca: no se leen comentarios ni nombres de usuarios."""
    raiz = descargas / "casas" / "historial"
    por: dict[str, dict] = {}
    for f in (raiz.rglob("filas.jsonl") if raiz.is_dir() else ()):
        for linea in f.open(encoding="utf-8"):
            r = json.loads(linea)
            por.setdefault(str(r.get("idProceso")), {})[str(r.get("idHistorial"))] = (
                fecha(r.get("fechaMovimiento")), (r.get("procesoNuevo") or "").strip())
    out = {}
    for pid, movs in por.items():
        pasos = sorted((m for m in movs.values() if m[0]), key=lambda m: m[0])
        fin = next((t for t, p in pasos if p.upper() in FINALES), None)
        out[pid] = {"pasos": [[t.isoformat(timespec="seconds"), p] for t, p in pasos if p],
                    "fin": fin.isoformat() if fin else None,
                    "ultimo": pasos[-1][0].isoformat(timespec="seconds") if pasos else None}
    return out


def montos(descargas: Path, pdftotext: str = "") -> dict[str, dict]:
    """{nombreLote: monto}: la corrida (del sistema o manual) primero; si el lote no tiene, la orden de compra."""
    carpeta = descargas / "casas" / "archivos"
    out = {l: dict(m, fuente="orden de compra") for l, m in ordenes.cargar(carpeta, pdftotext).items()}
    out.update(corridas.cargar(carpeta))
    return out
