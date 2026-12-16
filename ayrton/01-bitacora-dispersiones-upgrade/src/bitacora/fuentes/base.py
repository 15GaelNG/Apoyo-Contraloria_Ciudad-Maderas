"""Utilidades comunes a todas las fuentes (adaptadores).

Cada fuente es un módulo de `bitacora.fuentes` con:
    SISTEMA, CARPETA  -> dónde vive su descarga: <descargas>/<SISTEMA>/<CARPETA>/<AAAA-MM-DD>/
    TERMINADA         -> archivo que existe solo cuando la descarga terminó
    leer(carpeta)     -> dict[lote, datos]  (sin interpretar reglas de negocio)
    lotes_en(carpeta) -> (opcional) qué lotes trae ese día, sin leerlo completo

Una fuente que puede venir de VARIOS sistemas (p. ej. estados de cuenta: Neodata o GPH) declara en su lugar
    ORIGENES          -> list[Origen]; todos entregan el MISMO esquema de datos
y la lectura toma, de cada lote, la descarga más reciente de cualquiera de ellos (`leer_varias`).
"""

from __future__ import annotations

import json
import re
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path
from dataclasses import dataclass
from typing import Any, Callable, Iterator

from openpyxl import load_workbook


@dataclass(frozen=True)
class Origen:
    """De dónde sale una fuente en un sistema: <descargas>/<sistema>/<carpeta>/<día>/, terminada cuando existe
    `terminada`. `leer` entrega el esquema de la fuente; `listar` (opcional) dice qué lotes trae un día."""
    sistema: str
    carpeta: str
    terminada: str
    leer: Callable[[Path], dict]
    listar: Callable[[Path], set[str]] | None = None

    def lotes(self, carpeta: Path) -> set[str]:
        if self.listar is not None:
            return set(self.listar(carpeta))
        archivo = carpeta / "filas.jsonl"
        return {str(o.get("LOTE")) for o in jsonl(archivo) if o.get("LOTE")} if archivo.is_file() else set()

    def dias(self, descargas: Path) -> list[Path]:
        return carpetas_dia(descargas, self.sistema, self.carpeta, self.terminada)


def origenes(modulo) -> list[Origen]:
    """Los orígenes de una fuente: `ORIGENES` si los declara; si no, el único que describen SISTEMA/CARPETA/…"""
    if hasattr(modulo, "ORIGENES"):
        return list(modulo.ORIGENES)
    return [Origen(modulo.SISTEMA, modulo.CARPETA, modulo.TERMINADA, modulo.leer, getattr(modulo, "lotes_en", None))]


def ultima_carpeta(descargas: Path, sistema: str, carpeta: str, terminada: str) -> Path | None:
    """Carpeta de fecha más reciente cuya descarga ya terminó (tiene el archivo `terminada`)."""
    base = descargas / sistema / carpeta
    if not base.is_dir():
        return None
    def lista(p: Path) -> bool:
        f = p / terminada
        return p.is_dir() and bool(re.fullmatch(r"\d{4}-\d\d-\d\d", p.name)) and f.exists() and f.stat().st_size > 0

    fechas = sorted(p for p in base.iterdir() if lista(p))
    return fechas[-1] if fechas else None


def carpetas_dia(descargas: Path, sistema: str, carpeta: str, terminada: str) -> list[Path]:
    """Carpetas de día terminadas, de la más reciente a la más vieja."""
    base = descargas / sistema / carpeta
    if not base.is_dir():
        return []
    return sorted((p for p in base.iterdir()
                   if p.is_dir() and re.fullmatch(r"\d{4}-\d\d-\d\d", p.name)
                   and (p / terminada).is_file() and (p / terminada).stat().st_size > 0), reverse=True)


def lotes_en(modulo, carpeta: Path) -> set[str]:
    """Qué lotes trae la descarga de un día de una fuente de un solo origen."""
    return origenes(modulo)[0].lotes(carpeta)


def _dias_por_origen(descargas: Path, modulo, preferido: str | None) -> list[tuple[Path, Origen]]:
    """(carpeta de día, origen) de todos los orígenes, del día más reciente al más viejo; en empate de día va
    primero el sistema `preferido` y después el orden en que la fuente declara sus orígenes."""
    orig = origenes(modulo)
    rango = {o.sistema: (0 if o.sistema == preferido else 1, i) for i, o in enumerate(orig)}
    pares = [(c, o) for o in orig for c in o.dias(descargas)]
    pares.sort(key=lambda t: rango[t[1].sistema])         # estable: primero el desempate…
    pares.sort(key=lambda t: t[0].name, reverse=True)      # …luego el día, del más reciente al más viejo
    return pares


def fechas_por_lote(descargas: Path, modulo, preferido: str | None = None) -> dict[str, str]:
    """lote -> día de su descarga más reciente, en cualquiera de los orígenes de la fuente."""
    out: dict[str, str] = {}
    for carpeta, o in _dias_por_origen(descargas, modulo, preferido):
        for lote in o.lotes(carpeta):
            out.setdefault(lote, carpeta.name)
    return out


def leer_varias(descargas: Path, modulo, dias: int = 21, preferido: str | None = None,
                origen: dict[str, str] | None = None) -> tuple[dict, dict[str, str]]:
    """Junta las descargas de los últimos `dias` días: de cada lote, la MÁS RECIENTE.

    La corrida diaria solo baja los lotes que cambiaron (bitacora.incremental); el resto se toma de días
    anteriores. Si la fuente tiene varios orígenes, compiten todos por fecha; en empate gana `preferido`.
    Devuelve (lote -> datos, como `leer`) y (lote -> día de donde salió). Si se pasa `origen`, ahí se anota
    lote -> sistema."""
    out: dict = {}
    fechas: dict[str, str] = {}
    pares = _dias_por_origen(descargas, modulo, preferido)
    vistos = sorted({c.name for c, _ in pares}, reverse=True)[:dias]
    for carpeta, o in pares:
        if carpeta.name not in vistos:
            continue
        for lote, datos in o.leer(carpeta).items():
            if lote not in out:
                out[lote], fechas[lote] = datos, carpeta.name
                if origen is not None:
                    origen[lote] = o.sistema
    return out, fechas


def jsonl(archivo: Path) -> Iterator[dict]:
    with open(archivo, encoding="utf-8") as f:
        for linea in f:
            if linea.strip():
                yield json.loads(linea)


def num(x: Any) -> float:
    """Número tolerante: '1,234.50', '$ 12', None -> float (0 si no se puede)."""
    if isinstance(x, (int, float)):
        return float(x)
    s = re.sub(r"[\s$,]", "", str(x or ""))
    try:
        return float(s)
    except ValueError:
        return 0.0


def norm(texto: Any) -> str:
    """Mayúsculas sin acentos ni signos, espacios simples. Para comparar nombres."""
    s = unicodedata.normalize("NFKD", str(texto or "").upper())
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^A-Z0-9 ]", "", s)
    return re.sub(r"\s+", " ", s).strip()


def a_fecha(valor: Any) -> datetime | None:
    """Fecha de Excel (número de serie o datetime) o texto 'AAAA-MM-DD hh:mm…'."""
    if isinstance(valor, datetime):
        return valor
    if isinstance(valor, date):
        return datetime(valor.year, valor.month, valor.day)
    if isinstance(valor, (int, float)) and 20000 < valor < 80000:
        return datetime(1899, 12, 30) + timedelta(days=float(valor))
    m = re.match(r"(\d{4}-\d\d-\d\d)(?:[ T](\d\d:\d\d(?::\d\d)?)(\.\d+)?)?", str(valor or ""))
    if m:
        f = datetime.fromisoformat(m.group(1) + (" " + m.group(2) if m.group(2) else ""))
        # milisegundos: se redondea al segundo (así lo muestra el reporte con fechas del CRM)
        return f + timedelta(seconds=round(float(m.group(3)))) if m.group(3) else f
    try:  # formato del panel del CRM: "02 May 23"
        return datetime.strptime(str(valor).strip(), "%d %b %y")
    except ValueError:
        return None


def formula_fecha(f: datetime | None, con_hora: bool = False) -> str:
    """Fecha como fórmula de Sheets (no depende del idioma de la hoja)."""
    if not f:
        return ""
    base = f"=DATE({f.year},{f.month},{f.day})"
    return base + (f"+TIME({f.hour},{f.minute},{f.second})" if con_hora else "")


def tabla_xlsx(archivo: Path, hoja: str | None = None) -> list[dict]:
    """Primera fila = encabezados. Devuelve una lista de dicts encabezado -> valor."""
    wb = load_workbook(archivo, read_only=True, data_only=True)
    try:
        ws = wb[hoja] if hoja else wb.worksheets[0]
        filas = ws.iter_rows(values_only=True)
        encabezado = [str(c) if c is not None else "" for c in next(filas, [])]
        return [dict(zip(encabezado, f)) for f in filas if any(v is not None for v in f)]
    finally:
        wb.close()


LOTE_RE = re.compile(r"[A-Z0-9Ñ]+-[A-Z0-9Ñ]+-[A-Z0-9Ñ]+")   # con Ñ: CHNGTO-VIÑH-148
