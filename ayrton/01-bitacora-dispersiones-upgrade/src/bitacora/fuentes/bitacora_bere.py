"""La bitácora de Bere (Excel descargado de "DISPERSIONES REESTRUCTURA 2026").

De ahí salen: la asignación (columna AD), sus comentarios previos (AB–AS), el bloque de
indicaciones por lote de las filas 1–7 y el DIRECTORIO GERENTES.
"""

from __future__ import annotations

import calendar
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .base import LOTE_RE, norm

MESES = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6, "JULIO": 7, "AGOSTO": 8,
         "SEPTIEMBRE": 9, "SEPTEIMBRE": 9, "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12}
_HOJA_DIA = re.compile(r"^(\d{1,2}) (" + "|".join(MESES) + r") (\d{4})$")


@dataclass
class Bitacora:
    hoja: str
    encabezado: dict[str, str]                    # columna -> título (fila de encabezados)
    filas: dict[str, dict] = field(default_factory=dict)       # id de lote -> {columna: valor, "_fila": n}
    indicaciones: dict[str, str] = field(default_factory=dict) # lote -> texto de indicación
    cabecera: list[list] = field(default_factory=list)         # filas 1–7 tal cual (indicaciones y leyenda)
    # Pestaña hecha por el motor: id de lote -> lo que escribió en COMENTARIO ({etiqueta, fijado}), de su columna
    # oculta ETIQUETA MOTOR. None = la pestaña no la hizo el motor (o es de antes de esa columna).
    escritos: dict[str, dict | None] | None = None


@dataclass(frozen=True)
class Puesto:
    """Un periodo de una persona en el DIRECTORIO GERENTES."""
    sede: str
    nombre: str          # normalizado
    nombre_original: str
    puesto: str          # GERENTE | SUBDIRECTOR
    inicio: date
    fin: date


def nombre_hoja(d: date) -> str:
    """Nombre de la pestaña del día como lo escribe Bere: «25 NOVIEMBRE 2026»."""
    mes = next(m for m, n in MESES.items() if n == d.month and m != "SEPTEIMBRE")
    return f"{d.day:02d} {mes} {d.year}"


def hoja_mas_reciente(nombres: list[str]) -> str:
    def clave(n: str) -> tuple[int, int, int]:
        d, m, a = _HOJA_DIA.match(n).groups()
        return int(a), MESES[m], int(d)
    return max((n for n in nombres if _HOJA_DIA.match(n)), key=clave)


def leer(archivo: Path, hoja: str | None = None) -> tuple[Bitacora, list[Puesto]]:
    """Desde un .xlsx descargado."""
    wb = load_workbook(archivo, read_only=True, data_only=True)
    try:
        hoja = hoja or hoja_mas_reciente(wb.sheetnames)
        return (_leer_dia(wb[hoja].iter_rows(values_only=True), hoja),
                _leer_directorio(wb["DIRECTORIO GERENTES"].iter_rows(values_only=True)))
    finally:
        wb.close()


def leer_google(cliente, sheet_id: str, hoja: str | None = None) -> tuple[Bitacora, list[Puesto]]:
    """Desde el Google Sheet real, en vivo (cliente de solo lectura). Valores sin formato,
    fechas como número de serie: igual que el .xlsx."""
    sh = cliente.open_by_key(sheet_id)
    hoja = hoja or hoja_mas_reciente([w.title for w in sh.worksheets()])
    crudo = dict(value_render_option="UNFORMATTED_VALUE", date_time_render_option="SERIAL_NUMBER")
    return (_leer_dia(sh.worksheet(hoja).get_values(**crudo), hoja),
            _leer_directorio(sh.worksheet("DIRECTORIO GERENTES").get_values(**crudo)))


# Columnas que inserta el motor en SU pestaña del día (salidas.dia.INSERCIONES + la nota del motor). Al leer una
# pestaña hecha por el motor se quitan, y queda en las coordenadas de Bere: su nota (OBSERVACIONES BERE) vuelve a AC.
COLUMNAS_DEL_MOTOR = ("ALERTA SISTEMAS", "OBSERVACIONES MOTOR")
# ESTADO (desde el 27-nov) también es del motor, pero no sirve para reconocer su pestaña: la del 26-nov no la tiene.
TITULO_ESTADO = "ESTADO"

# «Foto» de lo que el motor escribió en COMENTARIO, en una columna OCULTA al final de su pestaña (25-nov). Vive en el
# libro (no en un archivo de una PC): cualquier PC que corra el motor sabe qué cambió Bere comparando contra ella.
TITULO_FOTO = "ETIQUETA MOTOR"
_FIJADO = "FIJADO BERE: "


def texto_foto(etiqueta: str, fijado: bool) -> str:
    return (_FIJADO if fijado else "") + (etiqueta or "REVISAR")


def leer_foto(texto) -> dict | None:
    t = str(texto or "").strip()
    if not t:
        return None
    et = t.removeprefix(_FIJADO)
    return {"etiqueta": "" if et == "REVISAR" else et, "fijado": t.startswith(_FIJADO)}


def _encabezado(filas) -> list[str] | None:
    enc = next((f for f in filas if f and str(f[0]).strip() == "PROYECTO"), None)
    return [str(v or "").strip().upper() for v in enc] if enc else None


def es_del_motor(titulos) -> bool:
    """¿La pestaña ya trae las columnas que inserta el motor? (entonces al duplicarla NO se vuelven a insertar)."""
    t = {str(x).strip().upper() for x in titulos}
    return all(c in t for c in COLUMNAS_DEL_MOTOR)


def a_coordenadas_de_bere(filas) -> list[list]:
    """Si la pestaña la hizo el motor (encabezados con ALERTA SISTEMAS y OBSERVACIONES MOTOR), quita esas columnas,
    ESTADO y la ETIQUETA MOTOR de TODAS las filas (también las 1–7); si no, la deja igual."""
    filas = [list(f) for f in filas]
    titulos = _encabezado(filas)
    if not titulos:
        return filas
    quitar = {i for i, t in enumerate(titulos) if t in COLUMNAS_DEL_MOTOR}
    if len(quitar) != len(COLUMNAS_DEL_MOTOR):
        return filas
    quitar |= {i for i, t in enumerate(titulos) if t in (TITULO_FOTO, TITULO_ESTADO)}
    return [[v for i, v in enumerate(f) if i not in quitar] for f in filas]


def _leer_dia(filas, hoja: str) -> Bitacora:
    b = Bitacora(hoja=hoja, encabezado={})
    originales = [list(f) for f in filas]
    titulos = _encabezado(originales) or []
    i_foto = titulos.index(TITULO_FOTO) if TITULO_FOTO in titulos else None
    if i_foto is not None:
        b.escritos = {}
    for n, valores in enumerate(a_coordenadas_de_bere(originales), start=1):
        if n <= 7:
            b.cabecera.append(["" if v is None else v for v in list(valores)[:46]])
        fila = {get_column_letter(i + 1): v for i, v in enumerate(valores) if v not in (None, "")}
        if not fila:
            continue
        if n <= 7:  # bloque de indicaciones: lote en una columna, instrucción en la siguiente
            for i, v in enumerate(valores):
                for lote in LOTE_RE.findall(str(v or "")):
                    siguiente = valores[i + 1] if i + 1 < len(valores) else ""
                    b.indicaciones[lote] = str(siguiente or "").strip()
            continue
        if fila.get("A") == "PROYECTO":
            b.encabezado = {k: str(v).strip() for k, v in fila.items()}
            continue
        id_lote = re.match(r"\d+", str(fila.get("E", "")))
        if id_lote:
            fila["_fila"] = n
            b.filas[id_lote.group()] = fila
            if i_foto is not None:
                o = originales[n - 1]
                b.escritos[id_lote.group()] = leer_foto(o[i_foto] if len(o) > i_foto else "")
    return b


_FECHA_DIR = re.compile(r"(?:(\d{1,2})\s+(?:DE\s+)?)?(" + "|".join(MESES) + r")(?:\s+(?:DE\s+)?(\d{4}))?")


def _fecha(dia: int, mes: int, anio: int) -> date:
    return date(anio, mes, min(dia, calendar.monthrange(anio, mes)[1]))


def _leer_directorio(filas) -> list[Puesto]:
    """Interpreta textos como 'INICIO 9 DE MARZO DE 2024 AL 2 DE JUNIO DE 2024' o '... A LA FECHA'.
    Corrige erratas de año (fin antes que inicio) restando un año al inicio."""
    out, sede = [], ""
    for i, valores in enumerate(filas):
        if i == 0:
            continue
        a, b, c, d, e = (list(valores) + [None] * 5)[:5]
        sede = b or sede
        if str(d or "").strip() not in ("GERENTE", "SUBDIRECTOR") or not e:
            continue
        texto = norm(re.sub(r"\(.*?\)", "", str(e)))
        partes = [[int(x[0] or 1), MESES[x[1]], int(x[2]) if x[2] else None] for x in _FECHA_DIR.findall(texto)]
        if not partes:
            continue
        for k, p in enumerate(partes):  # año faltante: el del vecino
            if p[2] is None:
                p[2] = (partes[k + 1][2] if k + 1 < len(partes) else None) or (partes[k - 1][2] if k else None) or 2026
        inicio = _fecha(*partes[0])
        fin = _fecha(*partes[1]) if len(partes) > 1 else date(2099, 12, 31)
        if re.search(r"A (LA )?FECHA", texto):
            fin = date(2099, 12, 31)
        if fin < inicio:
            inicio = inicio.replace(year=inicio.year - 1)
        out.append(Puesto(sede=str(sede), nombre=norm(c), nombre_original=str(c).strip(), puesto=str(d).strip(), inicio=inicio, fin=fin))
    return out
