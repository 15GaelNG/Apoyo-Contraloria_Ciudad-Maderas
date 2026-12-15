"""Genera los Excel semanales de atrasos de casas (uno por departamento), con el formato de Silvia.

Entrada: las descargas diarias de `dl casas in-process` de la semana (lunes a viernes).
Salida (en ../salidas/SEMANA dd AL dd MMM AA/):
  - ATRASOS CASAS PREMIUM - <DEPTO> - DEL dd AL dd DE MES AAAA.xlsx  → hoja <DEPTO> (detalle) + hoja Tabla (resumen)
  - REVISAR - ESTATUS 2 (PROYECTOS-ADMON) - ....xlsx                → lo que la descarga no permite decidir
  - REVISAR - RECHAZOS - ....xlsx                                    → lotes que rebotaron: Silvia los cuenta a mano

El historial (`dl casas history`) se usa para el estatus 2, el contrato de inicio de obra y los rechazos. Conviene
bajarlo para TODOS los lotes con atraso de la semana.

Uso:
  python generar_atrasos.py                    # semana actual (lunes a viernes)
  python generar_atrasos.py --semana 2026-11-23
  python generar_atrasos.py --archivo a.xlsx --archivo b.xlsx   # descargas puntuales en vez de la carpeta de dl
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
import tomllib
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

AQUI = Path(__file__).resolve().parent
SALIDAS = AQUI.parent / "salidas"
MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE",
         "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]
TITULOS = {"CONTRALORIA": "CONTRALORÍA", "JURIDICO": "JURÍDICO", "ADMINISTRACION": "ADMINISTRACIÓN",
           "PROYECTOS": "PROYECTOS"}

# Estilo tomado del Excel "31 al 04 de septiembre - Contraloría".
AZUL = PatternFill("solid", fgColor="1F2A5C")
AZUL_CLARO = PatternFill("solid", fgColor="DCE6F1")
BLANCO_NEGRITA = Font(name="Franklin Gothic Book", size=9, bold=True, color="FFFFFF")
CUERPO = Font(name="Franklin Gothic Book", size=9)
NEGRITA = Font(name="Calibri", size=11, bold=True)
DELGADA = Side(style="thin", color="A6A6A6")
BORDE = Border(left=DELGADA, right=DELGADA, top=DELGADA, bottom=DELGADA)
CENTRO = Alignment(horizontal="center", vertical="center")
IZQ = Alignment(horizontal="left", vertical="center")
MONEDA = '"$"#,##0.00'

ENCABEZADOS = ["ID LOTE", "LOTE", "PROCESO", "ÚLTIMO", "DEPARTAMENTO", "ESTATUS", "DÍAS DE ATRASO",
               "PUESTO", "USUARIO", "MONTO", "JUSTIFICACIÓN"]
ANCHOS = [9, 18, 28, 11, 15, 10, 9, 13, 32, 11, 38]


def sin_acentos(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn")


def fecha(v) -> dt.date | None:
    if v in (None, "", "None"):
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return dt.datetime.strptime(str(v)[:10], "%Y-%m-%d").date()


@dataclass
class Atraso:
    id_proceso: str
    id_lote: str
    lote: str
    paso: int
    proceso: str
    ultimo: dt.date | None
    dias_habiles: int
    atraso: int
    fila: dict
    vistos: list = field(default_factory=list)
    obra: bool = False          # contrato de inicio de obra: 3 días y solo la Dirección de Titulación


# ─── Lectura ───────────────────────────────────────────────────────────────────────────────────────

def leer_descarga(ruta: Path) -> list[dict]:
    """Filas de una descarga de `dl casas in-process`, una por proceso (las ventas compartidas se repiten)."""
    ws = openpyxl.load_workbook(ruta, read_only=True, data_only=True).active
    filas = ws.iter_rows(values_only=True)
    enc = [str(c) for c in next(filas)]
    for requerida in ("idProceso", "nombreLote", "noPaso", "diasHabiles", "fechaAvance"):
        if requerida not in enc:
            sys.exit(f"{ruta.name}: no es una descarga de `dl casas in-process` (falta la columna {requerida}).")
    vistos, salida = set(), []
    for f in filas:
        d = dict(zip(enc, f))
        if d["idProceso"] in vistos:
            continue
        vistos.add(d["idProceso"])
        salida.append(d)
    return salida


def descargas_de_la_semana(cfg: dict, lunes: dt.date, viernes: dt.date) -> list[tuple[dt.date, Path]]:
    base = Path(cfg["fuente_en_proceso"])
    salida = []
    for carpeta in sorted(base.glob("????-??-??")):
        try:
            dia = dt.date.fromisoformat(carpeta.name)
        except ValueError:
            continue
        archivo = carpeta / "en_proceso.xlsx"
        if lunes <= dia <= viernes and archivo.is_file():
            salida.append((dia, archivo))
    return salida


@dataclass
class Movimiento:
    fecha: dt.datetime
    anterior: str
    nuevo: str
    tipo: str
    area: str
    comentario: str = ""


def _norm(t) -> str:
    return " ".join(sin_acentos(str(t or "")).upper().split())


def leer_historial(cfg: dict) -> dict[str, list[Movimiento]]:
    """Todos los historial.xlsx de `dl casas history` (todas las fechas), sin repetir movimientos, por idProceso."""
    base = Path(cfg["fuente_historial"])
    vistos, por_lote = set(), defaultdict(list)
    for archivo in sorted(base.glob("????-??-??/historial.xlsx")):
        ws = openpyxl.load_workbook(archivo, read_only=True, data_only=True).active
        filas = ws.iter_rows(values_only=True)
        enc = [str(c) for c in next(filas)]
        for f in filas:
            d = dict(zip(enc, f))
            if d.get("idHistorial") in vistos or not d.get("fechaMovimiento"):
                continue
            vistos.add(d.get("idHistorial"))
            areas = re.findall(r"\(([^)]*)\)", str(d.get("nombreUsuario") or ""))
            por_lote[str(d["idProceso"])].append(Movimiento(
                dt.datetime.fromisoformat(str(d["fechaMovimiento"])[:19]), _norm(d.get("procesoAnterior")),
                _norm(d.get("procesoNuevo")), str(d.get("tipoMovimiento")), _norm(areas[-1] if areas else ""),
                _norm(d.get("comentario"))))
    for movs in por_lote.values():
        movs.sort(key=lambda m: m.fecha)
    return por_lote


def dias_habiles(desde: dt.date, hasta: dt.date, festivos: set[dt.date]) -> int:
    """Igual que `diasHabiles` del CRM: días hábiles en (desde, hasta].

    Excepción observada en el CRM (66 de 66 casos, descarga del 27/11/2026): si entra en sábado, el lunes
    tampoco cuenta; si entra en domingo, el lunes sí cuenta.
    """
    if desde.weekday() == 5:
        desde += dt.timedelta(days=2)
    n, d = 0, desde
    while d < hasta:
        d += dt.timedelta(days=1)
        if d.weekday() < 5 and d not in festivos:
            n += 1
    return n


def resolver_estatus2(a: "Atraso", movs: list[Movimiento], cfg: dict, festivos: set[dt.date]) -> list[dict] | None:
    """Reparte el estatus 2 entre Administración y Proyectos con el historial. None = no se pudo."""
    paso2 = _norm(cfg["tiempos"]["2"]["nombre"])
    corte = max(a.vistos)  # el día de la descarga en que se vio el atraso
    movs = [m for m in movs if m.fecha.date() <= corte]
    entradas = [m for m in movs if m.nuevo == paso2 and m.anterior != paso2]
    if not entradas:
        return None
    t0 = entradas[-1]
    despues = [m for m in movs if m.fecha > t0.fecha]
    admon = next((m for m in despues if "ADMINISTRACION" in m.area), None)
    e2, salida = cfg["estatus2"], []
    fin_admon = admon.fecha.date() if admon else corte
    salida.append({"area": "ADMINISTRACION", "desde": t0.fecha.date(), "plazo": e2["dias_admon"],
                   "dias": dias_habiles(t0.fecha.date(), fin_admon, festivos), "pendiente": admon is None})
    if admon:
        proy = next((m for m in despues if "PROYECTOS" in m.area and m.fecha >= admon.fecha), None)
        fin = proy.fecha.date() if proy else corte
        # topografico: 1 = SÍ (10 días), 2 = NO, 0 = sin especificar (columna "ESTUDIO TOPOGRÁFICO" del CRM)
        plazo = e2.get("dias_proyectos_topografico", 10) if str(a.fila.get("topografico")).strip() == "1" else e2["dias_proyectos"]
        salida.append({"area": "PROYECTOS", "desde": admon.fecha.date(), "plazo": plazo,
                       "dias": dias_habiles(admon.fecha.date(), fin, festivos), "pendiente": proy is None})
    return salida


CONTRATO_OBRA = re.compile(r"CONTRATO (FISICO )?DE (INICIO DE )?OBRA")


def es_contrato_obra(a: "Atraso", movs: list[Movimiento]) -> bool:
    """¿El lote entró al estatus 5 con un comentario de contrato de inicio de obra? (p. ej. "CONTRATO DE OBRA, FÍSICO")."""
    est = _norm(a.proceso)
    return any(m.nuevo == est and m.anterior != est and CONTRATO_OBRA.search(m.comentario) for m in movs
               if m.fecha.date() <= max(a.vistos))


TIPOS = {"0": "avance", "1": "rechazo", "2": "corrección"}


def rechazos(a: "Atraso", movs: list[Movimiento], cfg: dict, festivos: set[dt.date]) -> dict | None:
    """Si el lote tuvo rechazo o corrección (tipo 1/2) en su estatus en los últimos días, sus movimientos y tramos.

    El CRM reinicia el conteo cada vez que el lote regresa; Silvia lo revisa a mano. "dias_tramos" suma los días
    hábiles de cada estancia en el estatus dentro de la ventana, como referencia.
    """
    est, corte = _norm(a.proceso), max(a.vistos)
    desde = corte - dt.timedelta(days=cfg.get("rechazos", {}).get("ventana_dias", 30))
    toca = [m for m in movs if desde <= m.fecha.date() <= corte and m.nuevo and m.nuevo != m.anterior
            and est in (m.anterior, m.nuevo)]
    if not any(m.tipo in ("1", "2") for m in toca):
        return None
    eventos, total, entra = [], 0, None
    for m in toca:
        if m.nuevo == est:
            entra = m
            eventos.append(f"{m.fecha:%d/%m %H:%M} entra ({TIPOS.get(m.tipo, m.tipo)}) desde {m.anterior}")
        else:
            inicio = entra.fecha.date() if entra else desde
            dias = dias_habiles(inicio, m.fecha.date(), festivos)
            total += dias
            eventos.append(f"{m.fecha:%d/%m %H:%M} sale ({TIPOS.get(m.tipo, m.tipo)}) a {m.nuevo} · {dias} d")
            entra = None
    if entra:
        total += dias_habiles(entra.fecha.date(), corte, festivos)
    return {"eventos": eventos, "dias_tramos": total}


# ─── Cálculo ───────────────────────────────────────────────────────────────────────────────────────

def detectar(descargas: list[tuple[dt.date, list[dict]]], cfg: dict):
    """Atrasos por (proceso, paso), acumulando la semana: un lote que sale varios días se queda con el máximo."""
    tiempos = {int(k): v for k, v in cfg["tiempos"].items()}
    atrasos: dict[tuple[str, int], Atraso] = {}
    for dia, filas in descargas:
        for f in filas:
            try:
                paso, dias = int(f["noPaso"]), int(f["diasHabiles"])
            except (TypeError, ValueError):
                continue  # p. ej. paso 11 / sin nombre de proceso
            regla = tiempos.get(paso)
            if not regla or not regla["area"]:
                continue
            atraso = dias - regla["dias"]
            if atraso <= 0:
                continue
            clave = (str(f["idProceso"]), paso)
            a = atrasos.get(clave)
            if a is None or atraso > a.atraso:
                atrasos[clave] = Atraso(str(f["idProceso"]), str(f["idLote"]), str(f["nombreLote"]), paso,
                                        str(f["nombreProceso"]), fecha(f["fechaAvance"]), dias, atraso, f,
                                        a.vistos if a else [])
            atrasos[clave].vistos.append(dia)
    return atrasos


def excluir(atrasos: dict, excluidos: list[dict]) -> tuple[dict, list[dict]]:
    """Quita los lotes excluidos ([[excluidos]] en config.toml; en la micro página, la pestaña «Lotes excluidos»).

    Cada uno: lote, estatus ("" = todos), motivo, desde, hasta ("AAAA-MM-DD"; "" = sin límite). Cuenta el último día
    en que se vio el atraso. Devuelve (atrasos que quedan, [{lote, proceso, motivo}]).
    """
    lista = [e for e in (excluidos or []) if str(e.get("lote", "")).strip()]
    if not lista:
        return atrasos, []
    quedan, fuera = {}, []
    for clave, a in atrasos.items():
        visto = max(a.vistos) if a.vistos else None
        def aplica(e):
            if _norm(e.get("lote")) != _norm(a.lote):
                return False
            if str(e.get("estatus", "")).strip() and _norm(e["estatus"]) not in _norm(a.proceso):
                return False
            d, h = fecha(e.get("desde")), fecha(e.get("hasta"))
            return visto is None or ((d is None or visto >= d) and (h is None or visto <= h))
        e = next((x for x in lista if aplica(x)), None)
        if e:
            fuera.append({"lote": a.lote, "proceso": a.proceso, "motivo": str(e.get("motivo", ""))})
        else:
            quedan[clave] = a
    return quedan, fuera


def calcular(atrasos: dict, cfg: dict, historial: dict[str, list[Movimiento]], festivos: set[dt.date]) -> dict:
    """Reparte los atrasos por departamento con las reglas que necesitan historial.

    Devuelve {"por_area": {DEPTO: [Atraso]}, "revisar": [Atraso] (estatus 2 sin historial),
              "rechazos": [(Atraso, area, detalle | None)] (detalle None = sin historial)}.
    """
    tiempos = {int(k): v for k, v in cfg["tiempos"].items()}
    obra = cfg.get("contrato_obra", {})
    por_area: dict[str, list[Atraso]] = defaultdict(list)
    revisar: list[Atraso] = []
    lista_rechazos = []
    for a in atrasos.values():
        area = tiempos[a.paso]["area"]
        movs = historial.get(a.id_proceso)
        if movs is not None:
            r = rechazos(a, movs, cfg, festivos)
            if r:
                lista_rechazos.append((a, area, r))
        else:
            lista_rechazos.append((a, area, None))
        if area != "PROYECTOS/ADMON":
            if a.paso == 5 and movs and es_contrato_obra(a, movs):
                plazo = obra.get("dias", 3)
                if a.dias_habiles <= plazo:
                    continue
                a = Atraso(a.id_proceso, a.id_lote, a.lote, a.paso, a.proceso, a.ultimo, a.dias_habiles,
                           a.dias_habiles - plazo, a.fila, a.vistos, obra=True)
            por_area[area].append(a)
            continue
        e2 = cfg["estatus2"]
        if int(e2.get("simultaneo", 0)) == 1:
            # Simultáneo (manual MC010, decidido el 01/12/2026): Proyectos y Administración tienen el expediente al mismo
            # tiempo y los días no se suman. Solo Proyectos se atrasa, contando desde que el lote entró al estatus 2.
            topo = str(a.fila.get("topografico")).strip() == "1"
            plazo = e2.get("dias_proyectos_topografico", 10) if topo else e2["dias_proyectos"]
            if a.dias_habiles > plazo:
                por_area["PROYECTOS"].append(Atraso(a.id_proceso, a.id_lote, a.lote, a.paso, a.proceso, a.ultimo,
                                                    a.dias_habiles, a.dias_habiles - plazo, a.fila, a.vistos))
            continue
        partes = resolver_estatus2(a, movs, cfg, festivos) if movs else None
        if partes is None:
            revisar.append(a)
            continue
        for p in partes:
            if p["area"] == "ADMINISTRACION" and int(cfg["estatus2"].get("reportar_admon", 1)) == 0:
                continue  # la parte de Administración del estatus 2 no se reporta (01/12/2026)
            if p["dias"] > p["plazo"]:
                por_area[p["area"]].append(Atraso(a.id_proceso, a.id_lote, a.lote, a.paso, a.proceso, p["desde"],
                                                  p["dias"], p["dias"] - p["plazo"], a.fila, a.vistos))
    return {"por_area": por_area, "revisar": revisar, "rechazos": lista_rechazos}


def filas_departamento(depto: str, lista: list[Atraso], cfg: dict) -> list[list]:
    linea, tarifas = cfg["linea"][depto], cfg["tarifas"]
    solo_obra = cfg.get("contrato_obra", {}).get("puestos", ["DIRECTOR"])
    filas = []
    for a in sorted(lista, key=lambda x: (x.paso, -x.atraso, x.lote)):
        for p in linea:
            if a.obra and p["puesto"] not in solo_obra:
                continue
            usuario = p["usuario"]
            if usuario.startswith("@"):
                usuario = str(a.fila.get(usuario[1:]) or "").strip()
                usuario = "" if usuario.upper() in ("SIN ESPECIFICAR", "NONE") else " ".join(usuario.split())
            filas.append([int(a.id_lote) if a.id_lote.isdigit() else a.id_lote, a.lote,
                          sin_acentos(a.proceso).upper(), a.ultimo, depto, "ATRASO", a.atraso,
                          p["puesto"], usuario, tarifas[p["puesto"]] * a.atraso, None])
    return filas


# ─── Escritura ─────────────────────────────────────────────────────────────────────────────────────

def hoja_detalle(ws, titulo: str, filas: list[list], nombre_tabla: str) -> None:
    ws.title = titulo[:31]
    ultima = get_column_letter(len(ENCABEZADOS))
    ws.merge_cells(f"A1:{ultima}1")
    ws["A1"] = titulo
    ws["A1"].font, ws["A1"].fill, ws["A1"].alignment = BLANCO_NEGRITA, AZUL, CENTRO
    for i, (enc, ancho) in enumerate(zip(ENCABEZADOS, ANCHOS), start=1):
        c = ws.cell(2, i, enc)
        c.font, c.fill, c.alignment, c.border = BLANCO_NEGRITA, AZUL, CENTRO, BORDE
        ws.column_dimensions[get_column_letter(i)].width = ancho
    for r, fila in enumerate(filas, start=3):
        for i, v in enumerate(fila, start=1):
            c = ws.cell(r, i, v)
            c.font, c.border = CUERPO, BORDE
            c.alignment = IZQ if i in (3, 9, 11) else CENTRO
        ws.cell(r, 4).number_format = "dd/mm/yyyy"
        ws.cell(r, 10).number_format = MONEDA
    if filas:
        t = Table(displayName=nombre_tabla, ref=f"A2:{ultima}{len(filas) + 2}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
        ws.add_table(t)
    ws.freeze_panes = "A3"


def hoja_tabla(ws, titulo: str, depto: str, lotes: list[str]) -> None:
    """Resumen como la tabla dinámica de Silvia: DEPARTAMENTO → LOTE, recuento distinto de LOTE."""
    ws.title = "Tabla"
    ws.merge_cells("A1:C1")
    ws["A1"] = titulo
    for c in ("A1",):
        ws[c].font, ws[c].fill, ws[c].alignment = BLANCO_NEGRITA, AZUL, CENTRO
    for i, enc in enumerate(["DEPARTAMENTO", "LOTE", "Recuento distinto de LOTE"], start=1):
        c = ws.cell(3, i, enc)
        c.font, c.fill = BLANCO_NEGRITA, AZUL
    for r, lote in enumerate(lotes, start=4):
        if r == 4:
            ws.cell(r, 1, TITULOS.get(depto, depto)).font = NEGRITA
        ws.cell(r, 2, lote)
        ws.cell(r, 3, 1)
        for i in (1, 2, 3):
            ws.cell(r, i).fill = AZUL_CLARO
    tot = 4 + len(lotes)
    ws.cell(tot, 1, "Total general")
    ws.cell(tot, 3, len(lotes))
    for i in (1, 2, 3):
        ws.cell(tot, i).font, ws.cell(tot, i).fill = BLANCO_NEGRITA, AZUL
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 18, 20, 24


def hoja_revisar(ws, lista: list[Atraso], cfg: dict) -> None:
    e2 = cfg["estatus2"]
    enc = ["ID LOTE", "LOTE", "PROCESO", "ÚLTIMO", "DÍAS HÁBILES", f"ATRASO SI ES ADMON (−{e2['dias_admon']})",
           f"ATRASO SI ES PROYECTOS (−{e2['dias_proyectos']})", "topografico (crudo)", "VISTO EN", "NOTA"]
    ws.title = "REVISAR ESTATUS 2"
    for i, h in enumerate(enc, start=1):
        c = ws.cell(1, i, h)
        c.font, c.fill, c.alignment = BLANCO_NEGRITA, AZUL, CENTRO
        ws.column_dimensions[get_column_letter(i)].width = [9, 18, 40, 11, 10, 14, 16, 12, 22, 60][i - 1]
    for r, a in enumerate(sorted(lista, key=lambda x: -x.dias_habiles), start=2):
        proy = a.dias_habiles - e2["dias_proyectos"]
        nota = ("Atraso solo si lo tiene ADMON: revisar en el historial quién lo tiene."
                if proy <= 0 else "Atraso para ADMON o PROYECTOS: revisar en el historial quién lo tiene.")
        vals = [a.id_lote, a.lote, a.proceso, a.ultimo, a.dias_habiles, a.dias_habiles - e2["dias_admon"],
                proy, a.fila.get("topografico"), ", ".join(d.strftime("%d/%m") for d in sorted(set(a.vistos))), nota]
        for i, v in enumerate(vals, start=1):
            c = ws.cell(r, i, v)
            c.font, c.border = CUERPO, BORDE
        ws.cell(r, 4).number_format = "dd/mm/yyyy"
    ws.freeze_panes = "A2"


def hoja_rechazos(ws, lista: list) -> None:
    enc = ["ID LOTE", "LOTE", "PROCESO", "DEPARTAMENTO", "ÚLTIMO", "DÍAS CRM", "DÍAS SUMANDO TRAMOS",
           "VISTO EN", "MOVIMIENTOS (últimos días)", "NOTA"]
    ws.title = "REVISAR RECHAZOS"
    for i, h in enumerate(enc, start=1):
        c = ws.cell(1, i, h)
        c.font, c.fill, c.alignment = BLANCO_NEGRITA, AZUL, CENTRO
        ws.column_dimensions[get_column_letter(i)].width = [9, 18, 40, 16, 11, 9, 12, 18, 90, 50][i - 1]
    orden = sorted(lista, key=lambda x: (x[2] is None, x[1], -x[0].dias_habiles))
    for r, (a, area, det) in enumerate(orden, start=2):
        if det:
            mov, tramos = "\n".join(det["eventos"]), det["dias_tramos"]
            nota = "Rebotó: el CRM reinició el conteo. Revisar a mano cuántos días corresponden."
        else:
            mov, tramos = "", None
            nota = "Sin historial descargado: no se pudo revisar si rebotó."
        vals = [a.id_lote, a.lote, a.proceso, area, a.ultimo, a.dias_habiles, tramos,
                ", ".join(d.strftime("%d/%m") for d in sorted(set(a.vistos))), mov, nota]
        for i, v in enumerate(vals, start=1):
            c = ws.cell(r, i, v)
            c.font, c.border = CUERPO, BORDE
            c.alignment = Alignment(vertical="top", wrap_text=i in (9, 10))
        ws.cell(r, 5).number_format = "dd/mm/yyyy"
    ws.freeze_panes = "A2"


def rango_texto(lunes: dt.date, viernes: dt.date) -> str:
    if lunes.month == viernes.month:
        return f"DEL {lunes.day:02d} AL {viernes.day:02d} DE {MESES[viernes.month - 1]} {viernes.year}"
    return (f"DEL {lunes.day:02d} DE {MESES[lunes.month - 1]} AL {viernes.day:02d} DE "
            f"{MESES[viernes.month - 1]} {viernes.year}")


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--semana", type=dt.date.fromisoformat, default=dt.date.today(),
                    help="Cualquier día de la semana a reportar (AAAA-MM-DD). Por defecto, hoy.")
    ap.add_argument("--archivo", type=Path, action="append",
                    help="Descarga(s) de `dl casas in-process` a usar en vez de la carpeta de dl.")
    ap.add_argument("--config", type=Path, default=AQUI / "config.toml")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")  # la consola de Windows usa cp1252

    cfg = tomllib.loads(args.config.read_text(encoding="utf-8"))
    lunes = args.semana - dt.timedelta(days=args.semana.weekday())
    viernes = lunes + dt.timedelta(days=4)
    if args.archivo:
        fuentes = [(dt.date.fromtimestamp(p.stat().st_mtime), p) for p in args.archivo]
    else:
        fuentes = descargas_de_la_semana(cfg, lunes, viernes)
    if not fuentes:
        sys.exit(f"No hay descargas de `dl casas in-process` entre {lunes} y {viernes}.")

    descargas = [(dia, leer_descarga(p)) for dia, p in fuentes]
    atrasos, fuera = excluir(detectar(descargas, cfg), cfg.get("excluidos", []))
    if fuera:
        print(f"  Excluidos ({len(fuera)}): " + ", ".join(sorted({x['lote'] for x in fuera})))

    festivos = {dt.date.fromisoformat(f) for f in cfg.get("festivos", [])}
    historial = leer_historial(cfg)

    # Control: los días hábiles del CRM contra los que contamos nosotros (desde fechaAvance hasta la descarga).
    distintos = [a for a in atrasos.values() if a.ultimo and
                 dias_habiles(a.ultimo, max(a.vistos), festivos) != a.dias_habiles]
    if distintos:
        print(f"  Aviso: en {len(distintos)} lotes el conteo de días hábiles no coincide con el del CRM:",
              ", ".join(f"{a.lote} (CRM {a.dias_habiles} vs {dias_habiles(a.ultimo, max(a.vistos), festivos)})"
                        for a in distintos[:8]))

    r = calcular(atrasos, cfg, historial, festivos)
    por_area, revisar = r["por_area"], r["revisar"]

    rango = rango_texto(lunes, viernes)
    carpeta = SALIDAS / f"SEMANA {lunes.day:02d} AL {viernes.day:02d} {MESES[viernes.month - 1][:3]} {viernes:%y}"
    carpeta.mkdir(parents=True, exist_ok=True)

    print(f"Semana {lunes:%d/%m/%Y} – {viernes:%d/%m/%Y} · descargas usadas: "
          + ", ".join(f"{d:%d/%m}" for d, _ in fuentes))
    for depto in ("CONTRALORIA", "JURIDICO", "ADMINISTRACION", "PROYECTOS"):
        lista = por_area.get(depto, [])
        filas = filas_departamento(depto, lista, cfg)
        wb = openpyxl.Workbook()
        hoja_detalle(wb.active, TITULOS[depto], filas, f"Atrasos{depto.title()}")
        hoja_tabla(wb.create_sheet(), TITULOS[depto], depto, sorted({a.lote for a in lista}))
        ruta = carpeta / f"ATRASOS CASAS PREMIUM - {TITULOS[depto]} - {rango}.xlsx"
        wb.save(ruta)
        total = sum(f[9] for f in filas)
        print(f"  {TITULOS[depto]:<15} {len(lista):>3} lotes · {len(filas):>3} filas · ${total:,.2f} → {ruta.name}")

    ruta = carpeta / f"REVISAR - ESTATUS 2 (PROYECTOS-ADMON) - {rango}.xlsx"
    if revisar:
        wb = openpyxl.Workbook()
        hoja_revisar(wb.active, revisar, cfg)
        wb.save(ruta)
        print(f"  {'REVISAR est. 2':<15} {len(revisar):>3} lotes sin historial (falta `dl casas history`) → {ruta.name}")
    else:
        ruta.unlink(missing_ok=True)
        print("  Estatus 2: todos resueltos con el historial.")

    ruta = carpeta / f"REVISAR - RECHAZOS - {rango}.xlsx"
    if r["rechazos"]:
        wb = openpyxl.Workbook()
        hoja_rechazos(wb.active, r["rechazos"])
        wb.save(ruta)
        sin = sum(1 for x in r["rechazos"] if x[2] is None)
        print(f"  {'REVISAR rech.':<15} {len(r['rechazos']) - sin:>3} lotes rebotaron"
              + (f" · {sin} sin historial (baja `dl casas history`)" if sin else "") + f" → {ruta.name}")
    else:
        ruta.unlink(missing_ok=True)
    obras = [a.lote for l in por_area.values() for a in l if a.obra]
    if obras:
        print(f"  Contrato de inicio de obra (3 días, solo la DA): {', '.join(obras)}")
    print(f"Carpeta: {carpeta}")


if __name__ == "__main__":
    main()
