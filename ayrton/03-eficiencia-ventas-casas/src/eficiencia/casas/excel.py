"""Excel del reporte de eficiencia de casas con el formato de Silvia (el de abril 2026 como modelo).

Pestañas: Tablas, BASE, ASESORES, COORDINADORES, GERENTES, SUBDIRECTORES y GLOSARIO, con sus mismas columnas.
- «Tablas» son resúmenes fijos (no dinámicas) con las mismas tablas que las dinámicas de Silvia.
- Las columnas de retroalimentación de Comercialización (COMENTARIOS VENTAS - GLOSARIO, COMENTARIOS DESCRIP,
  ESTATUS FINAL) quedan vacías, como cuando ella lo manda.
- Montos PENDIENTES (venta viva sin corrida, sin orden de compra y sin monto manual): la celda va vacía, en amarillo,
  y OBSERVACIONES dice «PENDIENTE: SIN CORRIDA EN EL CRM». Nunca un 0 silencioso.
"""
from __future__ import annotations

import datetime as dt
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import base as base_mod
from .usuarios import Usuarios

MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE",
         "NOVIEMBRE", "DICIEMBRE"]

NAVY = PatternFill("solid", fgColor="002060")
GRIS = PatternFill("solid", fgColor="D9E1F2")
AMARILLO = PatternFill("solid", fgColor="FFF2CC")
PENDIENTE = "PENDIENTE: SIN CORRIDA EN EL CRM (capturar el monto en el Sheet, pestaña Pendientes)"
MONTOS_PENDIENTES = ("PRECIO/SALDO LOTE", "PRECIO TOTAL", "MONTO COMISIONABLE", "MONTO EN PROCESO", "MONTO CONTRATADO")
BLANCO_B = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
NEGRITA = Font(name="Calibri", size=10, bold=True)
NORMAL = Font(name="Calibri", size=10)
LINEA = Side(style="thin", color="BFBFBF")
CAJA = Border(left=LINEA, right=LINEA, top=LINEA, bottom=LINEA)
DINERO = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-'
FECHA = "dd/mm/yyyy"
FECHA_HORA = "dd/mm/yyyy hh:mm"

BASE_COLS = ["ID ÚNICO (LOTE)", "ID LOTE", "LOTE", "CONDOMINIO", "PROYECTO", "ID CLIENTE", "CLIENTE", "TIPO DE CONTRATO",
             "ID ÚNICO (CLIENTE)", "PRECIO/SALDO LOTE", "ADITIVAS", "PRECIO TOTAL", "# ASESOR", "MONTO COMISIONABLE",
             "FECHA DE APARTADO", "FECHA DE APARTADO (SOLO FECHA)", "ASESOR", "COORDINADOR", "GERENTE", "SUBDIRECTOR",
             "DIRECTOR REGIONAL", "TIPO DE ASESOR", "ESTATUS ASESOR", "SEDE DEL ASESOR", "ID ASESOR", "FECHA DE ALTA EN CRM",
             "FECHA DE ALTA EN CRM (SOLO DÍA)", "PUESTO", "SEDE EXPEDIENTE", "SEDE SUB", "TIPO DE VENTA", "PROCESO ACTUAL",
             "% DE ENGANCHE", "SUPERFICIE CONSTRUCCIÓN", "CON MODELO ASIGNADO", "SIN MODELO ASIGNADO",
             "TRÁMITE EN PROCESO O CONTRATADO", "MONTO EN PROCESO", "MONTO CONTRATADO", "ESTATUS COMISIONISTA",
             "VENTA COMPARTIDA", "ESTATUS EXPEDIENTE", "DR POR SEDE", "SUB POR SEDE", "OBSERVACIONES", "APLICA/NO APLICA"]
ASESORES_COLS = ["NOMBRE", "ID ASESOR", "FECHA DE ALTA EN CRM", "PUESTO", "TIPO ASESOR (CRM)", "SEDE", "SEDE SUB",
                 "DIRECTOR REGIONAL", "MONTO EN PROCESO", "MONTO CONTRATADO", "TOTAL", "SIN MODELO ASIGNADO",
                 "CON MODELO ASIGNADO", "TRÁMITES EN PROCESO O CONTRATADOS", "¿GENERÓ VENTAS?", "META", "¿LLEGÓ A SU META?",
                 "VALIDACIÓN", "COMENTARIO FINAL", "COMENTARIOS CONTRALORIA", "control", "COMENTARIOS VENTAS - GLOSARIO ",
                 "COMENTARIOS DESCRIP", "COMENTARIOS CONTRALORÍA", "NO GENERÓ VENTAS (MES)", "ESTATUS FINAL"]
JEFES_COLS = ["NOMBRE", "ID", "FECHA DE ALTA EN CRM", "PUESTO", "ESTATUS", "TIPO (CRM)", "SEDE", "SEDE SUB",
              "DIRECTOR REGIONAL", "MONTO EN PROCESO", "MONTO CONTRATADO", "TOTAL", "SIN MODELO ASIGNADO",
              "CON MODELO ASIGNADO", "TRÁMITES EN PROCESO O CONTRATADOS", "¿GENERÓ VENTAS?", "META", "VALIDACIÓN",
              "COMENTARIO FINAL", "COMENTARIOS CONTRALORIA", "COMENTARIOS VENTAS - GLOSARIO ", "COMENTARIOS DESCRIP",
              "COMENTARIOS CONTRALORÍA"]
COORD_EXTRA = ["VENTAS COMPARTIDAS", 'VENTAS GENERADAS COMO "ASESOR"', "NUMERO DE ASESORES POR COORDINADOR", "ESTATUS FINAL"]
GER_EXTRA = ["NUMERO DE ASESORES POR GERENTE", "ESTATUS FINAL "]
SUB_COLS = ["NOMBRE", "ROL", "SEDE", "TIPO SUBDIRECTOR (CRM)", "DIRECTOR REGIONAL", "MONTO EN PROCESO", "MONTO CONTRATADO",
            "TOTAL", "SIN MODELO ASIGNADO", "CON MODELO ASIGNADO", "TRÁMITES EN PROCESO O CONTRATADOS", "META MENSUAL",
            "COMENTARIO FINAL", "COMENTARIOS DESCRIP", "COMENTARIOS CONTRALORÍA"]
GLOSARIO = [("SI VENTA", "Realizo venta"), ("NO VENTA", "No tuvo ventas en el mes."),
            ("NO APLICA", "Nuevo ingreso, cambio de estatus en el mes a evaluar."),
            ("DESACTIVADO", "Asesores que son bajas en sistema de CRM."),
            ("SI VENTA / CANCELACIÓN", "Hizo venta en el mes, sin embargo se cancelo")]
PIDE_COMENTARIO = "FAVOR DE AGREGAR COMENTARIO O INDICAR SI SE ESTÁ DE ACUERDO"
DINERO_COLS = {"PRECIO/SALDO LOTE", "ADITIVAS", "PRECIO TOTAL", "MONTO COMISIONABLE", "MONTO EN PROCESO",
               "MONTO CONTRATADO", "TOTAL", "SUPERFICIE CONSTRUCCIÓN"}


def serial(d: dt.date) -> int:
    return (d - dt.date(1899, 12, 30)).days


def a_fecha(v):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime.combine(v, dt.time())
    if isinstance(v, str) and v[:4].isdigit():
        try:
            return dt.datetime.fromisoformat(v.replace("Z", "")[:19])
        except ValueError:
            return v
    return v


def filas_base(base: list[dict], U: Usuarios, procesos: dict, nombres: dict) -> list[dict]:
    out = []
    for f in base:
        uid = f.get("ID ASESOR")
        p = procesos.get(f.get("idProceso") or "", {})
        alta = a_fecha((U.lista.get(uid or "") or {}).get("alta"))
        fa = f.get("FECHA DE APARTADO")
        asesor = U.nombre(uid) if uid else "SIN ESPECIFICAR"
        nom = lambda k: U.nombre(str(f[k])) if str(f.get(k)) not in ("None", "", "0") else "SIN ESPECIFICAR"
        obs = ""
        if f.get("PENDIENTE"):
            obs = PENDIENTE
        elif f.get("FUENTE MONTO") == "orden de compra":
            obs = "MONTO TOMADO DE LA ORDEN DE COMPRA"
        elif str(f.get("FUENTE MONTO", "")).startswith("manual:"):
            obs = "MONTO CAPTURADO A MANO (" + f["FUENTE MONTO"][7:].strip() + ")"
        if f.get("AGREGADO POR EXCEPCIÓN"):
            obs = (obs + " · " if obs else "") + "AGREGADO AL MES: " + f["AGREGADO POR EXCEPCIÓN"]
        r = dict(f)
        if f.get("PENDIENTE"):
            for k in MONTOS_PENDIENTES:
                r[k] = None
        r.update({
            "ID ÚNICO (LOTE)": f"{f.get('LOTE')}{serial(fa) if fa else ''}{asesor}" if f.get("LOTE") else "",
            "CLIENTE": nombres.get(f.get("idProceso") or "", "") if f.get("idProceso") else "",
            "PRECIO/SALDO LOTE": f.get("PRECIO CASA"), "PRECIO TOTAL": f.get("PRECIO FINAL"),
            "FECHA DE APARTADO": a_fecha(fa) if fa else None,
            "FECHA DE APARTADO (SOLO FECHA)": a_fecha(fa).replace(hour=0, minute=0) if fa else None,
            "ASESOR": asesor, "COORDINADOR": nom("ID COORDINADOR"), "GERENTE": nom("ID GERENTE"),
            "FECHA DE ALTA EN CRM": alta,
            "FECHA DE ALTA EN CRM (SOLO DÍA)": alta.replace(hour=0, minute=0, second=0) if isinstance(alta, dt.datetime) else None,
            "SEDE EXPEDIENTE": p.get("sedeGerencia") or ("" if f.get("idProceso") else "Sin ventas"),
            "% DE ENGANCHE": p.get("porcentajeEnganche") or ("SIN ESPECIFICAR" if f.get("idProceso") else ""),
            "ESTATUS COMISIONISTA": f.get("ESTATUS ASESOR"),
            "DR POR SEDE": f.get("DIRECTOR REGIONAL"), "SUB POR SEDE": f.get("SUBDIRECTOR"),
            "OBSERVACIONES": obs,
        })
        out.append(r)
    return out


def hoja(wb, titulo, cols, filas, subtotales=(), anchos=None):
    ws = wb.create_sheet(titulo)
    for j, c in enumerate(cols, 1):
        x = ws.cell(2, j, c.strip() if c == "ESTATUS FINAL " else c)
        x.fill, x.font, x.border = NAVY, BLANCO_B, CAJA
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, f in enumerate(filas, 3):
        for j, c in enumerate(cols, 1):
            v = f.get(c)
            if isinstance(v, float) and v.is_integer() and c not in DINERO_COLS:
                v = int(v)
            x = ws.cell(i, j, v)
            x.font = NORMAL
            if c in DINERO_COLS:
                x.number_format = DINERO
                if f.get("PENDIENTE") and c in MONTOS_PENDIENTES:
                    x.fill = AMARILLO
            elif isinstance(v, dt.datetime):
                x.number_format = FECHA if "SOLO" in c else FECHA_HORA
    ult = max(3, len(filas) + 2)
    for c, fn in subtotales:
        j = cols.index(c) + 1
        L = get_column_letter(j)
        x = ws.cell(1, j, f"=SUBTOTAL({fn},{L}3:{L}{ult})")
        x.font, x.fill = NEGRITA, GRIS
        if fn == 9 and c in DINERO_COLS:
            x.number_format = DINERO
    ws.row_dimensions[2].height = 30
    for j, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(j)].width = (anchos or {}).get(c, 32 if c in ("NOMBRE", "ASESOR", "CLIENTE") else 16)
    ws.auto_filter.ref = f"A2:{get_column_letter(len(cols))}{ult}"
    ws.freeze_panes = "B3"
    return ws


# ---------- Tablas (resúmenes como las dinámicas de Silvia) ----------
def _titulo(ws, fila, col, texto):
    x = ws.cell(fila, col, texto)
    x.font, x.fill = BLANCO_B, NAVY


def _encab(ws, fila, col, textos):
    for k, t in enumerate(textos):
        x = ws.cell(fila, col + k, t)
        x.font, x.fill, x.border = NEGRITA, GRIS, CAJA
        x.alignment = Alignment(horizontal="center", wrap_text=True)


def conteo(ws, fila, col, filas, campo, etiqueta, solo=None):
    """Etiquetas de fila | # | Porcentaje (del total)."""
    fs = [f for f in filas if solo is None or solo(f)]
    c = Counter(f.get(campo) or "(vacío)" for f in fs)
    _encab(ws, fila, col, ["Etiquetas de fila", etiqueta, "Porcentaje"])
    r = fila + 1
    for k, n in sorted(c.items(), key=lambda x: -x[1]):
        ws.cell(r, col, k).font = NORMAL
        ws.cell(r, col + 1, n).font = NORMAL
        x = ws.cell(r, col + 2, n / len(fs) if fs else 0)
        x.number_format, x.font = "0.00%", NORMAL
        r += 1
    ws.cell(r, col, "Total general").font = NEGRITA
    ws.cell(r, col + 1, len(fs)).font = NEGRITA
    x = ws.cell(r, col + 2, 1 if fs else 0)
    x.number_format, x.font = "0.00%", NEGRITA
    return r + 1


def cruce(ws, fila, col, filas, campo, etiqueta, valores=("SÍ", "NO", "NO APLICA")):
    """Filas = campo; columnas = ¿GENERÓ VENTAS? con # y % de la fila."""
    por = defaultdict(Counter)
    for f in filas:
        por[f.get(campo) or "SIN ESPECIFICAR"][f.get("¿GENERÓ VENTAS?")] += 1
    vals = [v for v in valores if any(c[v] for c in por.values())]
    enc = ["Etiquetas de fila"] + [f"{etiqueta} {v}" for v in vals] + [f"% {v}" for v in vals] + ["Total"]
    _encab(ws, fila, col, enc)
    r = fila + 1
    tot = Counter()
    for k in sorted(por, key=lambda x: -sum(por[x].values())):
        c = por[k]
        n = sum(c.values())
        tot.update(c)
        ws.cell(r, col, k).font = NORMAL
        for i, v in enumerate(vals):
            ws.cell(r, col + 1 + i, c[v]).font = NORMAL
            x = ws.cell(r, col + 1 + len(vals) + i, c[v] / n)
            x.number_format, x.font = "0.00%", NORMAL
        ws.cell(r, col + 1 + 2 * len(vals), n).font = NORMAL
        r += 1
    n = sum(tot.values())
    ws.cell(r, col, "Total general").font = NEGRITA
    for i, v in enumerate(vals):
        ws.cell(r, col + 1 + i, tot[v]).font = NEGRITA
        x = ws.cell(r, col + 1 + len(vals) + i, tot[v] / n if n else 0)
        x.number_format, x.font = "0.00%", NEGRITA
    ws.cell(r, col + 1 + 2 * len(vals), n).font = NEGRITA
    return r + 1


def sumas(ws, fila, col, filas, campo, campos):
    por = defaultdict(lambda: defaultdict(float))
    for f in filas:
        for c in campos:
            por[f.get(campo) or "SIN ESPECIFICAR"][c] += f.get(c) or 0
    _encab(ws, fila, col, ["Etiquetas de fila"] + [f"Suma de {c}" for c in campos])
    r = fila + 1
    tot = defaultdict(float)
    for k in sorted(por, key=lambda x: -sum(por[x].values())):
        ws.cell(r, col, k).font = NORMAL
        for i, c in enumerate(campos):
            x = ws.cell(r, col + 1 + i, por[k][c])
            x.font, x.number_format = NORMAL, DINERO if "MONTO" in c else "0"
            tot[c] += por[k][c]
        r += 1
    ws.cell(r, col, "Total general").font = NEGRITA
    for i, c in enumerate(campos):
        x = ws.cell(r, col + 1 + i, tot[c])
        x.font, x.number_format = NEGRITA, DINERO if "MONTO" in c else "0"
    return r + 1


def tablas(wb, tabs, base):
    ws = wb.create_sheet("Tablas", 0)
    A, C, G = tabs["ASESORES"], tabs["COORDINADORES"], tabs["GERENTES"]
    r = 2
    _titulo(ws, r, 1, "ASESORES QUE GENERARON/NO GENERARON VENTAS")
    f1 = conteo(ws, r + 2, 1, A, "¿GENERÓ VENTAS?", "# Asesores", lambda f: f["¿GENERÓ VENTAS?"] != "NO APLICA")
    f2 = conteo(ws, r + 2, 5, A, "¿GENERÓ VENTAS?", "# Asesores", lambda f: f["¿GENERÓ VENTAS?"] == "NO APLICA")
    f3 = conteo(ws, r + 2, 9, A, "COMENTARIOS CONTRALORIA", "# Asesores")
    r = max(f1, f2, f3) + 2
    _titulo(ws, r, 1, "ASESORES CON/SIN VENTAS GENERADAS")
    r = cruce(ws, r + 2, 1, A, "SEDE SUB", "# Asesores") + 2
    r = cruce(ws, r, 1, A, "DIRECTOR REGIONAL", "# Asesores") + 3
    _titulo(ws, r, 1, "COORDINADORES QUE GENERARON/NO GENERARON VENTAS")
    f1 = conteo(ws, r + 2, 1, C, "¿GENERÓ VENTAS?", "# Coordinadores", lambda f: f["¿GENERÓ VENTAS?"] != "NO APLICA")
    f2 = conteo(ws, r + 2, 5, C, "¿GENERÓ VENTAS?", "# Coordinadores", lambda f: f["¿GENERÓ VENTAS?"] == "NO APLICA")
    f3 = conteo(ws, r + 2, 9, C, "COMENTARIOS CONTRALORIA", "# Coordinadores")
    r = max(f1, f2, f3) + 2
    _titulo(ws, r, 1, "COORDINADORES CON/SIN VENTAS GENERADAS")
    r = cruce(ws, r + 2, 1, C, "SEDE SUB", "# Coordinadores") + 2
    r = cruce(ws, r, 1, C, "DIRECTOR REGIONAL", "# Coordinadores") + 2
    f1 = sumas(ws, r, 1, C, "SEDE SUB", ["MONTO EN PROCESO", "MONTO CONTRATADO", "VENTAS COMPARTIDAS"])
    f2 = sumas(ws, r, 6, A, "control", ["TOTAL"])
    r = max(f1, f2) + 2
    _titulo(ws, r, 1, "VENTAS GENERADAS POR COORDINADORES")
    r = sumas(ws, r + 1, 1, C, "SEDE SUB", ['VENTAS GENERADAS COMO "ASESOR"']) + 3
    _titulo(ws, r, 1, "GERENCIAS CON/SIN VENTAS GENERADAS")
    f1 = conteo(ws, r + 2, 1, G, "COMENTARIOS CONTRALORIA", "# Gerentes", lambda f: f["¿GENERÓ VENTAS?"] != "NO APLICA")
    f2 = conteo(ws, r + 2, 5, G, "COMENTARIOS CONTRALORIA", "# Gerentes", lambda f: f["¿GENERÓ VENTAS?"] == "NO APLICA")
    r = max(f1, f2) + 2
    _titulo(ws, r, 1, "GERENCIAS QUE GENERARON/NO GENERARON VENTAS")
    r = cruce(ws, r + 2, 1, G, "SEDE SUB", "# Gerentes") + 2
    r = cruce(ws, r, 1, G, "DIRECTOR REGIONAL", "# Gerentes") + 3
    _titulo(ws, r, 1, "TRÁMITES EN PROCESO O CONTRATADOS (SÍ APLICA EVALUACIÓN, APARTADO O CONTRATADO)")
    vivas = [f for f in base if str(f.get("APLICA/NO APLICA", "")).startswith("SÍ") and f.get("ESTATUS EXPEDIENTE") in base_mod.VIVAS]
    r = sumas(ws, r + 2, 1, vivas, "DIRECTOR REGIONAL", ["MONTO EN PROCESO", "MONTO CONTRATADO", "TRÁMITE EN PROCESO O CONTRATADO"]) + 3
    pend = [f for f in base if f.get("PENDIENTE")]
    _titulo(ws, r, 1, "MONTOS PENDIENTES (VENTAS VIVAS SIN CORRIDA EN EL CRM)")
    ws.cell(r + 1, 1, "Renglones de BASE con monto pendiente").font = NORMAL
    ws.cell(r + 1, 2, len(pend)).font = NEGRITA
    ws.cell(r + 2, 1, "Lotes distintos").font = NORMAL
    ws.cell(r + 2, 2, len({f.get("LOTE") for f in pend})).font = NEGRITA
    ws.column_dimensions["A"].width = 42
    for L in "BCDEFGHIJK":
        ws.column_dimensions[L].width = 18


def escribir(destino_dir: Path, anio: int, mes: int, base: list[dict], tabs: dict, U: Usuarios, procesos: dict,
             clientes: dict) -> tuple[Path, dict]:
    """Arma el libro y lo guarda como «MM. REPORTE DE EFICIENCIA <MES> <AÑO> - CASAS PREMIUM.xlsx».
    Devuelve (ruta, {pestaña: (columnas, filas)}) para publicar lo mismo en el Sheet."""
    filas = filas_base(base, U, {str(v["idProceso"]): v for v in procesos.values()}, clientes)
    for f in tabs["ASESORES"]:
        f["COMENTARIOS CONTRALORÍA"] = PIDE_COMENTARIO
    for clave, id_ in (("COORDINADORES", "ID COORDINADOR"), ("GERENTES", "ID GERENTE")):
        tipo = f"TIPO {clave[:-2] if clave == 'COORDINADORES' else 'GERENTE'} (CRM)"
        for f in tabs[clave]:
            f["ID"] = f.get(id_)
            f["TIPO (CRM)"] = f.get(tipo) or next((v for k, v in f.items() if k.startswith("TIPO ") and k.endswith("(CRM)")), "")
            f["COMENTARIOS CONTRALORÍA"] = PIDE_COMENTARIO

    wb = Workbook()
    wb.remove(wb.active)
    hoja(wb, "BASE", BASE_COLS, filas, [("MONTO COMISIONABLE", 9), ("TRÁMITE EN PROCESO O CONTRATADO", 9)],
         {"ID ÚNICO (LOTE)": 34, "CLIENTE": 32, "ASESOR": 32, "COORDINADOR": 30, "GERENTE": 30, "SUBDIRECTOR": 30,
          "DIRECTOR REGIONAL": 30, "PROYECTO": 28, "CONDOMINIO": 30, "PROCESO ACTUAL": 34, "OBSERVACIONES": 40})
    hoja(wb, "ASESORES", ASESORES_COLS, tabs["ASESORES"],
         [("TOTAL", 9), ("TRÁMITES EN PROCESO O CONTRATADOS", 9), ("¿GENERÓ VENTAS?", 3), ("META", 3)])
    cols_c = [c.replace("ID", "ID COORDINADOR") if c == "ID" else c.replace("TIPO (CRM)", "TIPO COORDINADOR (CRM)") for c in JEFES_COLS]
    for f in tabs["COORDINADORES"]:
        f["TIPO COORDINADOR (CRM)"] = f["TIPO (CRM)"]
    hoja(wb, "COORDINADORES", cols_c + COORD_EXTRA, tabs["COORDINADORES"],
         [("TOTAL", 9), ("TRÁMITES EN PROCESO O CONTRATADOS", 9), ("¿GENERÓ VENTAS?", 3), ("META", 3)])
    cols_g = [c.replace("ID", "ID GERENTE") if c == "ID" else c.replace("TIPO (CRM)", "TIPO GERENTE (CRM)") for c in JEFES_COLS]
    for f in tabs["GERENTES"]:
        f["TIPO GERENTE (CRM)"] = f["TIPO (CRM)"]
        f["ESTATUS FINAL "] = ""
    hoja(wb, "GERENTES", cols_g + GER_EXTRA, tabs["GERENTES"],
         [("TOTAL", 9), ("TRÁMITES EN PROCESO O CONTRATADOS", 9), ("¿GENERÓ VENTAS?", 3), ("META", 3)])
    hoja(wb, "SUBDIRECTORES", SUB_COLS, tabs["SUBDIRECTORES"], [("TOTAL", 9), ("TRÁMITES EN PROCESO O CONTRATADOS", 9)])
    g = wb.create_sheet("GLOSARIO")
    _titulo(g, 3, 2, "GLOSARIO")
    for i, (k, v) in enumerate(GLOSARIO, 4):
        g.cell(i, 2, k).font = NEGRITA
        g.cell(i, 3, v).font = NORMAL
    g.column_dimensions["B"].width, g.column_dimensions["C"].width = 26, 60
    tablas(wb, tabs, filas)
    # la columna del mes en ASESORES lleva el nombre del mes, como la de Silvia
    ws = wb["ASESORES"]
    j = ASESORES_COLS.index("NO GENERÓ VENTAS (MES)") + 1
    ws.cell(2, j, f"NO GENERÓ VENTAS  ({MESES[mes - 1]} {anio})")

    destino_dir.mkdir(parents=True, exist_ok=True)
    destino = destino_dir / nombre(anio, mes)
    tmp = destino.with_name("~" + destino.name)
    wb.save(tmp)
    try:
        tmp.replace(destino)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise PermissionError(f"No pude guardar el Excel: ¿está abierto? Ciérralo y vuelve a intentar ({destino.name}).")
    return destino, {"BASE": (BASE_COLS, filas), "ASESORES": (ASESORES_COLS, tabs["ASESORES"]),
                     "COORDINADORES": (cols_c + COORD_EXTRA, tabs["COORDINADORES"]),
                     "GERENTES": (cols_g + GER_EXTRA, tabs["GERENTES"]), "SUBDIRECTORES": (SUB_COLS, tabs["SUBDIRECTORES"])}


def nombre(anio: int, mes: int) -> str:
    return f"{mes:02d}. REPORTE DE EFICIENCIA {MESES[mes - 1]} {anio} - CASAS PREMIUM.xlsx"

