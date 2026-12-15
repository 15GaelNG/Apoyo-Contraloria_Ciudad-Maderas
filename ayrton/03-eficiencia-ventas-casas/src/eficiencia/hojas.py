"""El Google Sheet «Eficiencia Casas»: dónde Silvia revisa cada mes y deja sus excepciones.

Pestañas y quién escribe en cada una (las reglas están en código, no solo de palabra):

  Meses                  app       un renglón por mes generado (conteos, monto, pendientes, avisos)
  Excepciones            SILVIA    la app solo la LEE (y la siembra una sola vez si está vacía)
  Pendientes             app+Silvia  la app escribe las columnas grises; las de Silvia (precio, fuente, nota)
                                   NUNCA se borran: se conservan emparejando por mes + lote
  Directores regionales  SILVIA    tabla subdirector → DR; la app solo la LEE (y la siembra si está vacía)
  BASE, ASESORES, COORDINADORES, GERENTES, SUBDIRECTORES
                         app       mismas columnas del Excel + MES; cada publicación reescribe solo su mes

La app nunca escribe en una pestaña que no sea de esta lista, ni sube datos que no estén en el reporte
(nada de CURP, RFC, CLABE ni contactos).
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

import gspread

from . import excepciones as exc_mod
from .casas import tabla_dr

MESES, EXC, PEND, DR = "Meses", "Excepciones", "Pendientes", "Directores regionales"
DATOS = ("BASE", "ASESORES", "COORDINADORES", "GERENTES", "SUBDIRECTORES")
DE_LA_APP = (MESES, PEND, *DATOS)
DE_SILVIA = (EXC, DR)
TODAS = (MESES, EXC, PEND, DR, *DATOS)

ENC_MESES = ["MES", "GENERADO", "FOTO (DESCARGAS DEL)", "VENTAS", "ASESORES SÍ", "ASESORES NO", "ASESORES NO APLICA",
             "COORDINADORES SÍ", "COORDINADORES NO", "COORDINADORES NO APLICA", "GERENTES SÍ", "GERENTES NO",
             "GERENTES NO APLICA", "MONTO COMISIONABLE", "LOTES PENDIENTES", "EXCEPCIONES APLICADAS", "AVISOS",
             "EXCEL", "GENERÓ"]
ENC_EXC = ["TIPO", "ID (USUARIO O LOTE)", "NOMBRE (REFERENCIA)", "MES (AAAA-MM; VACÍO = SIEMPRE)", "RAZÓN", "QUIÉN",
           "FECHA"]
ENC_PEND_APP = ["MES", "LOTE", "PROYECTO", "CONDOMINIO", "TIPO DE VENTA", "ESTATUS", "PROCESO ACTUAL",
                "FECHA DE APARTADO", "NECESITA"]
ENC_PEND_SILVIA = ["PRECIO CASA (MANUAL)", "PRECIO TOTAL (MANUAL)", "FUENTE DEL MONTO", "NOTA"]
CLAVES_PEND = {"PRECIO CASA (MANUAL)": "precio_casa", "PRECIO TOTAL (MANUAL)": "precio_total",
               "FUENTE DEL MONTO": "fuente", "NOTA": "nota"}
CLAVES_EXC = dict(zip(ENC_EXC, ("tipo", "id", "nombre", "mes", "razon", "quien", "fecha")))

NAVY = {"red": 0.024, "green": 0.149, "blue": 0.227}
ORO = {"red": 0.706, "green": 0.631, "blue": 0.412}
GRIS = {"red": 0.93, "green": 0.94, "blue": 0.95}
BLANCO = {"red": 1, "green": 1, "blue": 1}
NOTAS = {
    EXC: "Tus excepciones. Cada una necesita RAZÓN (sin razón no se aplica). Tipos: Excluir del reporte · No aplica · "
         "Sí aplica (usuario) · Agregar lote al mes · Quitar lote del mes (lote). Después de cambiar algo, presiona "
         "«Regenerar» en la app.",
    PEND: "Ventas vivas sin corrida en el CRM. Si consigues el monto, escríbelo en las columnas doradas con su fuente "
          "y presiona «Regenerar» en la app. Las columnas grises las llena la app.",
    DR: "Subdirector → director regional (la «tablita»). Edítala aquí; la app la usa al generar.",
}


class PestanaAjena(Exception):
    pass


def _celda(v):
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M") if (v.hour or v.minute) else v.strftime("%Y-%m-%d")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, bool):
        return "SÍ" if v else ""
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def crear(gc: gspread.Client, titulo: str) -> str:
    """Crea el libro con todas sus pestañas (API de Sheets: no necesita permiso de Drive). Devuelve el ID."""
    cuerpo = {"properties": {"title": titulo, "locale": "es_MX", "timeZone": "America/Mexico_City"},
              "sheets": [{"properties": {"title": t, "gridProperties": {"frozenRowCount": 1}}} for t in TODAS]}
    r = gc.http_client.request("post", "https://sheets.googleapis.com/v4/spreadsheets", json=cuerpo)
    return r.json()["spreadsheetId"]


class Libro:
    def __init__(self, gc: gspread.Client, sheet_id: str):
        self.ss = gc.open_by_key(sheet_id)
        self._hojas = {w.title: w for w in self.ss.worksheets()}

    @property
    def url(self) -> str:
        return self.ss.url

    def hoja(self, titulo: str, escribir: bool = False) -> gspread.Worksheet:
        if titulo not in TODAS:
            raise PestanaAjena(f"«{titulo}» no es una pestaña de la app.")
        if escribir and titulo not in DE_LA_APP:
            raise PestanaAjena(f"«{titulo}» es de Silvia: la app no escribe ahí.")
        if titulo not in self._hojas:
            self._hojas[titulo] = self.ss.add_worksheet(titulo, rows=100, cols=20)
        return self._hojas[titulo]

    # ---------- formato ----------
    def _encabezado(self, ws, enc: list[str], silvia: set[str] = frozenset(), nota: str = "") -> None:
        reqs = [
            {"updateSheetProperties": {"properties": {"sheetId": ws.id, "gridProperties": {"frozenRowCount": 1}},
                                       "fields": "gridProperties.frozenRowCount"}},
            {"repeatCell": {"range": {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0,
                                      "endColumnIndex": len(enc)},
                            "cell": {"userEnteredFormat": {"backgroundColor": NAVY, "wrapStrategy": "WRAP",
                                                           "verticalAlignment": "MIDDLE",
                                                           "textFormat": {"bold": True, "foregroundColor": BLANCO}}},
                            "fields": "userEnteredFormat(backgroundColor,textFormat,wrapStrategy,verticalAlignment)"}},
            {"setBasicFilter": {"filter": {"range": {"sheetId": ws.id, "startRowIndex": 0, "startColumnIndex": 0,
                                                     "endColumnIndex": len(enc)}}}},
        ]
        for j, c in enumerate(enc):
            if c in silvia:
                reqs.append({"repeatCell": {"range": {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": 1,
                                                      "startColumnIndex": j, "endColumnIndex": j + 1},
                                            "cell": {"userEnteredFormat": {"backgroundColor": ORO}},
                                            "fields": "userEnteredFormat(backgroundColor)"}})
        if nota:
            reqs.append({"updateCells": {"range": {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": 1,
                                                   "startColumnIndex": 0, "endColumnIndex": 1},
                                         "rows": [{"values": [{"note": nota}]}], "fields": "note"}})
        self.ss.batch_update({"requests": reqs})

    def _reescribir(self, ws, enc: list[str], filas: list[list]) -> None:
        n, m = len(filas) + 1, len(enc)
        # Primero se escribe todo encima y DESPUÉS se borra lo que sobra: si algo se corta a la mitad, nunca queda la
        # pestaña vacía (con los otros meses perdidos).
        if ws.row_count < n or ws.col_count < m:
            ws.resize(rows=max(n, ws.row_count), cols=max(m, ws.col_count))
        ancho = max(m, ws.col_count)
        ws.update(values=[(list(enc) + [""] * ancho)[:ancho]] + [([_celda(v) for v in f] + [""] * ancho)[:ancho] for f in filas],
                  range_name="A1", value_input_option="RAW")
        if ws.row_count > n:
            ws.batch_clear([f"A{n + 1}:ZZ{ws.row_count}"])
        if ws.row_count > n + 50:
            ws.resize(rows=n + 50)

    def _leer(self, titulo: str) -> list[dict]:
        vals = self.hoja(titulo).get_all_values()
        if not vals:
            return []
        enc = [c.strip() for c in vals[0]]
        return [dict(zip(enc, r)) for r in vals[1:] if any(str(x).strip() for x in r)]

    # ---------- lo de Silvia (solo lectura, salvo sembrar si está vacío) ----------
    def bajar(self, datos: Path) -> dict:
        """Excepciones, montos de Pendientes y tabla DR → datos/ (lo que el motor lee). Devuelve conteos y avisos."""
        exc_filas = [{CLAVES_EXC.get(k, k): v for k, v in f.items()} for f in self._leer(EXC)]
        pend = [{CLAVES_PEND.get(k, k.lower()): v for k, v in f.items()} for f in self._leer(PEND)]
        pend = [dict(p, lote=p.get("lote", ""), mes=p.get("mes", "")) for p in pend]
        validas, avisos = exc_mod.validar(exc_filas)
        exc_mod.guardar(datos, validas, [p for p in pend if p.get("precio_casa") or p.get("precio_total")])
        dr = self._leer(DR)
        if dr:
            tabla_dr.guardar(datos, dr)
        _, av_m = exc_mod.montos_manuales(pend)
        return {"excepciones": len(validas), "montos_manuales": sum(1 for p in pend if p.get("precio_casa") or p.get("precio_total")),
                "directores": len(dr), "avisos": avisos + av_m}

    def sembrar(self, excepciones: list, nombres: dict[str, str], dr: list[dict]) -> dict:
        """Solo si la pestaña está vacía (recién creada): nunca pisa lo que Silvia ya escribió."""
        hecho = {}
        ws = self.hoja(EXC)
        if not self._leer(EXC):
            filas = [[e.tipo, e.id, nombres.get(e.id, ""), e.mes, e.razon, e.quien, e.fecha] for e in excepciones]
            ws.resize(rows=max(len(filas) + 200, 200), cols=len(ENC_EXC))
            ws.update(values=[ENC_EXC] + filas, range_name="A1", value_input_option="RAW")
            self._encabezado(ws, ENC_EXC, set(ENC_EXC), NOTAS[EXC])
            self.ss.batch_update({"requests": [{"setDataValidation": {
                "range": {"sheetId": ws.id, "startRowIndex": 1, "endRowIndex": ws.row_count, "startColumnIndex": 0,
                          "endColumnIndex": 1},
                "rule": {"condition": {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": t} for t in exc_mod.TIPOS]},
                         "strict": True, "showCustomUi": True}}}]})
            hecho["excepciones"] = len(filas)
        ws = self.hoja(DR)
        if not self._leer(DR) and dr:
            ws.resize(rows=len(dr) + 50, cols=len(tabla_dr.COLUMNAS))
            ws.update(values=[tabla_dr.COLUMNAS] + [[r.get(c, "") for c in tabla_dr.COLUMNAS] for r in dr],
                      range_name="A1", value_input_option="RAW")
            self._encabezado(ws, tabla_dr.COLUMNAS, set(tabla_dr.COLUMNAS), NOTAS[DR])
            hecho["directores"] = len(dr)
        return hecho

    # ---------- lo de la app ----------
    def publicar_mes(self, mes: str, tablas: dict[str, tuple[list[str], list[dict]]], fila_meses: list,
                     pendientes: list[dict]) -> None:
        """Reescribe SOLO los renglones de `mes` en cada pestaña de datos; los demás meses se quedan."""
        for titulo, (cols, filas) in tablas.items():
            ws = self.hoja(titulo, escribir=True)
            vals = ws.get_all_values()
            enc = ["MES"] + cols
            viejos = [r for r in vals[1:] if r and r[0] != mes] if vals and vals[0][:1] == ["MES"] else []
            nuevos = [[mes] + [f.get(c) for c in cols] for f in filas]
            self._reescribir(ws, enc, sorted(nuevos + [r[:len(enc)] for r in viejos], key=lambda r: str(r[0]), reverse=True))
            if not vals or vals[0] != enc:
                self._encabezado(ws, enc)
        # Meses
        ws = self.hoja(MESES, escribir=True)
        vals = ws.get_all_values()
        otros = [r for r in vals[1:] if r and r[0] != mes] if vals else []
        self._reescribir(ws, ENC_MESES, sorted(otros + [fila_meses], key=lambda r: str(r[0]), reverse=True))
        if not vals or vals[0] != ENC_MESES:
            self._encabezado(ws, ENC_MESES)
        self._publicar_pendientes(mes, pendientes)

    def _publicar_pendientes(self, mes: str, pendientes: list[dict]) -> None:
        ws = self.hoja(PEND, escribir=True)
        enc = ENC_PEND_APP + ENC_PEND_SILVIA
        previos = self._leer(PEND)
        de_silvia = {(p.get("MES"), p.get("LOTE")): p for p in previos}
        otros = [p for p in previos if p.get("MES") != mes]
        filas = []
        llaves_app = ["mes", "lote", "proyecto", "condominio", "tipo_venta", "estatus", "proceso_actual",
                      "fecha_apartado", "necesita"]
        actuales = {(mes, str(p["lote"])) for p in pendientes}
        for p in pendientes:
            s = de_silvia.get((mes, str(p["lote"])), {})
            filas.append([p.get(k) for k in llaves_app] + [s.get(c, "") for c in ENC_PEND_SILVIA])
        # lo que Silvia capturó en un lote que ya no está pendiente (porque su monto ya se usó) se conserva
        for (m, lote), s in de_silvia.items():
            if m == mes and (m, lote) not in actuales and any(str(s.get(c, "")).strip() for c in ENC_PEND_SILVIA):
                filas.append([s.get(c, "") for c in ENC_PEND_APP] + [s.get(c, "") for c in ENC_PEND_SILVIA])
        filas += [[p.get(c, "") for c in enc] for p in otros]
        filas.sort(key=lambda r: (str(r[0]), str(r[1])), reverse=False)
        filas.sort(key=lambda r: str(r[0]), reverse=True)
        vals = ws.get_all_values()
        self._reescribir(ws, enc, filas)
        if not vals or vals[0] != enc:
            self._encabezado(ws, enc, set(ENC_PEND_SILVIA), NOTAS[PEND])


def fila_meses(res: dict, quien: str) -> list:
    a, c, g = res["asesores"], res["coordinadores"], res["gerentes"]
    ea = res["excepciones_aplicadas"]
    exc = ", ".join(f"{k.replace('_', ' ')} {v}" for k, v in ea.items() if v)
    return [res["mes"], res["generado"].replace("T", " ")[:16], (res["foto"].get("tomada") or "").replace("T", " ")[:16],
            res["ventas"], a.get("SÍ", 0), a.get("NO", 0), a.get("NO APLICA", 0), c.get("SÍ", 0), c.get("NO", 0),
            c.get("NO APLICA", 0), g.get("SÍ", 0), g.get("NO", 0), g.get("NO APLICA", 0), res["monto_comisionable"],
            res["pendientes"]["lotes"], exc, " · ".join(res["avisos"])[:45000], Path(res.get("excel", "")).name, quien]
