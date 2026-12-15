"""Pestaña «Histórico» (08/12/2026, lo pidió Silvia).

Lo ya depurado de «Seguimiento» (Estado «Cerrado · …»: registrado en CH, justificado o sin días nuevos) lo pasa la micro
página a «Histórico» (Evaluador.archivar, cada mañana y al abrir la página), para que en «Seguimiento» solo quede lo que
sigue en juego. Este script:
  1. crea la pestaña «Histórico» (título, encabezados = «Pasó al histórico» + los de «Seguimiento», mismos anchos y
     columnas ocultas) y la protege (solo el sistema escribe);
  2. hace que «Días de semanas anteriores» también busque en «Histórico» (si no, al archivar se cobraría doble).
     Las columnas de «Histórico» se buscan por su encabezado (MATCH), así que agregarle columnas no rompe nada.

Idempotente.  python historico.py --hoja <id> [--probar]
"""
import argparse
import sys

HIST = "Histórico"
ENC_HIST = 3                      # renglón de encabezados (datos desde el 4), igual que «Histórico previo»
PASO = "Pasó al histórico"
SEGUIMIENTO = "Seguimiento"
ANCLA = 'IF(OR(tp="Incidencia";s="");0;MAX('


def hx(nombre: str) -> str:
    """La columna de «Histórico» con ese encabezado (desde el renglón 4)."""
    return (f"INDEX('{HIST}'!$A${ENC_HIST + 1}:$DZ;0;MATCH(\"{nombre}\";'{HIST}'!$A${ENC_HIST}:$DZ${ENC_HIST};0))")


MAXIFS_HIST = (f'IFERROR(MAXIFS({hx("Días de atraso")};{hx("Lote")};l;{hx("Estatus CRM")};g;'
               f'{hx("Entrada al estatus")};ent;{hx("Semana")};"<"&s);0);')


def con_historico(formula: str) -> str:
    """«Días de semanas anteriores» que también toma lo que ya pasó al «Histórico». Idempotente."""
    if f"'{HIST}'!" in formula:
        return formula
    assert formula.count(ANCLA) == 1, "no encontré dónde va el Histórico en «Días de semanas anteriores»"
    return formula.replace(ANCLA, ANCLA + MAXIFS_HIST)


def crear(ss, ce, probar=False):
    """Crea y protege «Histórico» si falta. Devuelve True si la creó."""
    if HIST in [w.title for w in ss.worksheets()]:
        return False
    seg = ss.worksheet(SEGUIMIENTO)
    enc = [t for t in seg.row_values(6)]
    while enc and not enc[-1]:
        enc.pop()
    quiero = [PASO] + [t for t in enc if t]
    meta = ss.fetch_sheet_metadata({"fields": "sheets(properties(sheetId,title),data(columnMetadata(pixelSize,hiddenByUser)),"
                                              "protectedRanges(editors,range,description))", "includeGridData": False})
    sm = next(s for s in meta["sheets"] if s["properties"]["title"] == SEGUIMIENTO)
    cols = ((sm.get("data") or [{}])[0].get("columnMetadata")) or []
    editores = next((p.get("editors") for p in sm.get("protectedRanges", []) if p.get("editors")), None)
    print(f"  «{HIST}»: {len(quiero)} columnas · protección con {len((editores or {}).get('users', []))} editor(es)")
    if probar:
        return True
    ws = ss.add_worksheet(HIST, rows=1000, cols=max(len(quiero), 26))
    ws.update(values=[["HISTÓRICO"],
                      ['Lo que ya se cerró en "Seguimiento" (registrado en CH, justificado o sin días nuevos). Lo pasa el '
                       'sistema solo, cada mañana y al abrir la página. No se edita a mano.'],
                      quiero], range_name="A1", value_input_option="RAW")
    sid = ws.id
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f},
                                                   "fields": "userEnteredFormat(" + campos + ")"}}
    reqs = [fmt(rg(0, len(quiero), 0, 1000), {"textFormat": {"fontFamily": "Arial", "fontSize": 10, "foregroundColor": ce.TEXTO},
                                               "verticalAlignment": "MIDDLE"}, "textFormat,verticalAlignment"),
            fmt(rg(0, 1, 0, 1), {"textFormat": {"bold": True, "fontSize": 15, "fontFamily": "Arial", "foregroundColor": ce.NAVY}}, "textFormat"),
            fmt(rg(0, 1, 1, 2), {"textFormat": {"italic": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.GRIS_TXT}}, "textFormat"),
            fmt(rg(0, len(quiero), ENC_HIST - 1, ENC_HIST),
                {"backgroundColor": ce.NAVY, "wrapStrategy": "WRAP", "verticalAlignment": "MIDDLE",
                 "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.BLANCO}},
                "backgroundColor,textFormat,wrapStrategy,verticalAlignment"),
            fmt(rg(0, 1, ENC_HIST, 1000), {"numberFormat": {"type": "DATE_TIME", "pattern": "dd/mm/yyyy hh:mm"}}, "numberFormat"),
            {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": ENC_HIST, "frozenColumnCount": 4}},
                                       "fields": "gridProperties(frozenRowCount,frozenColumnCount)"}},
            {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": 0, "endIndex": 1},
                                           "properties": {"pixelSize": 130}, "fields": "pixelSize"}}]
    # mismos anchos y columnas ocultas que en «Seguimiento»
    for j, t in enumerate(enc):
        if not t or j >= len(cols):
            continue
        k = quiero.index(t)
        props = {"pixelSize": cols[j].get("pixelSize", 100), "hiddenByUser": bool(cols[j].get("hiddenByUser"))}
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": k, "endIndex": k + 1},
                                                   "properties": props, "fields": "pixelSize,hiddenByUser"}})
    prot = {"range": {"sheetId": sid}, "description": "Solo el sistema escribe aquí (pasa lo cerrado de «Seguimiento»)",
            "warningOnly": False}
    if editores:
        prot["editors"] = {"users": editores.get("users", []), "domainUsersCanEdit": False}
    reqs.append({"addProtectedRange": {"protectedRange": prot}})
    ss.batch_update({"requests": reqs})
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", required=True)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    import construir_evaluador as ce
    ss = ce.conectar(a.hoja)
    print(ss.title)
    creada = crear(ss, ce, a.probar)
    print("  pestaña:", "se crea" if creada else "ya existe")
    seg = ss.worksheet(SEGUIMIENTO)
    enc = seg.row_values(6)
    j = enc.index("Días de semanas anteriores")
    celda = ce.col(j) + "6"
    antes = seg.get_values(celda, value_render_option="FORMULA")[0][0]
    despues = con_historico(antes)
    print("  «Días de semanas anteriores»:", "ya busca en el Histórico" if antes == despues else "se agrega el Histórico")
    if not a.probar and antes != despues:
        seg.update(values=[[despues]], range_name=celda, value_input_option="USER_ENTERED")
    print("✓ probado (sin cambios)" if a.probar else "✓ aplicado")


if __name__ == "__main__":
    sys.exit(main())
