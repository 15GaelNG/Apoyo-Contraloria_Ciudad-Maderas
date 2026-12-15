"""Migración 07/12/2026: columna «Justificación» (con la pestaña «Justificaciones»), los candados en «Qué no cuadra» →
«Estado» y los colores que guían la captura, en una «Seguimiento» que ya existe.

  python -I agregar_justificacion.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
Se puede volver a correr: si las columnas ya están, solo reaplica fórmulas, validaciones, colores y notas.
"""
from __future__ import annotations

import argparse
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402
import hoja_simple as hs  # noqa: E402

NUEVAS = [("Justificación", "¿Se multa?"), ("Qué no cuadra", "Días de semanas anteriores")]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet(hs.HOJA)
    sid = ws.id
    enc = [x for x in ws.row_values(6) if x]
    esperado = [n for n, _, _, _ in hs.COLS]
    faltan = [n for n, _ in NUEVAS if n not in enc]
    if [x for x in esperado if x not in faltan] != enc:
        sys.exit("Los encabezados actuales no son los que espero: no toco nada.")
    antes = Counter(x[0] if x else "" for x in ws.get(f"{ce.col(enc.index('Estado'))}7:{ce.col(enc.index('Estado'))}{hs.FN}"))
    print(f"«{ss.title}» · faltan {faltan} · Estado antes: {dict(antes)}")
    if a.probar:
        return
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    titulos = [w.title for w in ss.worksheets()]
    if hs.JUST not in titulos:
        hs.justificaciones(ss)
    # 1) insertar columnas
    actual = list(enc)
    for n, despues in NUEVAS:
        if n in actual:
            continue
        i = actual.index(despues) + 1
        ss.batch_update({"requests": [{"insertDimension": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                           "inheritFromBefore": True}}]})
        actual.insert(i, n)
    assert actual == esperado, "orden inesperado tras insertar"
    reqs = [{"updateCells": {"range": rg(hs.I[n], hs.I[n] + 1, 5, hs.FN), "fields": "userEnteredValue,note,dataValidation"}} for n in faltan]
    if reqs:
        ss.batch_update({"requests": reqs})
    # 2) encabezados y fórmulas (las que cambiaron se reescriben siempre)
    for n in ("Justificación", "Qué no cuadra", "Decisión", "Estado"):
        ws.update(values=[[hs.F.get(n, n)]], range_name=f"{hs.C[n]}6", value_input_option="USER_ENTERED")
    # 3) formato, protección, validaciones, colores y notas
    reqs = []
    for n in faltan:
        i = hs.I[n]
        _, ancho, t, oculta = hs.COLS[i]
        reqs += [
            fmt(rg(i, i + 1, 5, 6), {"backgroundColor": ce.NAVY if t == "c" else ce.rgb("5B6B7B"), "horizontalAlignment": "CENTER",
                                     "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP",
                                     "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.BLANCO}},
                "backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat"),
            fmt(rg(i, i + 1, 6, hs.FN), {"backgroundColor": ce.BLANCO if t == "c" else ce.GRIS_CALC, "horizontalAlignment": "LEFT",
                                         "wrapStrategy": "WRAP", "verticalAlignment": "MIDDLE",
                                         "textFormat": {"fontFamily": "Arial", "fontSize": 9, "foregroundColor": ce.TEXTO, "bold": False}},
                "backgroundColor,horizontalAlignment,wrapStrategy,verticalAlignment,textFormat"),
            {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                           "properties": {"pixelSize": ancho, "hiddenByUser": bool(oculta)}, "fields": "pixelSize,hiddenByUser"}},
        ]
        if t == "f":
            reqs.append({"addProtectedRange": {"protectedRange": {"range": rg(i, i + 1, 5, hs.FN), "description": "Lo calcula la hoja",
                                                                  "editors": {"users": ce.EDITORES}}}})
    e = hs.I["Estado"]
    reqs += [fmt(rg(e, e + 1, 6, hs.FN), {"wrapStrategy": "WRAP"}, "wrapStrategy"),
             {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": e, "endIndex": e + 1},
                                            "properties": {"pixelSize": 250}, "fields": "pixelSize"}}]
    reqs += hs.validaciones(rg)
    if faltan:                                   # los colores, una sola vez (si no, se duplican las reglas)
        reqs += hs.candados(rg)
    reqs += hs.notas(sid)
    reqs += [{"updateSheetProperties": {"properties": {"sheetId": w.id, "hidden": w.title not in hs.VISIBLES}, "fields": "hidden"}}
             for w in ss.worksheets()]
    ss.batch_update({"requests": reqs})
    # 4) verificar
    ok = ws.row_values(6)[:hs.NCOL] == esperado
    vis = ws.get(f"A7:{ce.col(hs.NCOL - 1)}{hs.F1 + 400}")
    errores = sum(1 for f in vis for x in f if str(x).startswith("#"))
    despues = Counter(f[e] if len(f) > e else "" for f in vis if len(f) > 2 and str(f[2]).strip())
    print(f"Encabezados en orden: {ok} · celdas con error {errores} · Estado después: {dict(despues)}")
    pc = ss.worksheet(hs.PARA_CH)
    print("Para CH:", pc.acell("E4").value, "·", (pc.acell("A7").value or "")[:22])


if __name__ == "__main__":
    main()
