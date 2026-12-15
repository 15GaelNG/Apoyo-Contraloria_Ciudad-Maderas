"""Migración 07/12/2026: «¿Por qué?», «Hoy en el CRM», «Detalle del atraso» y las notas de los encabezados en una
«Seguimiento» que ya existe (sin rehacerla: inserta columnas, así las fórmulas de la hoja y de «Para CH» se recorren solas).

  python -I agregar_explicacion.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
Si ya tiene «¿Por qué?», solo vuelve a poner las notas.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402
import hoja_simple as hs  # noqa: E402

NUEVAS = [("¿Por qué?", "Días nuevos"), ("Hoy en el CRM", "¿Por qué?"),
          ("Detalle del atraso", "Comentario completo del último movimiento")]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet(hs.HOJA)
    sid = ws.id
    enc = ws.row_values(6)
    print(f"«{ss.title}» · {len(enc)} columnas · ¿ya migrada? {'¿Por qué?' in enc}")
    faltan = [n for n, _ in NUEVAS if n not in enc]
    esperado = [n for n, _, _, _ in hs.COLS]
    if [x for x in esperado if x not in dict(NUEVAS)] != [x for x in enc if x]:
        sys.exit("Los encabezados actuales no son los que espero: no toco nada.")
    if a.probar:
        print("Faltan:", faltan)
        return
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    # 1) insertar, una por una (cada inserción recorre lo de la derecha)
    actual = list(enc)
    for n, despues in NUEVAS:
        if n in actual:
            continue
        i = actual.index(despues) + 1
        ss.batch_update({"requests": [{"insertDimension": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                           "inheritFromBefore": True}}]})
        actual.insert(i, n)
    assert actual[:len(esperado)] == esperado, "orden inesperado tras insertar"
    # 2) limpiar lo heredado (valores, validación, notas) y poner encabezado, formato y protección
    reqs = []
    for n in faltan:
        i = hs.I[n]
        reqs += [{"updateCells": {"range": rg(i, i + 1, 5, hs.FN), "fields": "userEnteredValue,note,dataValidation"}}]
    ss.batch_update({"requests": reqs})
    for n in faltan:
        ws.update(values=[[hs.F.get(n, n)]], range_name=f"{hs.C[n]}6", value_input_option="USER_ENTERED")
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    reqs = []
    for n in faltan:
        i = hs.I[n]
        _, ancho, t, oculta = hs.COLS[i]
        color = ce.PIZARRA if t == "m" else ce.rgb("5B6B7B")
        reqs += [
            fmt(rg(i, i + 1, 5, 6), {"backgroundColor": color, "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP",
                                     "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.BLANCO}},
                "backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat"),
            fmt(rg(i, i + 1, 6, hs.FN), {"backgroundColor": ce.GRIS_CALC, "wrapStrategy": "WRAP", "horizontalAlignment": "LEFT",
                                         "verticalAlignment": "MIDDLE", "numberFormat": {"type": "TEXT"},
                                         "textFormat": {"fontFamily": "Arial", "fontSize": 9, "foregroundColor": ce.TEXTO, "bold": False}},
                "backgroundColor,wrapStrategy,horizontalAlignment,verticalAlignment,numberFormat,textFormat"),
            {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                           "properties": {"pixelSize": ancho, "hiddenByUser": bool(oculta)}, "fields": "pixelSize,hiddenByUser"}},
        ]
        if t == "f":
            reqs.append({"addProtectedRange": {"protectedRange": {"range": rg(i, i + 1, 5, hs.FN), "description": "Lo calcula la hoja",
                                                                  "editors": {"users": ce.EDITORES}}}})
        else:
            reqs.append({"addProtectedRange": {"protectedRange": {"range": rg(i, i + 1, 6, hs.FN), "description": "Lo escribe el sistema",
                                                                  "warningOnly": True}}})
    reqs += hs.notas(sid)
    ss.batch_update({"requests": reqs})
    # 3) verificar
    enc2 = ws.row_values(6)
    ok = enc2[:len(esperado)] == esperado
    vis = ws.get(f"A7:{ce.col(hs.NCOL - 1)}{hs.F1 + 400}")
    errores = sum(1 for f in vis for x in f if str(x).startswith("#"))
    lotes = sum(1 for f in vis if len(f) > 2 and str(f[2]).strip())
    conpq = sum(1 for f in vis if len(f) > hs.I["¿Por qué?"] and str(f[hs.I["¿Por qué?"]]).strip())
    print(f"Encabezados en orden: {ok} · lotes {lotes} · con «¿Por qué?» {conpq} · celdas con error {errores}")


if __name__ == "__main__":
    main()
