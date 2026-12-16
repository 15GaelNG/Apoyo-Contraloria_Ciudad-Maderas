"""Migración 07/12/2026: columna visible «Multa ejecutivo» a la derecha de «Responsable (ejecutivo)» y «Monto si se multa»
renombrada a «Multa en total». Las ocultas «Multa director/…/ejecutivo» pasan a «Cobro …» (el nombre «Multa ejecutivo»
queda para la visible).

  python -I agregar_multa_ejecutivo.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
Se puede volver a correr: si ya está, solo reescribe encabezados y fórmulas.
"""
from __future__ import annotations

import argparse
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402
import hoja_simple as hs  # noqa: E402

NUEVA = "Multa ejecutivo"
ANTES = {"Multa en total": "Monto si se multa", **{f"Cobro {p}": f"Multa {p}" for p in
                                                   ("director", "subdirector", "gerente", "coordinador", "ejecutivo")}}


def foto(ws, enc):
    v = ws.get(f"A7:{ce.col(len(enc) - 1)}{hs.F1 + 600}")
    i = {n: enc.index(n) for n in enc}
    g = lambda f, n: f[i[n]] if n in i and len(f) > i[n] else ""
    din = lambda x: float(str(x).replace("$", "").replace(",", "").replace(".", "") or 0) if str(x).strip() else 0.0
    filas = [f for f in v if len(f) > 2 and str(f[2]).strip()]
    total = "Multa en total" if "Multa en total" in i else "Monto si se multa"
    return {"renglones": len(filas), "estado": Counter(g(f, "Estado") for f in filas),
            "multa": sum(din(g(f, "Multa")) for f in filas), "total": sum(din(g(f, total)) for f in filas),
            "errores": sum(1 for f in v for x in f if str(x).startswith("#"))}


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
    nuevo = [n for n, _, _, _ in hs.COLS]
    viejo = [ANTES.get(n, n) for n in nuevo if n != NUEVA]
    if enc == nuevo:
        hace = "ya está: solo reescribo encabezados y fórmulas"
    elif enc == viejo:
        hace = f"inserto «{NUEVA}» en la columna {hs.C[NUEVA]} y renombro {len(ANTES)} columnas"
    else:
        sys.exit("Los encabezados actuales no son los que espero: no toco nada.")
    antes = foto(ws, enc)
    print(f"«{ss.title}» · {hace}\n  antes: {antes['renglones']} renglones · Estado {dict(antes['estado'])} · "
          f"Multa ${antes['multa']:,.0f} · Monto si se multa ${antes['total']:,.0f} · errores {antes['errores']}")
    if a.probar:
        return
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    i = hs.I[NUEVA]
    if enc == viejo:
        ss.batch_update({"requests": [{"insertDimension": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i,
                                                                     "endIndex": i + 1}, "inheritFromBefore": True}}]})
        ss.batch_update({"requests": [{"updateCells": {"range": rg(i, i + 1, 5, hs.FN), "fields": "userEnteredValue,note,dataValidation"}}]})
    # encabezados y fórmulas de todo el renglón 6 (los nombres nuevos y las letras nuevas)
    ws.update(values=[[hs.F.get(n, n) for n in nuevo]], range_name=f"A6:{ce.col(hs.NCOL - 1)}6", value_input_option="USER_ENTERED")
    ch = ss.worksheet(hs.PARA_CH)
    formula, lotes_f = hs.formulas_para_ch(ws.title)
    ch.update(values=[[formula]], range_name="A7", value_input_option="USER_ENTERED")
    ch.update(values=[[lotes_f]], range_name="R7", value_input_option="USER_ENTERED")
    _, ancho, _, _ = hs.COLS[i]
    reqs = [
        fmt(rg(i, i + 1, 5, 6), {"backgroundColor": ce.rgb("5B6B7B"), "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE",
                                 "wrapStrategy": "WRAP", "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial",
                                                                        "foregroundColor": ce.BLANCO}},
            "backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat"),
        fmt(rg(i, i + 1, 6, hs.FN), {"backgroundColor": ce.GRIS_CALC, "horizontalAlignment": "RIGHT", "verticalAlignment": "MIDDLE",
                                     "numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0'},
                                     "textFormat": {"fontFamily": "Arial", "fontSize": 9, "foregroundColor": ce.TEXTO, "bold": False}},
            "backgroundColor,horizontalAlignment,verticalAlignment,numberFormat,textFormat"),
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                       "properties": {"pixelSize": ancho, "hiddenByUser": False}, "fields": "pixelSize,hiddenByUser"}},
    ]
    meta = ss.fetch_sheet_metadata(params={"fields": "sheets(properties.sheetId,protectedRanges(range))"})
    prot = [p["range"] for h in meta["sheets"] if h["properties"]["sheetId"] == sid for p in h.get("protectedRanges", [])]
    if not any(p.get("startColumnIndex") == i and p.get("endColumnIndex") == i + 1 for p in prot):
        reqs.append({"addProtectedRange": {"protectedRange": {"range": rg(i, i + 1, 5, hs.FN), "description": "Lo calcula la hoja",
                                                              "editors": {"users": ce.EDITORES}}}})
    reqs += hs.notas(sid)
    ss.batch_update({"requests": reqs})
    enc2 = [x for x in ws.row_values(6) if x]
    d = foto(ws, enc2)
    print(f"  después: {d['renglones']} renglones · Estado {dict(d['estado'])} · Multa ${d['multa']:,.0f} · "
          f"Multa en total ${d['total']:,.0f} · errores {d['errores']}")
    ok = enc2 == nuevo and d["estado"] == antes["estado"] and d["multa"] == antes["multa"] and d["total"] == antes["total"] and not d["errores"]
    print("  ✓ todo igual, con la columna nueva" if ok else "  ⚠ REVISAR: algo cambió")


if __name__ == "__main__":
    main()
