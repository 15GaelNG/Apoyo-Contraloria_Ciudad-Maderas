"""08/12/2026: «Días nuevos» → «Días a cobrar», y «Días de atraso» (el total, el número que Silvia y las áreas conocen)
visible a su izquierda. La multa sigue saliendo de «Días a cobrar» (no se cobra dos veces lo de semanas anteriores).

  python -I dias_a_cobrar.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
Lee los encabezados de la hoja (sirve en Pruebas y en la Real). Se puede volver a correr.
"""
from __future__ import annotations

import argparse
import sys
import time
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402

HOJA = "Seguimiento"
NOTA_TOTAL = ("Días de atraso en total, como los cuenta el CRM (es el número que ven las áreas). Solo para consultar: "
              "la multa sale de \"Días a cobrar\". En rojo: \"cancelación a medias\" (el CRM registró una cancelación pero "
              "el lote sigue en proceso); la nota de la celda dice qué hacer.")
NOTA_COBRAR = ("Días que se cobran en este reporte: los \"Días de atraso\" menos los que ya se cobraron en reportes "
               "anteriores (así no se cobra dos veces). De aquí sale la multa. Amarillo = el lote rebotó varias veces: "
               "revisa los días antes de multar (el porqué está en \"¿Por qué?\").")


def foto(ws):
    v = ws.get_all_values()
    e = v[5]
    filas = [dict(zip(e, r)) for r in v[6:] if len(r) > 2 and r[2].strip()]
    din = lambda x: float(str(x).replace("$", "").replace(",", "").replace(".", "") or 0) if str(x).strip() else 0.0
    tot = next((n for n in ("Multa en total", "Monto si se multa") if n in e), None)
    return {"enc": e, "n": len(filas), "estado": Counter(f.get("Estado") for f in filas),
            "multa": sum(din(f.get("Multa", "")) for f in filas), "total": sum(din(f.get(tot, "")) for f in filas),
            "cobrar": sorted((f["Lote"], f.get("Días a cobrar", f.get("Días nuevos"))) for f in filas),
            "errores": sum(1 for r in v for c in r if c.startswith("#") and c != "# DESCUENTO")}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet(HOJA)
    sid = ws.id
    antes = foto(ws)
    e = antes["enc"]
    nombre = "Días a cobrar" if "Días a cobrar" in e else "Días nuevos"
    ic, it = e.index(nombre), e.index("Días de atraso")
    print(f"«{ss.title}» · {antes['n']} renglones · Estado {dict(antes['estado'])} · Multa ${antes['multa']:,.0f} · "
          f"total ${antes['total']:,.0f} · errores {antes['errores']}")
    print(f"  {nombre} en {ce.col(ic)} · Días de atraso en {ce.col(it)}" + ("  (ya está)" if it == ic - 1 and nombre == "Días a cobrar" else ""))
    if a.probar:
        return
    # 1) renombrar (el encabezado es la fórmula VSTACK del renglón 6)
    if nombre == "Días nuevos":
        f = ws.acell(f"{ce.col(ic)}6", value_render_option="FORMULA").value
        assert f.startswith('=VSTACK("Días nuevos";'), f[:40]
        ws.update(values=[[f.replace('VSTACK("Días nuevos";', 'VSTACK("Días a cobrar";', 1)]], range_name=f"{ce.col(ic)}6",
                  value_input_option="USER_ENTERED")
    # 2) mover «Días de atraso» a la izquierda de «Días a cobrar» (Sheets ajusta solas las fórmulas, reglas y protecciones)
    if it != ic - 1:
        ss.batch_update({"requests": [{"moveDimension": {"source": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": it,
                                                                    "endIndex": it + 1}, "destinationIndex": ic}}]})
        time.sleep(2)
    e2 = ws.row_values(6)
    it, ic = e2.index("Días de atraso"), e2.index("Días a cobrar")
    assert it == ic - 1
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    ss.batch_update({"requests": [
        # mismo formato de encabezado (y renglón 5) que «Estatus CRM», que también la llena el sistema
        {"copyPaste": {"source": rg(it - 1, it, 4, 6), "destination": rg(it, it + 1, 4, 6), "pasteType": "PASTE_FORMAT"}},
        {"repeatCell": {"range": rg(it, it + 1, 6, ws.row_count), "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}},
                        "fields": "userEnteredFormat.horizontalAlignment"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": it, "endIndex": it + 1},
                                       "properties": {"pixelSize": 90, "hiddenByUser": False}, "fields": "pixelSize,hiddenByUser"}},
        {"updateCells": {"range": rg(it, ic + 1, 5, 6), "rows": [{"values": [{"note": NOTA_TOTAL}, {"note": NOTA_COBRAR}]}],
                         "fields": "note"}},
    ]})
    time.sleep(3)
    d = foto(ws)
    print(f"  después: {d['n']} renglones · Estado {dict(d['estado'])} · Multa ${d['multa']:,.0f} · total ${d['total']:,.0f} · "
          f"errores {d['errores']}")
    print(f"  Días de atraso en {ce.col(it)} · Días a cobrar en {ce.col(ic)}")
    ok = (d["n"] == antes["n"] and d["estado"] == antes["estado"] and d["multa"] == antes["multa"] and d["total"] == antes["total"]
          and d["cobrar"] == antes["cobrar"] and not d["errores"])
    print("  ✓ todo igual (Estados, multas y días a cobrar)" if ok else "  ⚠ REVISAR: algo cambió")


if __name__ == "__main__":
    main()
