"""Migración 07/12/2026: aviso de rebotes en una «Seguimiento» que ya existe.

- «¿Por qué?» explica cuando el lote rebotó UMBRAL_REBOTES veces o más (fórmula del renglón 6);
- «Días nuevos» en amarillo en esos lotes (regla de formato; no se duplica si ya está);
- la nota del encabezado «Días nuevos» y, en cada celda amarilla, una nota con cuántas veces rebotó.

  python -I agregar_rebotes.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
"""
from __future__ import annotations

import argparse
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402
import hoja_simple as hs  # noqa: E402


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
    if enc != [n for n, _, _, _ in hs.COLS]:
        sys.exit("Los encabezados actuales no son los que espero: no toco nada.")
    meta = ss.fetch_sheet_metadata(params={"fields": "sheets(properties.sheetId,conditionalFormats)"})
    reglas = next((h.get("conditionalFormats", []) for h in meta["sheets"] if h["properties"]["sheetId"] == sid), [])
    ya = any("REGEXEXTRACT" in str(r) and r["ranges"][0].get("startColumnIndex") == hs.I["Días nuevos"] for r in reglas)
    col = lambda n: ce.col(hs.I[n])
    reb = [x[0] if x else "" for x in ws.get(f"{col('Rebotes')}7:{col('Rebotes')}{hs.FN}")]
    vueltas = Counter()
    for x in reb:
        p = x.split(" ")[0]
        if p.isdigit():
            vueltas[">= umbral" if int(p) >= hs.UMBRAL_REBOTES else "< umbral"] += 1
    print(f"«{ss.title}» · regla amarilla ya puesta: {ya} · lotes con rebote: {dict(vueltas)}")
    if a.probar:
        return
    ws.update(values=[[hs.F["¿Por qué?"]]], range_name=f"{hs.C['¿Por qué?']}6", value_input_option="USER_ENTERED")
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    reqs = hs.notas(sid) + ([] if ya else [hs.regla_rebotes(rg)])
    notas = [hs.nota_rebotes(x) for x in reb] + [""] * (hs.FN - 6 - len(reb))
    i = hs.I["Días nuevos"]
    reqs.append({"updateCells": {"range": rg(i, i + 1, 6, hs.FN), "fields": "note",
                                 "rows": [{"values": [{"note": n}]} for n in notas]}})
    ss.batch_update({"requests": reqs})
    vis = ws.get(f"A7:{ce.col(hs.NCOL - 1)}{hs.F1 + 400}")
    errores = sum(1 for f in vis for x in f if str(x).startswith("#"))
    con_aviso = sum(1 for f in vis if len(f) > hs.I["¿Por qué?"] and "Rebotó" in f[hs.I["¿Por qué?"]])
    print(f"Listo · celdas con error {errores} · renglones con el aviso de rebotes: {con_aviso} · "
          f"notas puestas: {sum(1 for n in notas if n)}")


if __name__ == "__main__":
    main()
