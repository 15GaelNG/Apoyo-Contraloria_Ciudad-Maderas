"""08/12/2026: «Núm. estatus» pasa a la izquierda de «Estatus CRM» (antes estaba en lo informativo, encabezado azul).

Mueve la columna (las fórmulas que la usan se ajustan solas), le copia el formato de «Estatus CRM» (encabezado y
renglones) y la deja centrada, a la vista y de 70 px.
  python -I mover_num_estatus.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402

NUM, EST, FN = "Núm. estatus", "Estatus CRM", 5000


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet("Seguimiento")
    sid = ws.id
    enc = ws.row_values(6)
    i, j = enc.index(NUM), enc.index(EST)
    print(f"«{ss.title}» · «{NUM}» en {ce.col(i)} · «{EST}» en {ce.col(j)}")
    if i == j - 1:
        print("  ya está a la izquierda: no hago nada")
        return
    e_ix = enc.index("Estado")
    antes = Counter(r[0] if r else "" for r in ws.get(f"{ce.col(e_ix)}7:{ce.col(e_ix)}{FN}"))
    if a.probar:
        return
    ss.batch_update({"requests": [{"moveDimension": {
        "source": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1}, "destinationIndex": j}}]})
    enc = ws.row_values(6)
    n, e = enc.index(NUM), enc.index(EST)
    rg = lambda c, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c, "endColumnIndex": c + 1}
    ss.batch_update({"requests": [
        {"copyPaste": {"source": rg(e, 3, FN), "destination": rg(n, 3, FN), "pasteType": "PASTE_FORMAT"}},
        {"repeatCell": {"range": rg(n, 5, FN), "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}},
                        "fields": "userEnteredFormat.horizontalAlignment"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": n, "endIndex": n + 1},
                                       "properties": {"pixelSize": 70, "hiddenByUser": False}, "fields": "pixelSize,hiddenByUser"}},
    ]})
    v = ws.get(f"A7:{ce.col(len(enc) - 1)}{FN}")
    e_ix = enc.index("Estado")
    despues = Counter(f[e_ix] if len(f) > e_ix else "" for f in v)
    errores = sum(1 for f in v for x in f if re.match(r"^#(N/A|REF!|NAME\?|VALUE!|ERROR!|DIV/0!)", str(x)))
    ch = sum(1 for f in ss.worksheet("Para CH").get("A7:T300") for x in f if str(x).startswith("#"))
    print(f"  ✓ «{NUM}» en {ce.col(n)}, «{EST}» en {ce.col(e)} · errores {errores} · «Para CH» con error {ch} · "
          f"Estados iguales: {antes == despues}")


if __name__ == "__main__":
    main()
