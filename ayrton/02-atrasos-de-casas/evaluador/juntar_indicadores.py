"""08/12/2026: los indicadores de arriba de «Seguimiento» (renglones 2 y 3) quedan juntos otra vez.

Al meter columnas a la izquierda («Núm. estatus», «Días de atraso») quedaron huecos grises entre ellos. Cada hueco se une
(merge) con el indicador de su izquierda y toma su formato. Las fórmulas no se tocan.
  python -I juntar_indicadores.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet("Seguimiento")
    sid = ws.id
    fila2 = (ws.get("A2:Z2") or [[]])[0]
    kpi = [j for j, x in enumerate(fila2) if str(x).strip()]
    huecos = [j for j in range(kpi[0], kpi[-1] + 1) if j not in kpi]
    print(f"«{ss.title}» · indicadores en {[ce.col(j) for j in kpi]} · huecos {[ce.col(j) for j in huecos]}")
    if a.probar or not huecos:
        return
    # «Núm. estatus» (D) va pegado a «Lote»: se inmoviliza con él (si no, Google no deja unir C con D)
    if "Núm. estatus" in ws.row_values(6)[:6] and ws.frozen_col_count < ws.row_values(6).index("Núm. estatus") + 1:
        ws.freeze(cols=ws.row_values(6).index("Núm. estatus") + 1)
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    reqs = [{"unmergeCells": {"range": rg(kpi[0], kpi[-1] + 1, 1, 3)}}]
    k = 0
    while k < len(kpi):
        ini = kpi[k]
        fin = ini
        while fin + 1 in huecos:
            fin += 1
        if fin > ini:
            for r in (1, 2):
                reqs.append({"copyPaste": {"source": rg(ini, ini + 1, r, r + 1), "destination": rg(ini + 1, fin + 1, r, r + 1),
                                           "pasteType": "PASTE_FORMAT"}})
                reqs.append({"mergeCells": {"range": rg(ini, fin + 1, r, r + 1), "mergeType": "MERGE_ALL"}})
        k += 1
    ss.batch_update({"requests": reqs})
    print("  ✓ unidos:", [ce.col(j) for j in huecos], "· valores:", (ws.get("A3:Z3") or [[]])[0][:kpi[-1] + 1])


if __name__ == "__main__":
    main()
