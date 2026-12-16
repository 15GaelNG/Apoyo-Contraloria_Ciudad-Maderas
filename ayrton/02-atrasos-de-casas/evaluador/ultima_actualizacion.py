"""08/12/2026: recuadro «Última actualización» junto a los indicadores de «Seguimiento» (renglones 2 y 3) y «Eliminados»
protegida (solo la cuenta dueña: la escribe el sistema al elegir «ELIMINAR»).

La fecha y hora la escribe el motor (Evaluador.marcarActualizacion) en «Listas»!C1, en hora de Ciudad de México, al
volcar la semana y al actualizar «Hoy en el CRM». El recuadro va en la columna que sigue al último indicador.
  python -I ultima_actualizacion.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402

FORMULA = "=IF('Listas'!$C$1=\"\";\"—\";'Listas'!$C$1)"
NOTA = ("Cuándo actualizó el sistema esta hoja por última vez (hora de Ciudad de México): los lunes al agregar la semana "
        "y cada mañana al poner «Hoy en el CRM». Si no cambia en días, avisa a Contraloría.")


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
    usadas = [j for j, x in enumerate(fila2) if str(x).strip()]
    ya = "Última actualización" in fila2
    k = fila2.index("Última actualización") if ya else usadas[-1] + 1
    ultimo = usadas[-1] if not ya else usadas[-2]
    meta = ss.fetch_sheet_metadata(params={"ranges": ["Seguimiento!A2:Z3"], "fields": "sheets(merges)"})
    merges = [m for m in meta["sheets"][0].get("merges", []) if m["startRowIndex"] in (1, 2)]
    ini = next((m["startColumnIndex"] for m in merges if m["startColumnIndex"] <= ultimo < m["endColumnIndex"]), ultimo)
    print(f"«{ss.title}» · recuadro en {ce.col(k)}2:{ce.col(k)}3 (formato de {ce.col(ini)}) · ya estaba: {ya}")
    if a.probar:
        return
    li = ss.worksheet("Listas")
    if li.col_count < 3:
        li.add_cols(3 - li.col_count)
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    ws.update(values=[["Última actualización"], [FORMULA]], range_name=f"{ce.col(k)}2:{ce.col(k)}3", value_input_option="USER_ENTERED")
    el = ss.worksheet("Eliminados")
    pm = ss.fetch_sheet_metadata(params={"fields": "sheets(properties.sheetId,protectedRanges(protectedRangeId,range,description))"})
    prot = next(h.get("protectedRanges", []) for h in pm["sheets"] if h["properties"]["sheetId"] == el.id)
    reqs = [
        {"copyPaste": {"source": rg(ini, ini + 1, 1, 3), "destination": rg(k, k + 1, 1, 3), "pasteType": "PASTE_FORMAT"}},
        {"repeatCell": {"range": rg(k, k + 1, 2, 3), "cell": {"userEnteredFormat": {"textFormat": {"fontSize": 12}}},
                        "fields": "userEnteredFormat.textFormat.fontSize"}},
        {"updateCells": {"range": rg(k, k + 1, 1, 2), "rows": [{"values": [{"note": NOTA}]}], "fields": "note"}},
    ]
    if not any(not p["range"].get("startRowIndex") and "Solo el sistema" in p.get("description", "") for p in prot):
        reqs.append({"addProtectedRange": {"protectedRange": {"range": {"sheetId": el.id},
                                                              "description": "Solo el sistema escribe aquí (ELIMINAR en «Área»)",
                                                              "editors": {"users": ce.EDITORES}}}})
    ss.batch_update({"requests": reqs})
    print(f"  ✓ «Última actualización» en {ce.col(k)}2:{ce.col(k)}3 → {ws.get(f'{ce.col(k)}3')} · «Eliminados» protegida")


if __name__ == "__main__":
    main()
