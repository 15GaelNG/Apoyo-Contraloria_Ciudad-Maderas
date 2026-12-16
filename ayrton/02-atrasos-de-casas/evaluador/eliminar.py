"""08/12/2026: opción «ELIMINAR» en «Área» de «Seguimiento».

- Pestaña oculta «Listas»: en A1, las áreas de «Línea por área» (sin repetir) + «ELIMINAR». La validación de «Área»
  apunta ahí, así que un área nueva en «Línea por área» aparece sola en la lista, como antes.
- Pestaña «Eliminados»: el registro de lo que se borró. La llena el menú de la hoja (onEdit en menu-hoja/src/Menu.gs) y
  la lee el motor (Evaluador.volcar) para no volver a meter esos lotes si se genera otra vez la semana.

  python -I eliminar.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402

LISTAS, ELIMINADOS = "Listas", "Eliminados"
ENC_ELIMINADOS = ["Cuándo", "Semana", "Área", "Lote", "Estatus CRM", "Estado al eliminar", "Quién"]
FORMULA_LISTA = ("=VSTACK(UNIQUE(FILTER('Línea por área'!A4:A60;TRIM('Línea por área'!A4:A60)<>\"\"));\"ELIMINAR\")")
MENSAJE = ("El área responsable. Las opciones salen de \"Línea por área\": si falta una, agrégala ahí con su gente. "
           "«ELIMINAR» borra el renglón (queda registro en la pestaña \"Eliminados\"; lo ya mandado a CH no se borra).")
NOTA_ELIMINADOS = ("Lo que se eliminó eligiendo «ELIMINAR» en «Área» de «Seguimiento». El sistema no vuelve a meter estos "
                   "lotes en su semana. Si quieres que regrese uno, borra aquí su renglón y genera otra vez la semana.")


def pestanas(ss):
    """Crea «Listas» (oculta) y «Eliminados» si faltan. Devuelve (listas, eliminados)."""
    t = {w.title: w for w in ss.worksheets()}
    li = t.get(LISTAS) or ss.add_worksheet(LISTAS, rows=80, cols=2)   # B1 = la web app (evidencia.py)
    li.update(values=[[FORMULA_LISTA]], range_name="A1", value_input_option="USER_ENTERED")
    el = t.get(ELIMINADOS)
    if not el:
        el = ss.add_worksheet(ELIMINADOS, rows=500, cols=len(ENC_ELIMINADOS))
        el.update(values=[ENC_ELIMINADOS], range_name="A1", value_input_option="RAW")
    ss.batch_update({"requests": [
        {"updateSheetProperties": {"properties": {"sheetId": li.id, "hidden": True}, "fields": "hidden"}},
        {"updateSheetProperties": {"properties": {"sheetId": el.id, "gridProperties": {"frozenRowCount": 1}},
                                   "fields": "gridProperties.frozenRowCount"}},
        {"repeatCell": {"range": {"sheetId": el.id, "startRowIndex": 0, "endRowIndex": 1}, "cell": {"userEnteredFormat": {
            "textFormat": {"bold": True}, "backgroundColor": ce.rgb("E3E7EA")}}, "fields": "userEnteredFormat(textFormat,backgroundColor)"}},
        {"updateCells": {"range": {"sheetId": el.id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 1},
                         "rows": [{"values": [{"note": NOTA_ELIMINADOS}]}], "fields": "note"}},
    ]})
    return li, el


def regla_area(rango):
    """La validación de «Área» (rango = el de la columna, renglón 7 en adelante)."""
    return {"setDataValidation": {"range": rango, "rule": {
        "condition": {"type": "ONE_OF_RANGE", "values": [{"userEnteredValue": f"='{LISTAS}'!$A$1:$A$80"}]},
        "strict": True, "showCustomUi": True, "inputMessage": MENSAJE}}}


def main():
    import hoja_simple as hs
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet(hs.HOJA)
    enc = ws.row_values(6)
    i = enc.index("Área")
    titulos = [w.title for w in ss.worksheets()]
    print(f"«{ss.title}» · «Área» en {ce.col(i)} · ya hay «{LISTAS}»: {LISTAS in titulos} · «{ELIMINADOS}»: {ELIMINADOS in titulos}")
    if a.probar:
        return
    li, _ = pestanas(ss)
    ss.batch_update({"requests": [regla_area({"sheetId": ws.id, "startRowIndex": 6, "endRowIndex": hs.FN,
                                              "startColumnIndex": i, "endColumnIndex": i + 1})]})
    opciones = [r[0] for r in li.get("A1:A80") if r and r[0]]
    actuales = {r[0] for r in ws.get(f"{ce.col(i)}7:{ce.col(i)}{hs.FN}") if r and r[0]}
    print(f"  ✓ opciones de «Área»: {opciones}")
    print(f"  áreas ya escritas que NO están en la lista: {sorted(actuales - set(opciones)) or 'ninguna'}")


if __name__ == "__main__":
    main()
