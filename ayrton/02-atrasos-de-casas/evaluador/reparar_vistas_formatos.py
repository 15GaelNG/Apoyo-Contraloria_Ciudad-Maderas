"""08/12/2026 (revisión integral): repara lo que se desacomodó al mover e insertar columnas en «Seguimiento».

1. Vistas de filtro: sus fórmulas personalizadas son texto y Google NO las ajusta al mover columnas («Pendientes» y
   «Listos para CH» seguían leyendo $O, que ahora es «¿Se multa?»). Se reescriben con la letra actual de «Estado».
2. Formatos condicionales de una sola columna que se estiraron al insertar una columna junto a ellos («Días que perdono»
   → también «Evidencia»; Sí/No/Una parte de «¿Se multa?» → también «Justificación»): se regresan a su columna.
  python -I reparar_vistas_formatos.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
"""
import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402

# reglas que deben quedar en UNA columna: la primera del rango (por la fórmula que usan)
SOLO_SU_COLUMNA = ("¿Se multa?", "Días que perdono")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet("Seguimiento")
    sid, enc = ws.id, ws.row_values(6)
    E = ce.col(enc.index("Estado"))
    m = ss.fetch_sheet_metadata(params={"fields": "sheets(properties.sheetId,conditionalFormats,filterViews)"})
    h = next(x for x in m["sheets"] if x["properties"]["sheetId"] == sid)
    reqs = []
    NUEVAS = {"Pendientes": f'=AND(${E}7<>"";LEFT(${E}7;7)<>"Cerrado")', "Listos para CH": f'=${E}7="Listo para CH"'}
    for fv in h.get("filterViews", []):
        if fv["title"] not in NUEVAS:
            continue
        specs = fv.get("filterSpecs", [])
        viejo = specs[0]["filterCriteria"]["condition"]["values"][0]["userEnteredValue"] if specs else ""
        if viejo == NUEVAS[fv["title"]]:
            continue
        print(f"  vista «{fv['title']}»: {viejo} → {NUEVAS[fv['title']]}")
        fv["filterSpecs"] = [{"columnIndex": enc.index("Estado"), "filterCriteria": {"condition": {"type": "CUSTOM_FORMULA",
                              "values": [{"userEnteredValue": NUEVAS[fv["title"]]}]}}}]
        fv.pop("criteria", None)
        reqs.append({"updateFilterView": {"filter": fv, "fields": "filterSpecs,criteria"}})
    for k, r in enumerate(h.get("conditionalFormats", [])):
        rg = r["ranges"][0]
        ini = enc[rg["startColumnIndex"]]
        if len(r["ranges"]) == 1 and rg["endColumnIndex"] - rg["startColumnIndex"] > 1 and ini in SOLO_SU_COLUMNA:
            print(f"  formato #{k} ({ini}): {ini}…{enc[rg['endColumnIndex'] - 1]} → solo {ini}")
            rg["endColumnIndex"] = rg["startColumnIndex"] + 1
            reqs.append({"updateConditionalFormatRule": {"sheetId": sid, "index": k, "rule": r}})
    print(f"«{ss.title}» · cambios: {len(reqs)}")
    if reqs and not a.probar:
        ss.batch_update({"requests": reqs})
        print("  ✓ aplicado")


if __name__ == "__main__":
    main()
