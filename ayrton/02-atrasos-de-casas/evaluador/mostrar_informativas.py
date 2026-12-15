"""07/12/2026: de las columnas que estaban ocultas (después de «En CH») se muestran solo las de A_LA_VISTA, con encabezado azul claro y la leyenda
«DATOS INFORMATIVOS» arriba, para que se note que son de consulta y no hace falta revisarlas.

  python -I mostrar_informativas.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
Lee los encabezados de la hoja misma (sirve igual en Pruebas y en la Real aunque tengan columnas distintas).
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402
import hoja_simple as hs  # noqa: E402

AZUL_FONDO, AZUL_TEXTO, AZUL_LEYENDA = ce.rgb("DCE8F5"), ce.rgb("2F5C8A"), ce.rgb("EEF4FB")
# Solo estas quedan a la vista (07/12/2026, el usuario): la línea de responsables y cuánto se le cobró a cada uno.
# En la Real las multas por puesto se llaman «Multa …»; en Pruebas, «Cobro …».
PUESTOS = ("director", "subdirector", "gerente", "coordinador", "ejecutivo")
# 08/12/2026 (el usuario): también Registrado en CH, Tipo, Entrada al estatus, Topográfico, Contrato, ID lote y el comentario.
A_LA_VISTA = {"Registrado en CH", "Tipo", "Entrada al estatus", "Topográfico", "Contrato", "ID lote",
              "Comentario completo del último movimiento", "Núm. estatus", "Director", "Subdirector", "Gerente", "Coordinador"} | {f"{x} {p}" for x in ("Multa", "Cobro") for p in PUESTOS}
LEYENDA = "DATOS INFORMATIVOS · de dónde salen los cálculos. Solo de consulta: no hace falta revisarlos."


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
    while enc and not enc[-1]:
        enc.pop()
    desde, hasta = enc.index("En CH") + 1, len(enc)
    ver = [i for i in range(desde, hasta) if enc[i] in A_LA_VISTA and not (enc[i] == "Multa ejecutivo" and "Cobro ejecutivo" in enc)]
    print(f"«{ss.title}» · informativas {ce.col(desde)}–{ce.col(hasta - 1)}: a la vista {len(ver)} → "
          + ", ".join(f"{ce.col(i)} {enc[i]}" for i in ver))
    if a.probar:
        return
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    ws.batch_clear([f"{ce.col(desde)}5:{ce.col(hasta - 1)}5"])
    ws.update(values=[[LEYENDA]], range_name=f"{ce.col(ver[0])}5", value_input_option="RAW")
    reqs = [
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": desde, "endIndex": hasta},
                                       "properties": {"hiddenByUser": True}, "fields": "hiddenByUser"}},
        {"updateBorders": {"range": rg(desde, hasta, 4, hs.FN), "left": {"style": "NONE"}}},
    ] + [
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                       "properties": {"hiddenByUser": False}, "fields": "hiddenByUser"}} for i in ver
    ] + [
        fmt(rg(desde, hasta, 5, 6), {"backgroundColor": AZUL_FONDO, "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE",
                                     "wrapStrategy": "WRAP", "textFormat": {"bold": False, "fontSize": 8, "fontFamily": "Arial",
                                                                            "foregroundColor": AZUL_TEXTO}},
            "backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat"),
        fmt(rg(desde, hasta, 4, 5), {"backgroundColor": AZUL_LEYENDA, "horizontalAlignment": "LEFT", "verticalAlignment": "BOTTOM",
                                     "wrapStrategy": "OVERFLOW_CELL", "textFormat": {"bold": True, "italic": True, "fontSize": 8,
                                                                                     "fontFamily": "Arial", "foregroundColor": AZUL_TEXTO}},
            "backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat"),
        # línea divisoria azul entre lo de Silvia y lo informativo
        {"updateBorders": {"range": rg(ver[0], ver[0] + 1, 4, hs.FN), "left": {"style": "SOLID_MEDIUM", "color": AZUL_TEXTO}}},
    ]
    ss.batch_update({"requests": reqs})
    m = ss.fetch_sheet_metadata(params={"ranges": [f"'{hs.HOJA}'!A1:{ce.col(hasta)}1"],
                                        "fields": "sheets(data.columnMetadata(hiddenByUser))"})
    ocultas = sum(1 for c in m["sheets"][0]["data"][0]["columnMetadata"][:hasta] if c.get("hiddenByUser"))
    print(f"  ✓ a la vista {hasta - desde - ocultas} informativas · ocultas {ocultas}")


if __name__ == "__main__":
    main()
