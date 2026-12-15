"""Relevos en «Línea por área» (09/12/2026, pregunta de Silvia).

Si cambia el director (o cualquier puesto) de un área, el atraso se le cobra a quien estaba EN ESA SEMANA, aunque el
renglón siga abierto en «Seguimiento». Por eso «Línea por área» tiene la columna G «Desde (relevo)»:
  - al relevar a alguien NO se borra: se agrega un renglón con la misma área y puesto, el nombre nuevo y la fecha desde
    la que entra;
  - cada renglón de «Seguimiento» toma, por puesto, al de «Desde» más reciente que sea ≤ su «Semana»; vacío = desde
    siempre (todos los de antes del 09/12/2026).
Los borradores usan esas mismas columnas del renglón, así que también salen con quien estaba esa semana.

Este script agrega la columna G y cambia las 5 fórmulas (Director, Subdirector, Gerente, Coordinador y el respaldo de
«Responsable (ejecutivo)»). Idempotente.  python relevos.py --hoja <id> [--probar]
"""
import argparse
import re
import sys

LIN = "'Línea por área'"
DESDE = "Desde (relevo)"
COL_DESDE = "G"
NOTA = ("Solo para relevos. Si cambia la persona de un puesto, NO borres a la anterior: agrega un renglón con la misma "
        "área y puesto, el nombre nuevo y aquí la fecha desde la que entra. Los atrasos de antes de esa fecha se le "
        "siguen cobrando a la anterior (aunque sigan abiertos en \"Seguimiento\"); los de esa semana en adelante, a la "
        "nueva. Vacío = desde siempre.")

_VIEJO = re.compile(
    r"INDEX\(FILTER\('Línea por área'!\$C\$4:\$C\$60;'Línea por área'!\$A\$4:\$A\$60=ar;"
    r"'Línea por área'!\$B\$4:\$B\$60=\"(\w+)\"\);1\)")


def busca(puesto: str, sm: str = "sm") -> str:
    """El nombre de ese puesto en el área «ar» para la semana «sm» (el relevo más reciente que ya había entrado)."""
    g = f"{LIN}!${COL_DESDE}$4:${COL_DESDE}$60"
    return (f"INDEX(SORT(FILTER(HSTACK({LIN}!$C$4:$C$60;{g});{LIN}!$A$4:$A$60=ar;{LIN}!$B$4:$B$60=\"{puesto}\";"
            f"({g}=\"\")+({g}<={sm}));2;FALSE);1;1)")


def con_relevo(formula: str, semana: str) -> str:
    """Fórmula de responsable (MAP(lote;área;…;LAMBDA(l;ar;…)) que toma en cuenta «Desde». semana = rango de «Semana».
    Idempotente."""
    if f"${COL_DESDE}$4" in formula and "HSTACK" in formula:
        return formula
    assert len(_VIEJO.findall(formula)) == 1, "no encontré la búsqueda en «Línea por área»"
    m = re.search(r"MAP\(([^;]+);([^;]+);", formula)
    assert m and "LAMBDA(l;ar;" in formula, "la fórmula no empieza como MAP(lote;área;…;LAMBDA(l;ar;…"
    f = formula.replace(m.group(0), f"MAP({m.group(1)};{m.group(2)};{semana};", 1)
    f = f.replace("LAMBDA(l;ar;", "LAMBDA(l;ar;sm;", 1)
    return _VIEJO.sub(lambda x: busca(x.group(1)), f)


COLUMNAS = ["Director", "Subdirector", "Gerente", "Coordinador", "Responsable (ejecutivo)"]


def agregar_columna(ss, probar=False):
    """Agrega G «Desde (relevo)» a «Línea por área» (formato, validación y nota). Idempotente."""
    la = ss.worksheet("Línea por área")
    enc = la.row_values(3)
    if DESDE in enc:
        print("  «Línea por área»: ya tiene", DESDE)
    else:
        assert len(enc) <= 6, f"la columna {COL_DESDE} de «Línea por área» no está libre"
        print(f"  «Línea por área»: se agrega {COL_DESDE} «{DESDE}»")
        if not probar:
            if la.col_count < 7:
                la.add_cols(7 - la.col_count)
            la.update(values=[[DESDE]], range_name=f"{COL_DESDE}3", value_input_option="RAW")
            sid = la.id
            rg = lambda r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": 6, "endColumnIndex": 7}
            ss.batch_update({"requests": [
                # el encabezado, igual que el de al lado (F3)
                {"copyPaste": {"source": {"sheetId": sid, "startRowIndex": 2, "endRowIndex": 3, "startColumnIndex": 5,
                                          "endColumnIndex": 6}, "destination": rg(2, 3), "pasteType": "PASTE_FORMAT"}},
                {"repeatCell": {"range": rg(3, 60), "cell": {"userEnteredFormat": {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"}}},
                                "fields": "userEnteredFormat.numberFormat"}},
                {"setDataValidation": {"range": rg(3, 60), "rule": {"condition": {"type": "DATE_IS_VALID"}, "strict": True,
                                                                    "inputMessage": "Fecha desde la que entra esta persona al puesto (solo en relevos)."}}},
                {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": 6, "endIndex": 7},
                                               "properties": {"pixelSize": 120}, "fields": "pixelSize"}},
                {"updateCells": {"range": rg(2, 3), "rows": [{"values": [{"note": NOTA}]}], "fields": "note"}},
            ]})


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", required=True)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    import construir_evaluador as ce
    ss = ce.conectar(a.hoja)
    print(ss.title)
    agregar_columna(ss, a.probar)
    seg = ss.worksheet("Seguimiento")
    e6 = seg.row_values(6)
    f6 = seg.get_values("A6:CZ6", value_render_option="FORMULA")[0]
    sem = ce.col(e6.index("Semana"))
    cambios = []
    for t in COLUMNAS:
        j = e6.index(t)
        nueva = con_relevo(f6[j], f"{sem}7:{sem}")
        if nueva != f6[j]:
            cambios.append({"range": f"{ce.col(j)}6", "values": [[nueva]]})
    print(f"  fórmulas por cambiar: {len(cambios)} de {len(COLUMNAS)}")
    if not a.probar and cambios:
        seg.batch_update(cambios, value_input_option="USER_ENTERED")
    print("✓ probado (sin cambios)" if a.probar else "✓ aplicado")


if __name__ == "__main__":
    sys.exit(main())
