"""08/12/2026 · Evidencia obligatoria para perdonar («¿Se multa?» = «No» o «Una parte»).

En «Seguimiento»:
  - «Evidencia» (a la vista, después de «Días que perdono»): con «No» o «Una parte», una liga a la página de la micro
    página donde Silvia sube los archivos («Subir evidencia», o «✓ N archivo(s)» cuando ya hay). Fórmula.
  - «Archivos de evidencia» (oculta, informativa): cuántos archivos hay. La escribe la micro página al subir o al abrir
    la liga (Evidencia.gs). Los archivos van a la carpeta de la semana: EVIDENCIAS/<LOTE>/.
  - «Qué no cuadra» pide la evidencia cuando se perdona sin archivos → Estado «Revisa: …»: no se cierra ni va a CH.
  - La dirección de la web app (Real o Pruebas) va en «Listas»!B1.

  python -I evidencia.py [--hoja <id>] [--probar]      (por defecto, PRUEBAS)
Idempotente: si ya tiene las columnas y la regla, no las repite.
"""
from __future__ import annotations

import argparse
import re
import sys
import time
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

REAL_ID = "1Cbyi92HjkVEB6rnvnrKXr-hU9PzY5CdYM6cnwVOV9sA"
WEBAPP = {  # deployments de la micro página (package.json)
    "REAL": "https://script.google.com/a/macros/ciudadmaderas.com/s/AKfycbwx7wHKI_WSlROtGb5lLJS6A4eLZvYmK4Y7fSLnQpkqYu-XrWtqhVL7De_4qauihmYF9w/exec",
    "PRUEBAS": "https://script.google.com/a/macros/ciudadmaderas.com/s/AKfycbx6uZntrTRfb1e5KWl7HeQj-CtlE3zRhKHNOXgLfytDVwp7E2SXzGgWDF0p-K4I74Lx/exec",
}
EV, NEV = "Evidencia", "Archivos de evidencia"
NOTA_EV = ("Obligatoria para perdonar («¿Se multa?» = «No» o «Una parte»). Da clic en «Subir evidencia»: se abre una "
           "página donde subes imágenes, PDF o correos guardados. Se guardan en la carpeta de la semana (EVIDENCIAS ▸ el lote). "
           "Sin evidencia, el renglón dice «Revisa» y no se cierra ni va a CH.")
NOTA_NEV = "Cuántos archivos de evidencia tiene el lote. Lo anota la página al subir (o al abrir la liga)."
MENSAJE = '"sube la evidencia de la justificación: da clic en ""Subir evidencia"" (columna ""Evidencia"")."'
ULTIMO = '"escribe en ""Comentario"" cuál fue la justificación.";""'
RE_PARAMS = re.compile(r";LAMBDA\(l;av;co;x;ju;pe;dn;cm;ar;((?:\w+;)*)")


def url_de(hoja_id: str) -> str:
    return WEBAPP["REAL" if hoja_id == REAL_ID else "PRUEBAS"]


def con_evidencia(formula: str, ev: str) -> str:
    """«Qué no cuadra» que pide la evidencia al perdonar (ev = rango de «Archivos de evidencia»). Idempotente."""
    if "Subir evidencia" in formula:
        return formula.replace("📎 Subir evidencia", "Subir evidencia")   # sin el clip (08/12/2026)
    assert formula.count(ULTIMO) == 1, "no encontré el final de «Qué no cuadra»"
    m = RE_PARAMS.search(formula)
    assert m and len(RE_PARAMS.findall(formula)) == 1, "no encontré los parámetros de «Qué no cuadra»"
    formula = formula[:m.start()] + f";{ev};LAMBDA(l;av;co;x;ju;pe;dn;cm;ar;{m.group(1)}ev;" + formula[m.end():]
    return formula.replace(ULTIMO, ULTIMO[:-2] + f'IF(AND(OR(x="No";x="Una parte");N(ev)=0);{MENSAJE};"")')


def formula_evidencia(r6) -> str:
    """r6(nombre) → rango abierto de la columna DESDE EL ENCABEZADO (p. ej. 'C6:C').

    Sin VSTACK: VSTACK le quita la liga a HYPERLINK (probado el 08/12/2026). Por eso el MAP empieza en el renglón 6 y
    ahí mismo devuelve el encabezado («Lote» en el renglón 6 = es el encabezado).
    """
    return ('=MAP(' + ";".join(r6(n) for n in ("Semana", "Lote", "Estatus CRM", "¿Se multa?", NEV)) +
            ';LAMBDA(se;l;es;x;nv;IF(l="Lote";"Evidencia";IF(OR(l="";AND(x<>"No";x<>"Una parte"));"";'
            "HYPERLINK('Listas'!$B$1&\"?evidencia=1&s=\"&TEXT(se;\"yyyy-mm-dd\")&\"&l=\"&ENCODEURL(l)&\"&e=\"&ENCODEURL(es);"
            'IF(N(nv)>0;"✓ "&nv&IF(N(nv)=1;" archivo";" archivos");"Subir evidencia"))))))')   # «n» no: choca con N()


def main():
    import construir_evaluador as ce
    import eliminar as el
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet("Seguimiento")
    sid, F1, FN = ws.id, 7, 5000
    enc = ws.row_values(6)
    falta = [c for c in (EV, NEV) if c not in enc]
    print(f"«{ss.title}» · faltan columnas: {falta or 'ninguna'} · web app: {'REAL' if a.hoja == REAL_ID else 'PRUEBAS'}")
    if "Días que perdono" not in enc or "Núm. estatus" not in enc:
        sys.exit("No encontré «Días que perdono» o «Núm. estatus»: no toco nada.")
    est_antes = Counter(r[0] if r else "" for r in ws.get(f"{ce.col(enc.index('Estado'))}7:{ce.col(enc.index('Estado'))}{FN}"))
    if a.probar:
        return

    if "Listas" not in [w.title for w in ss.worksheets()]:
        el.pestanas(ss)
    li = ss.worksheet("Listas")
    if li.col_count < 2:
        li.add_cols(2 - li.col_count)
    li.update(values=[[url_de(a.hoja)]], range_name="B1", value_input_option="RAW")

    ins = lambda i: {"insertDimension": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                         "inheritFromBefore": True}}
    if NEV not in enc:                       # primero la de la derecha, para no mover la otra
        i = enc.index("Núm. estatus")
        ss.batch_update({"requests": [ins(i)]})
        ws.update(values=[[NEV]], range_name=f"{ce.col(i)}6", value_input_option="RAW")
        enc = ws.row_values(6)
    if EV not in enc:
        i = enc.index("Días que perdono") + 1
        ss.batch_update({"requests": [ins(i)]})
        enc = ws.row_values(6)
        enc[i] = EV
    I = {n: k for k, n in enumerate(enc) if n}
    r = lambda n: f"{ce.col(I[n])}{F1}:{ce.col(I[n])}"
    r6 = lambda n: f"{ce.col(I[n])}6:{ce.col(I[n])}"
    ws.update(values=[[formula_evidencia(r6)]], range_name=f"{ce.col(I[EV])}6", value_input_option="USER_ENTERED")

    cq = ce.col(I["Qué no cuadra"])
    actual = ws.get(f"{cq}6", value_render_option="FORMULA")[0][0]
    nueva = con_evidencia(actual, r(NEV))
    if nueva != actual:
        ws.update(values=[[nueva]], range_name=f"{cq}6", value_input_option="USER_ENTERED")

    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    meta = ss.fetch_sheet_metadata(params={"fields": "sheets(properties.sheetId,protectedRanges(description,range))"})
    prot = next(h.get("protectedRanges", []) for h in meta["sheets"] if h["properties"]["sheetId"] == sid)
    ya_prot = any(p["range"].get("startColumnIndex") == I[EV] and p.get("description") == "Lo calcula la hoja" for p in prot)
    reqs = [
        {"setDataValidation": {"range": rg(I[EV], I[EV] + 1, 5, FN)}},     # no hereda la de «Días que perdono»
        {"setDataValidation": {"range": rg(I[NEV], I[NEV] + 1, 5, FN)}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": I[EV], "endIndex": I[EV] + 1},
                                       "properties": {"pixelSize": 150, "hiddenByUser": False}, "fields": "pixelSize,hiddenByUser"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": I[NEV], "endIndex": I[NEV] + 1},
                                       "properties": {"pixelSize": 80, "hiddenByUser": True}, "fields": "pixelSize,hiddenByUser"}},
        {"repeatCell": {"range": rg(I[EV], I[EV] + 1, 6, FN), "cell": {"userEnteredFormat": {
            "horizontalAlignment": "CENTER", "textFormat": {"bold": True, "fontSize": 10}}},
            "fields": "userEnteredFormat(horizontalAlignment,textFormat.bold,textFormat.fontSize)"}},
        {"updateCells": {"range": rg(I[EV], I[EV] + 1, 5, 6), "rows": [{"values": [{"note": NOTA_EV}]}], "fields": "note"}},
        {"updateCells": {"range": rg(I[NEV], I[NEV] + 1, 5, 6), "rows": [{"values": [{"note": NOTA_NEV}]}], "fields": "note"}},
        # «Subir evidencia» en ámbar (falta), «✓ …» en verde
        {"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rg(I[EV], I[EV] + 1, 6, FN)], "booleanRule": {
            "condition": {"type": "TEXT_STARTS_WITH", "values": [{"userEnteredValue": "Subir evidencia"}]},
            "format": {"backgroundColor": ce.rgb("FFF1CC"), "textFormat": {"foregroundColor": ce.rgb("7A5600")}}}}}},
        {"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rg(I[EV], I[EV] + 1, 6, FN)], "booleanRule": {
            "condition": {"type": "TEXT_STARTS_WITH", "values": [{"userEnteredValue": "✓"}]},
            "format": {"backgroundColor": ce.rgb("DFF1E5"), "textFormat": {"foregroundColor": ce.rgb("1E6B3A")}}}}}},
    ]
    if ya_prot:                              # ya se había corrido: no repetir formatos ni notas
        reqs = reqs[:4]
    else:
        reqs.append({"addProtectedRange": {"protectedRange": {"range": rg(I[EV], I[EV] + 1, 5, FN),
                                                              "description": "Lo calcula la hoja", "editors": {"users": ce.EDITORES}}}})
    ss.batch_update({"requests": reqs})

    time.sleep(3)
    enc = ws.row_values(6)
    v = ws.get(f"A7:{ce.col(len(enc) - 1)}{FN}")
    g = lambda f, n: f[enc.index(n)] if len(f) > enc.index(n) else ""
    est = Counter(g(f, "Estado") for f in v)
    errores = sum(1 for f in v for x in f if re.match(r"^#(N/A|REF!|NAME\?|VALUE!|ERROR!|DIV/0!)", str(x)))
    print(f"  ✓ «{EV}» en {ce.col(enc.index(EV))} · «{NEV}» en {ce.col(enc.index(NEV))} (oculta) · celdas con error {errores}")
    print(f"  «Evidencia»: {dict(Counter(g(f, EV)[:12] for f in v if g(f, 'Lote')))}")
    cambios = {k: (est_antes.get(k, 0), est.get(k, 0)) for k in set(est_antes) | set(est) if est_antes.get(k, 0) != est.get(k, 0)}
    print(f"  Estados que cambiaron (antes → después): {cambios or 'ninguno'}")


if __name__ == "__main__":
    main()
