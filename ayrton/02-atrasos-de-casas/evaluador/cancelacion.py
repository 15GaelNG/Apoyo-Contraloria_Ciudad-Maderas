r'''08/12/2026 · «Cancelación a medias» (caso CMCROO-CIDH-081): el CRM registró «Cancelación de proceso» pero el lote sigue
en proceso y sumando días. En la hoja:
  - «Días de atraso» en rojo, con nota (la nota la escribe también el motor al volcar: Evaluador.notaCancelacion);
  - «Qué no cuadra» → Estado «Revisa: cancelación a medias…»: sin multa, sin borrador y sin CH, hasta que Silvia escriba
    en «Comentario» qué confirmó (sigue vivo) o lo pase a «Lotes excluidos» (está cancelado).
Detección: el último comentario del CRM («Comentario completo del último movimiento») empieza con «Cancelación de proceso».

  python -I cancelacion.py [--hoja <id>] [--probar] [--fecha LOTE=AAAA-MM-DD ...]      (por defecto, PRUEBAS)
--fecha: anota la fecha de la cancelación en «Último movimiento» de renglones que ya estaban (el motor la pone sola
en los nuevos). Se puede volver a correr.
'''
from __future__ import annotations

import argparse
import re
import sys
import time
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

RE_SHEETS = r'"^\s*cancelaci[oó]n de proceso"'
ROJO_FONDO, ROJO_TEXTO = "F8D7DA", "8A1C24"
MENSAJE = ('"cancelación a medias: el CRM registró ""Cancelación de proceso"""&IFERROR(" el "&REGEXEXTRACT(um;"el (\\d{2}/\\d{2}/\\d{4})");"")'
           '&", pero el lote sigue en proceso. Confírmalo con el área: si sigue vivo, escribe en ""Comentario"" qué te dijeron; '
           'si está cancelado, agrégalo a ""Lotes excluidos""."')
AREA = 'IF(ar="";"elige el área en la celda marcada de ""Área"" (flechita ▾).";'
PARAMS = ";LAMBDA(l;av;co;x;ju;pe;dn;cm;ar;"
ULTIMO = '"escribe en ""Comentario"" cuál fue la justificación.";""'


def con_cancelacion(formula: str, um: str, cc: str) -> str:
    """La fórmula de «Qué no cuadra» con la revisión de cancelación (um, cc = rangos de «Último movimiento» y del
    comentario completo). Si ya la tiene, la regresa igual."""
    if "cancelaci[oó]n de proceso" in formula:
        return formula
    for t in (PARAMS, AREA, ULTIMO):
        assert formula.count(t) == 1, t
    formula = formula.replace(PARAMS, f";{um};{cc}" + PARAMS + "um;cc;")
    formula = formula.replace(AREA, AREA + f'IF(AND(REGEXMATCH(LOWER(cc);{RE_SHEETS});TRIM(cm)="");{MENSAJE};')
    return formula.replace(ULTIMO, ULTIMO + ")")


def nota_cancelacion(ultimo, comentario) -> str:
    """Mismo texto que Evaluador.notaCancelacion (micro-pagina/src/atrasos/Evaluador.gs)."""
    if not re.match(r"^\s*cancelaci[oó]n de proceso", str(comentario or ""), re.I):
        return ""
    m = re.search(r"el (\d{2}/\d{2}/\d{4})", str(ultimo or ""))
    return ('Cancelación a medias: el CRM registró "Cancelación de proceso"' + (f" el {m.group(1)}" if m else "") +
            ', pero el lote sigue en proceso, en este estatus, y le siguen sumando días. Lo más probable es que nadie lo esté '
            'trabajando. No se avisa ni se multa hasta confirmarlo con el área: si sigue vivo, escribe en "Comentario" qué te '
            'dijeron; si está cancelado, agrégalo a la pestaña "Lotes excluidos".')


def regla(sid, i_dias, letra_cc, f1, fn):
    """«Días de atraso» en rojo cuando el último comentario del CRM es una cancelación."""
    import construir_evaluador as ce
    return {"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": [{"sheetId": sid, "startRowIndex": f1 - 1, "endRowIndex": fn, "startColumnIndex": i_dias, "endColumnIndex": i_dias + 1}],
        "booleanRule": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue":
            f'=REGEXMATCH(LOWER(${letra_cc}{f1});{RE_SHEETS})'}]},
            "format": {"backgroundColor": ce.rgb(ROJO_FONDO), "textFormat": {"foregroundColor": ce.rgb(ROJO_TEXTO), "bold": True}}}}}}


def main():
    import construir_evaluador as ce
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    ap.add_argument("--fecha", action="append", default=[])
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet("Seguimiento")
    sid, F1 = ws.id, 7
    v = ws.get_all_values()
    e = v[5]
    i = {n: k for k, n in enumerate(e) if n}
    L = lambda n: ce.col(i[n])
    rng = lambda n: f"{L(n)}{F1}:{L(n)}"
    filas = [(k + 1, dict(zip(e, r))) for k, r in enumerate(v) if k >= 6 and len(r) > 2 and r[2].strip()]
    antes = Counter(f.get("Estado") for _, f in filas)
    cc_n = "Comentario completo del último movimiento"
    casos = [(n, f) for n, f in filas if nota_cancelacion("", f.get(cc_n))]
    fq = ws.acell(f"{L('Qué no cuadra')}6", value_render_option="FORMULA").value
    nueva = con_cancelacion(fq, rng("Último movimiento"), rng(cc_n))
    meta = ss.fetch_sheet_metadata(params={"fields": "sheets(properties.sheetId,conditionalFormats)"})
    cfs = next(s for s in meta["sheets"] if s["properties"]["sheetId"] == sid).get("conditionalFormats", [])
    tiene_regla = any("cancelaci" in str(c) for c in cfs)
    print(f"«{ss.title}» · {len(filas)} renglones · casos: {[(f['Lote'], f.get('Estado')) for _, f in casos]}")
    print(f"  «Qué no cuadra»: {'ya la tiene' if nueva == fq else 'se agrega la revisión'} · regla roja: {'ya está' if tiene_regla else 'se agrega'}")
    if a.probar:
        return
    fechas = dict(x.split("=", 1) for x in a.fecha)
    for n, f in casos:
        if f["Lote"] in fechas:
            y, m, d = fechas[f["Lote"]].split("-")
            ws.update(values=[[f"Cancelación de proceso el {d}/{m}/{y} · el CRM no cerró el proceso"]],
                      range_name=f"{L('Último movimiento')}{n}", value_input_option="RAW")
            f["Último movimiento"] = f"el {d}/{m}/{y}"
    if nueva != fq:
        ws.update(values=[[nueva]], range_name=f"{L('Qué no cuadra')}6", value_input_option="USER_ENTERED")
    reqs = [] if tiene_regla else [regla(sid, i["Días de atraso"], L(cc_n), F1, ws.row_count)]
    for n, f in casos:
        reqs.append({"updateCells": {"range": {"sheetId": sid, "startRowIndex": n - 1, "endRowIndex": n,
                                               "startColumnIndex": i["Días de atraso"], "endColumnIndex": i["Días de atraso"] + 1},
                                     "rows": [{"values": [{"note": nota_cancelacion(f.get("Último movimiento"), f.get(cc_n))}]}],
                                     "fields": "note"}})
    import dias_a_cobrar as dc
    reqs.append({"updateCells": {"range": {"sheetId": sid, "startRowIndex": 5, "endRowIndex": 6, "startColumnIndex": i["Días de atraso"],
                                           "endColumnIndex": i["Días de atraso"] + 1}, "rows": [{"values": [{"note": dc.NOTA_TOTAL}]}],
                                 "fields": "note"}})
    ss.batch_update({"requests": reqs})
    time.sleep(3)
    v2 = ws.get_all_values()
    d = {k + 1: dict(zip(e, r)) for k, r in enumerate(v2) if k >= 6 and len(r) > 2 and r[2].strip()}   # por renglón
    despues = Counter(x.get("Estado") for x in d.values())
    errores = sum(1 for r in v2 for c in r if c.startswith("#"))
    print(f"  Estado antes {dict(antes)}\n  Estado después {dict(despues)} · errores {errores}")
    for n, f in casos:
        print(f"  {f['Lote']}: Estado «{d[n].get('Estado')}» · Qué no cuadra «{d[n].get('Qué no cuadra')[:90]}»")
    previo = dict(filas)
    otros = [x["Lote"] for n, x in d.items() if n not in dict(casos) and x.get("Estado") != previo.get(n, {}).get("Estado")]
    print("  ✓ ningún otro lote cambió" if not otros else f"  ⚠ cambiaron: {otros}")


if __name__ == "__main__":
    main()
