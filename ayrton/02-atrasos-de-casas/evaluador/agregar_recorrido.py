"""Migración 08/12/2026: «Núm. estatus» y «Recorrido por estatus» en una «Seguimiento» que ya existe.

- Dos columnas nuevas antes de «Director» (en lo informativo, encabezado azul): «Núm. estatus» a la vista y
  «Recorrido por estatus» oculta (texto largo; lo dibuja «🔎 Ver historial del lote»).
- Llena los renglones que ya existían: el número sale del nombre del estatus y el recorrido del historial que ya bajó
  `dl casas history` (0 peticiones al CRM), con la misma función del motor (recorridos_locales.js → Logica.recorrido).
  Lo que no esté en el historial local lo llena el motor la próxima vez que genere esa semana.
- Idempotente: si las columnas ya están, solo vuelve a llenar lo vacío. Con --rehacer reescribe todos los recorridos.
- Candado (08/12/2026): si el recorrido no llega al estatus del atraso, el historial local es viejo (pasó con la copia
  del 30/11: 13 de 21 renglones de la Real se quedaban un estatus antes). Esa celda se deja vacía, no incompleta.
  Antes de correrlo: `dl casas history --lots-file <lotes de la hoja>`.

  python -I agregar_recorrido.py [--hoja <id>] [--probar] [--rehacer]      (por defecto, PRUEBAS)
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import subprocess
import sys
import tempfile
import unicodedata
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import construir_evaluador as ce  # noqa: E402
import hoja_simple as hs  # noqa: E402

NUM, REC = "Núm. estatus", "Recorrido por estatus"
NOTA_NUM, NOTA_REC = hs.NOTAS[NUM], hs.NOTAS[REC]
NODE = None


def norm(t) -> str:
    t = unicodedata.normalize("NFD", str(t or ""))
    return " ".join("".join(c for c in t if unicodedata.category(c) != "Mn").upper().split())


def llega(recorrido: str, estatus: str) -> bool:
    """¿El recorrido tiene la entrada al estatus del atraso?"""
    e = norm(estatus)
    return bool(e) and any(re.search(r"→ (\d+ )?" + re.escape(e) + r"( ·|$)", l) for l in recorrido.splitlines())


def fecha(v) -> dt.date | None:
    s = str(v or "").strip()
    for f in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s[:10], f).date()
        except ValueError:
            pass
    return None


def node() -> str:
    for c in (os.environ.get("NODE"), "node"):
        if c:
            try:
                subprocess.run([c, "--version"], capture_output=True, check=True)
                return c
            except (OSError, subprocess.CalledProcessError):
                pass
    sys.exit("No encontré node (corre antes: eval \"$(fnm env --shell bash)\").")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    ap.add_argument("--rehacer", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    ws = ss.worksheet(hs.HOJA)
    sid = ws.id
    enc = ws.row_values(6)
    ya = NUM in enc and REC in enc
    if not ya and "Director" not in enc:
        sys.exit("No encontré la columna «Director»: no toco nada.")
    d = enc.index("Director")
    print(f"«{ss.title}» · columnas ya puestas: {ya}" + ("" if ya else f" · se insertan en {ce.col(d)}–{ce.col(d + 1)}, antes de «Director»"))

    datos = ws.get(f"A7:{ce.col(len(enc) - 1)}{hs.FN}")
    ix = {n: enc.index(n) for n in ("Semana", "Lote", "Estatus CRM", "ID proceso", "Estado")}
    val = lambda f, n: f[ix[n]] if len(f) > ix[n] else ""
    renglones = [(i, f) for i, f in enumerate(datos) if str(val(f, "Lote")).strip()]
    estados_antes = Counter(val(f, "Estado") for _, f in renglones)
    hoy = dt.date.today()
    entrada = {"renglones": [], "festivos": []}
    try:
        for r in ss.worksheet("Inhábiles").get_all_values():
            for x in r:
                if fecha(x):
                    entrada["festivos"].append(fecha(x).isoformat())
    except Exception:  # noqa: BLE001
        pass
    for i, f in renglones:
        s = fecha(val(f, "Semana"))
        if s and str(val(f, "ID proceso")).strip():
            entrada["renglones"].append({"fila": i, "idProceso": str(val(f, "ID proceso")).strip(),
                                         "corte": min(s + dt.timedelta(days=4), hoy).isoformat()})
    with tempfile.TemporaryDirectory() as t:
        e, o = Path(t) / "e.json", Path(t) / "o.json"
        e.write_text(json.dumps(entrada), encoding="utf-8")
        r = subprocess.run([node(), str(Path(__file__).with_name("recorridos_locales.js")), str(e), str(o)],
                           capture_output=True, text=True, encoding="utf-8")
        if r.returncode:
            sys.exit("recorridos_locales.js falló:\n" + r.stderr[-2000:])
        print("  " + r.stdout.strip())
        res = json.loads(o.read_text(encoding="utf-8"))
    numeros, recorridos = res["numeros"], res["recorridos"]
    por_fila = dict(renglones)
    viejos = [k for k, v in recorridos.items() if v and not llega(v, val(por_fila[int(k)], "Estatus CRM"))]
    for k in viejos:
        recorridos[k] = ""
    print(f"  historial viejo (el recorrido no llega al estatus del atraso; se deja vacío): {len(viejos)}")
    nums = {i: numeros.get(norm(val(f, "Estatus CRM")), "") for i, f in renglones}
    print(f"  renglones {len(renglones)} · con número {sum(1 for v in nums.values() if v != '')} · "
          f"con recorrido {sum(1 for v in recorridos.values() if v)} · números: {dict(Counter(nums.values()))}")
    if a.probar:
        return

    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    if not ya:
        ss.batch_update({"requests": [
            {"insertDimension": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": d, "endIndex": d + 2},
                                 "inheritFromBefore": False}}]})
        ws.update(values=[[NUM, REC]], range_name=f"{ce.col(d)}6", value_input_option="RAW")
        enc = ws.row_values(6)
    cn, cr = enc.index(NUM), enc.index(REC)
    # lo vacío se llena; lo que ya trae algo (del motor) no se toca
    actuales = ws.get(f"{ce.col(cn)}7:{ce.col(cn)}{hs.FN}"), ws.get(f"{ce.col(cr)}7:{ce.col(cr)}{hs.FN}")
    act = lambda k, i: (actuales[k][i][0] if i < len(actuales[k]) and actuales[k][i] else "")
    n_fin = max((i for i, _ in renglones), default=-1) + 1
    col_n = [[act(0, i) or nums.get(i, "")] for i in range(n_fin)]
    col_r = [[recorridos.get(str(i), "") if a.rehacer else (act(1, i) or recorridos.get(str(i), ""))] for i in range(n_fin)]
    if n_fin:
        ws.batch_update([{"range": f"{ce.col(cn)}7:{ce.col(cn)}{6 + n_fin}", "values": col_n},
                         {"range": f"{ce.col(cr)}7:{ce.col(cr)}{6 + n_fin}", "values": col_r}], value_input_option="RAW")
    fmt = lambda c, f, campos: {"repeatCell": {"range": rg(c, c + 1, 6, hs.FN), "cell": {"userEnteredFormat": f},
                                               "fields": "userEnteredFormat(" + campos + ")"}}
    ss.batch_update({"requests": [
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": cn, "endIndex": cn + 1},
                                       "properties": {"pixelSize": 70, "hiddenByUser": False}, "fields": "pixelSize,hiddenByUser"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": cr, "endIndex": cr + 1},
                                       "properties": {"pixelSize": 420, "hiddenByUser": True}, "fields": "pixelSize,hiddenByUser"}},
        fmt(cn, {"horizontalAlignment": "CENTER"}, "horizontalAlignment"),
        fmt(cr, {"wrapStrategy": "CLIP", "verticalAlignment": "TOP", "textFormat": {"fontSize": 8}},
            "wrapStrategy,verticalAlignment,textFormat.fontSize"),
        {"updateCells": {"range": rg(cn, cr + 1, 5, 6), "fields": "note",
                         "rows": [{"values": [{"note": NOTA_NUM if c == cn else NOTA_REC} for c in range(cn, cr + 1)]}]}},
    ]})
    enc2 = ws.row_values(6)
    datos = ws.get(f"A7:{ce.col(len(enc2) - 1)}{hs.FN}")
    e_ix = enc2.index("Estado")
    estados = Counter(f[e_ix] if len(f) > e_ix else "" for f in datos if len(f) > enc2.index("Lote") and str(f[enc2.index("Lote")]).strip())
    errores = sum(1 for f in datos for x in f if re.match(r"^#(N/A|REF!|NAME\?|VALUE!|ERROR!|DIV/0!)", str(x)))
    print(f"  ✓ {ce.col(cn)} «{NUM}» (a la vista) y {ce.col(cr)} «{REC}» (oculta) · celdas con error {errores} · "
          f"Estados iguales que antes: {estados == estados_antes}")
    if estados != estados_antes:
        print(f"    antes {dict(estados_antes)}\n    después {dict(estados)}")


if __name__ == "__main__":
    main()
