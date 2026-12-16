"""Compara un mes armado por el motor contra un reporte de Silvia (su Excel). Solo conteos y categorías: nunca nombres.

  eficiencia validar 2026 4 --contra "<…>/RESPALDO/04. REPORTE DE EFICIENCIA ABRIL 2026 - CASAS PREMIUM.xlsx" [--corte 2026-06-09]

- BASE: ventas emparejadas por ID ÚNICO (CLIENTE) + ID ASESOR; compara ESTATUS EXPEDIENTE, PROCESO ACTUAL y montos.
- ASESORES / COORDINADORES / GERENTES: por ID; compara ¿GENERÓ VENTAS?.
"""
from __future__ import annotations

from collections import Counter
from pathlib import Path

import openpyxl

HOJAS = {"ASESORES": "ID ASESOR", "COORDINADORES": "ID COORDINADOR", "GERENTES": "ID GERENTE"}


def _num(x):
    try:
        return float(str(x).replace(",", "").replace("$", ""))
    except (TypeError, ValueError):
        return None


def _id(v) -> str:
    n = _num(v)
    return str(int(n)) if n is not None else str(v or "").strip()


def _txt(v) -> str:
    return " ".join(str(v or "").strip().upper().split()).replace("SIMBOLICO", "SIMBÓLICO")


def leer(xlsx: Path) -> dict[str, list[dict]]:
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    out = {}
    for hoja in ("BASE", *HOJAS):
        it = wb[hoja].iter_rows(values_only=True)
        next(it)
        enc = [str(c).strip() if c else "" for c in next(it)]
        out[hoja] = [dict(zip(enc, r)) for r in it if r and any(x not in (None, "") for x in r[:5])]
    return out


def comparar(nuestro: dict[str, list[dict]], suyo: dict[str, list[dict]]) -> dict:
    res = {}
    sv = [f for f in suyo["BASE"] if _txt(f.get("ESTATUS EXPEDIENTE")) != "SIN VENTAS"]
    nv = [f for f in nuestro["BASE"] if f.get("idProceso")]
    por_par = {(str(f.get("ID ÚNICO (CLIENTE)")), _id(f.get("ID ASESOR"))): f for f in nv}
    por_cli = {str(f.get("ID ÚNICO (CLIENTE)")): f for f in nv}
    pares = [(s, por_par.get((str(s.get("ID ÚNICO (CLIENTE)")), _id(s.get("ID ASESOR")))) or por_cli.get(str(s.get("ID ÚNICO (CLIENTE)"))))
             for s in sv]
    hay = [(s, n) for s, n in pares if n]
    est = Counter((_txt(s.get("ESTATUS EXPEDIENTE")), _txt(n.get("ESTATUS EXPEDIENTE"))) for s, n in hay)
    proc = sum(_txt(s.get("PROCESO ACTUAL")) == _txt(n.get("PROCESO ACTUAL")) for s, n in hay)
    monto = sum(abs((_num(s.get("MONTO COMISIONABLE")) or 0) - (n.get("MONTO COMISIONABLE") or 0)) <= 1 for s, n in hay)
    res["BASE"] = {"ventas_silvia": len(sv), "ventas_nuestras": len(nv), "emparejadas": len(hay),
                   "estatus_igual": sum(v for (a, b), v in est.items() if a == b),
                   "estatus_difs": {f"{a} → {b}": v for (a, b), v in est.most_common() if a != b},
                   "proceso_actual_igual": proc, "monto_igual": monto}
    for hoja, col in HOJAS.items():
        s = {_id(r.get(col)): r for r in suyo[hoja] if r.get(col) not in (None, "")}
        n = {_id(r.get(col)): r for r in nuestro[hoja]}
        k = set(s) & set(n)
        g = Counter((_txt(s[i].get("¿GENERÓ VENTAS?")), _txt(n[i].get("¿GENERÓ VENTAS?"))) for i in k)
        res[hoja] = {"silvia": len(s), "nuestros": len(n), "en_ambos": len(k),
                     "genero_igual": sum(v for (a, b), v in g.items() if a == b),
                     "genero_difs": {f"{a} → {b}": v for (a, b), v in g.most_common(6) if a != b}}
    return res
