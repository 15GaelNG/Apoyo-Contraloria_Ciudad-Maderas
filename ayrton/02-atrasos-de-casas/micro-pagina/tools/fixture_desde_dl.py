"""Arma los datos de prueba de `npm test` desde las descargas de `dl` y el generador de Python.

Escribe en tests/fixtures/ (está en .gitignore: trae datos personales de clientes, no se sube):
  - en_proceso_<fecha>.json : las filas crudas de `dl casas in-process` de ese día
  - historiales.json        : `dl casas history`, agrupado por idProceso
  - esperado.json           : lo que da `generar_atrasos.py` para esa semana (filas por departamento)

Uso (con el Python del motor de Upgrade, que trae openpyxl):
  python -I tools/fixture_desde_dl.py --fecha 2026-11-27
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
import tomllib
from collections import defaultdict
from pathlib import Path

import openpyxl

AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parent
GENERADOR = RAIZ.parent / "01 Atrasos de casas" / "generador"
sys.path.insert(0, str(GENERADOR))
import generar_atrasos as ga  # noqa: E402


def valor(v):
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, dt.date):
        return v.isoformat()
    return v


def filas_xlsx(ruta: Path) -> list[dict]:
    ws = openpyxl.load_workbook(ruta, read_only=True, data_only=True).active
    it = ws.iter_rows(values_only=True)
    enc = [str(c) for c in next(it)]
    return [{k: valor(v) for k, v in zip(enc, f)} for f in it]


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--fecha", required=True, help="Día de la descarga de dl (AAAA-MM-DD)")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    cfg = tomllib.loads((GENERADOR / "config.toml").read_text(encoding="utf-8"))
    salida = RAIZ / "tests" / "fixtures"
    salida.mkdir(parents=True, exist_ok=True)

    ruta = Path(cfg["fuente_en_proceso"]) / args.fecha / "en_proceso.xlsx"
    filas = filas_xlsx(ruta)
    (salida / f"en_proceso_{args.fecha}.json").write_text(json.dumps(filas, ensure_ascii=False), encoding="utf-8")

    hist = defaultdict(list)
    for archivo in sorted(Path(cfg["fuente_historial"]).glob("????-??-??/historial.xlsx")):
        for f in filas_xlsx(archivo):
            hist[str(f["idProceso"])].append(f)
    (salida / "historiales.json").write_text(json.dumps(hist, ensure_ascii=False), encoding="utf-8")

    # Lo esperado: la misma cadena que generar_atrasos.main(), sin escribir archivos.
    dia = dt.date.fromisoformat(args.fecha)
    descargas = [(dia, ga.leer_descarga(ruta))]
    atrasos = ga.detectar(descargas, cfg)
    festivos = {dt.date.fromisoformat(f) for f in cfg.get("festivos", [])}
    r = ga.calcular(atrasos, cfg, ga.leer_historial(cfg), festivos)
    por_area = r["por_area"]
    esperado = {
        "revisar": sorted(a.lote for a in r["revisar"]),
        "rechazos": sorted([a.lote, det["dias_tramos"], len(det["eventos"])] if det else [a.lote, None, 0]
                           for a, _, det in r["rechazos"]),
        "obra": sorted(a.lote for l in por_area.values() for a in l if a.obra),
        "deptos": {},
    }
    for depto in ("CONTRALORIA", "JURIDICO", "ADMINISTRACION", "PROYECTOS"):
        filas_d = ga.filas_departamento(depto, por_area.get(depto, []), cfg)
        esperado["deptos"][depto] = {
            "lotes": sorted({a.lote for a in por_area.get(depto, [])}),
            "total": sum(f[9] for f in filas_d),
            "filas": [[valor(x) for x in f[:10]] for f in filas_d],
        }
    (salida / "esperado.json").write_text(json.dumps(esperado, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"Listo: {len(filas)} filas, {len(hist)} procesos con historial → {salida}")
    for d, v in esperado["deptos"].items():
        print(f"  {d:<15} {len(v['lotes']):>3} lotes · ${v['total']:,.2f}")


if __name__ == "__main__":
    main()
