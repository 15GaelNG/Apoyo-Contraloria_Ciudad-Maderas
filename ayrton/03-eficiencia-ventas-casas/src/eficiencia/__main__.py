"""Terminal de la app Eficiencia (la app de escritorio usa lo mismo por dentro).

  eficiencia foto 2026 11 [--corte AAAA-MM-DD]   congela el mes con las descargas que ya hay (no pide nada al CRM)
  eficiencia armar 2026 11                      arma el mes desde su foto: Excel + resultado.json (no pide nada)
  eficiencia semilla --no-aplican <xlsx> [--tabla-dr <csv>]   precarga excepciones y tabla DR en datos/
  eficiencia app                                abre el panel local

Solo imprime conteos: nunca nombres.
"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path


def _resumen(res: dict) -> None:
    print(f"Mes {res['mes']}: ventas {res['ventas']} (de {res['ventas_del_mes']}; fuera por migración "
          f"{res['fuera_por_migracion']}; +{res['agregados_por_excepcion']} / -{res['quitados_por_excepcion']} por excepción)")
    print(f"BASE: {res['renglones_base']} renglones · con venta {res['asesores_con_venta']} asesores · "
          f"pendientes {res['pendientes']['renglones']} renglones ({res['pendientes']['lotes']} lotes)")
    print("Estatus:", res["estatus"])
    print("Asesores:", res["asesores"])
    print("Coordinadores:", res["coordinadores"])
    print("Gerentes:", res["gerentes"])
    print("Subdirectores:", res["subdirectores"])
    print(f"Monto total (comisionable): ${res['monto_comisionable']:,.2f}")
    print("Excepciones aplicadas:", res["excepciones_aplicadas"])
    for a in res["avisos"]:
        print("  AVISO:", a)
    print("Excel:", res["excel"])


def main(argv: list[str] | None = None) -> None:
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(prog="eficiencia", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    for n in ("foto", "armar"):
        p = sub.add_parser(n)
        p.add_argument("anio", type=int)
        p.add_argument("mes", type=int)
        p.add_argument("--corte", type=dt.date.fromisoformat)
    p = sub.add_parser("publicar")
    p.add_argument("anio", type=int)
    p.add_argument("mes", type=int)
    v = sub.add_parser("validar")
    v.add_argument("anio", type=int)
    v.add_argument("mes", type=int)
    v.add_argument("--contra", type=Path, required=True)
    v.add_argument("--corte", type=dt.date.fromisoformat)
    c = sub.add_parser("crear-sheet")
    c.add_argument("--titulo", default="Eficiencia Casas")
    s = sub.add_parser("semilla")
    s.add_argument("--no-aplican", type=Path)
    s.add_argument("--tabla-dr", type=Path)
    sub.add_parser("app")
    a = ap.parse_args(argv)

    from .config import cargar
    cfg = cargar()
    if a.cmd == "foto":
        from . import foto
        f = foto.tomar(cfg, a.anio, a.mes, a.corte)
        print("Foto:", foto.resumen(f))
    elif a.cmd == "armar":
        from .casas import reporte
        r = reporte.generar(cfg, a.anio, a.mes, corte=a.corte)
        _resumen(r["resumen"])
    elif a.cmd == "validar":
        import json
        from .casas import reporte, validar
        r = reporte.armar(cfg, a.anio, a.mes, corte=a.corte)
        res = validar.comparar({"BASE": r["base"], **r["tabs"]}, validar.leer(a.contra))
        print(f"corte {a.corte or 'el de la foto'} · al corte: {r['res'].get('al_corte', {})}")
        print(json.dumps(res, ensure_ascii=False, indent=1))
    elif a.cmd == "crear-sheet":
        from . import cuenta, excepciones, foto, hojas
        from .casas import tabla_dr
        gc = cuenta.cliente(cfg.token)
        sid = hojas.crear(gc, a.titulo)
        libro = hojas.Libro(gc, sid)
        exc, _, _ = excepciones.cargar(cfg.datos)
        nombres = {}
        for m in sorted((cfg.salida / "meses").glob("*/foto.json.gz"), reverse=True)[:1]:
            anio, mes = map(int, m.parent.name.split("-"))
            nombres = {u: (d.get("nombre") or "").strip().upper() for u, d in foto.cargar(cfg, anio, mes)["usuarios"].items()}
        print("Sembrado:", libro.sembrar(exc, nombres, tabla_dr.leer(cfg.datos)))
        print(f"Sheet creado: {sid}\n  {libro.url}\n  Pon el ID en config.local.toml → [sheet] id")
    elif a.cmd == "publicar":
        from . import cuenta, hojas
        from .casas import reporte
        if not cfg.sheet_id:
            raise SystemExit("Falta [sheet] id en config.local.toml")
        libro = hojas.Libro(cuenta.cliente(cfg.token), cfg.sheet_id)
        print("Del Sheet:", libro.bajar(cfg.datos))
        r = reporte.generar(cfg, a.anio, a.mes)
        res = r["resumen"]
        libro.publicar_mes(res["mes"], r["tablas"], hojas.fila_meses(res, cfg.persona), res["lista_pendientes"])
        _resumen(res)
        print("Publicado en:", libro.url)
    elif a.cmd == "semilla":
        from . import excepciones
        from .casas import tabla_dr
        if a.no_aplican:
            exc, _, _ = excepciones.cargar(cfg.datos)
            ya = {(e.tipo, e.id) for e in exc}
            nuevas = [e for e in excepciones.semilla_no_aplican(a.no_aplican, cfg.persona) if (e.tipo, e.id) not in ya]
            import json
            p = excepciones.archivo(cfg.datos)
            pend = json.loads(p.read_text(encoding="utf-8")).get("pendientes", []) if p.is_file() else []
            excepciones.guardar(cfg.datos, exc + nuevas, pend)
            print(f"Excepciones: {len(exc)} que ya estaban + {len(nuevas)} nuevas → {p}")
        if a.tabla_dr:
            import csv
            with a.tabla_dr.open(encoding="utf-8-sig", newline="") as f:
                filas = list(csv.DictReader(f))
            print(f"Tabla DR: {len(filas)} subdirectores → {tabla_dr.guardar(cfg.datos, filas)}")
    elif a.cmd == "app":
        from .app import servidor
        servidor.servir(cfg)


if __name__ == "__main__":
    main()
