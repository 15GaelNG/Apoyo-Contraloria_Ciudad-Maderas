"""Arma la carpeta «Instalar Bitacora» para subirla a Drive (compartida SOLO con el correo de quien instala).

    python tools/empaquetar.py                                   paquete normal (libro real de Bere)
    python tools/empaquetar.py --prueba <ID copia> --nombre "…"  MODO PRUEBA: lee y publica en esa copia

Queda FUERA del repo, en «…/DISPERSION DE COMISIONES UPGRADE/paquete_bitacora/Instalar Bitacora/», porque lleva
las llaves de solo lectura y la credencial de Google. Lista blanca: si algo más aparece en la carpeta, se borra.
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path

MOTOR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MOTOR / "src"))
from bitacora import config  # noqa: E402

DESTINO = MOTOR.parent / "paquete_bitacora" / "Instalar Bitacora"
LLAVES = Path.home() / ".ssh"
HAR_PAGINA = MOTOR.parent / "recursos" / "dispersion_pagina.har"   # fuera del repo (tools/har_limpio.py)

LEEME = """Bitácora Upgrade: instalación
==============================

1. Doble clic en «instalar.cmd».
   Si Windows pregunta si quieres ejecutarlo, elige «Ejecutar» (lo preparó Ayrton).
2. Sigue la ventana: revisa tu computadora y presiona «Instalar».
3. Al terminar, presiona «Abrir Bitácora» y sigue sus pasos (conectar Google y Neodata).

Tarda unos 10 minutos. No pide permisos de administrador.
Las llaves y la credencial de esta carpeta se mueven solas a su lugar: no las compartas con nadie más.
"""


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--prueba", metavar="ID", help="ID de la COPIA del libro de Bere (modo prueba)")
    ap.add_argument("--nombre", default="", help="nombre de la copia, para mostrarlo en el instalador")
    a = ap.parse_args()

    cfg = config.cargar()
    if a.prueba and a.prueba == cfg.bere_sheet_id_real:
        raise SystemExit("Ese ID es el libro REAL de Bere: el modo prueba necesita el de una COPIA.")
    fuentes = {
        "instalar.cmd": MOTOR / "tools" / "instalar.cmd",
        "instalar.ps1": MOTOR / "tools" / "instalar.ps1",
        "bitacora_motor": LLAVES / "bitacora_motor",
        "bitacora_downloader": LLAVES / "bitacora_downloader",
        "cliente_oauth.json": cfg.cliente_oauth,
        # HAR LIMPIO de Comisiones › Dispersión (lo arma tools/har_limpio.py; vive fuera del repo).
        "dispersion_pagina.har": HAR_PAGINA,
    }
    faltan = [f"{n} ({p})" for n, p in fuentes.items() if not Path(p).is_file()]
    if faltan:
        raise SystemExit("Faltan archivos para el paquete:\n  " + "\n  ".join(faltan))

    DESTINO.mkdir(parents=True, exist_ok=True)
    permitidos = set(fuentes) | {"LEEME.txt"} | ({"paquete.json"} if a.prueba else set())
    for f in DESTINO.iterdir():                     # lista blanca: nada viejo o ajeno se queda
        if f.name not in permitidos:
            shutil.rmtree(f) if f.is_dir() else f.unlink()
    for nombre, origen in fuentes.items():
        shutil.copyfile(origen, DESTINO / nombre)
    (DESTINO / "LEEME.txt").write_text(LEEME, encoding="utf-8-sig")
    if a.prueba:
        (DESTINO / "paquete.json").write_text(json.dumps(
            {"modo": "prueba", "bere_sheet_id": a.prueba, "nombre_libro": a.nombre or "la copia de prueba"},
            ensure_ascii=False, indent=2), encoding="utf-8")

    hay = sorted(f.name for f in DESTINO.iterdir())
    assert set(hay) == permitidos, hay
    print(f"Paquete {'de PRUEBA ' if a.prueba else ''}listo: {DESTINO}")
    for n in hay:
        print(f"  {n}")
    print("\nSúbelo a Drive compartido SOLO con el correo de quien instala (Acceso general: Restringido),\n"
          "y bórralo de Drive cuando termine la instalación.")


if __name__ == "__main__":
    main()
