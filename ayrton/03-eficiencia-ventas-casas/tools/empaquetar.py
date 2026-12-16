"""Arma la carpeta «Instalar Eficiencia» para subirla a Drive (compartida SOLO con el correo de quien instala).

    python tools/empaquetar.py                                       Sheet del config.local.toml de esta PC
    python tools/empaquetar.py --sheet <ID> --nombre "Eficiencia Casas"   otro Sheet

Lleva también los últimos meses ya armados (salida/meses/*/foto.json.gz) como base de la PC nueva.
Queda FUERA del repo, en «…/PROYECTOS/paquete_eficiencia/Instalar Eficiencia/», porque lleva las llaves de solo
lectura y la credencial de Google. Lista blanca: si algo más aparece en la carpeta, se borra.
Copia adaptada de tools/empaquetar.py de la Bitácora Upgrade.
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "src"))
from eficiencia import config  # noqa: E402

DESTINO = RAIZ.parent / "paquete_eficiencia" / "Instalar Eficiencia"
LLAVES = Path.home() / ".ssh"

LEEME = """Eficiencia de ventas: instalación
=================================

1. Doble clic en «instalar.cmd».
   Si Windows pregunta si quieres ejecutarlo, elige «Ejecutar» (lo preparó Ayrton).
2. Sigue la ventana: revisa tu computadora y presiona «Instalar».
3. Al terminar, presiona «Abrir Eficiencia» y sigue sus pasos (conectar Google y tu usuario del CRM).

Tarda unos 10 minutos. No pide permisos de administrador.
Las llaves y la credencial de esta carpeta se mueven solas a su lugar: no las compartas con nadie más.
"""


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--sheet", metavar="ID", help="ID del Google Sheet donde publicará esa PC (por defecto, el de esta)")
    ap.add_argument("--nombre", default="Eficiencia Casas (Pruebas)", help="nombre del Sheet, para el config")
    ap.add_argument("--meses", type=int, default=3, help="cuántos meses ya armados van de base (0 = ninguno)")
    a = ap.parse_args()

    cfg = config.cargar()
    sheet = a.sheet or cfg.sheet_id
    if not sheet:
        raise SystemExit("No hay Sheet: pon [sheet] id en config.local.toml o pasa --sheet.")
    fuentes = {
        "instalar.cmd": RAIZ / "tools" / "instalar.cmd",
        "instalar.ps1": RAIZ / "tools" / "instalar.ps1",
        "eficiencia_motor": LLAVES / "eficiencia_motor",
        "eficiencia_downloader": LLAVES / "eficiencia_downloader",
        "cliente_oauth.json": cfg.cliente_oauth,
    }
    faltan = [f"{n} ({p})" for n, p in fuentes.items() if not Path(p).is_file()]
    if faltan:
        raise SystemExit("Faltan archivos para el paquete:\n  " + "\n  ".join(faltan))

    DESTINO.mkdir(parents=True, exist_ok=True)
    # Meses ya armados (fotos): la base de la PC nueva, para no pedir otra vez miles de historiales y corridas.
    fotos = sorted((cfg.salida / "meses").glob("*/foto.json.gz"))[-a.meses:] if a.meses else []
    permitidos = set(fuentes) | {"LEEME.txt", "paquete.json"} | ({"meses"} if fotos else set())
    for f in DESTINO.iterdir():                     # lista blanca: nada viejo o ajeno se queda
        if f.name not in permitidos:
            shutil.rmtree(f) if f.is_dir() else f.unlink()
    for nombre, origen in fuentes.items():
        shutil.copyfile(origen, DESTINO / nombre)
    if (DESTINO / "meses").exists():
        shutil.rmtree(DESTINO / "meses")
    for f in fotos:
        (DESTINO / "meses" / f.parent.name).mkdir(parents=True, exist_ok=True)
        shutil.copyfile(f, DESTINO / "meses" / f.parent.name / f.name)
    (DESTINO / "LEEME.txt").write_text(LEEME, encoding="utf-8-sig")
    (DESTINO / "paquete.json").write_text(json.dumps({"sheet_id": sheet, "nombre_sheet": a.nombre},
                                                     ensure_ascii=False, indent=2), encoding="utf-8")

    hay = sorted(f.name for f in DESTINO.iterdir())
    assert set(hay) == permitidos, hay
    zip_ruta = shutil.make_archive(str(DESTINO), "zip", DESTINO.parent, DESTINO.name)
    print(f"Paquete listo: {DESTINO}")
    for n in hay:
        print(f"  {n}")
    if fotos:
        print("  meses de base: " + ", ".join(f.parent.name for f in fotos))
    print(f"Zip: {zip_ruta}")
    print("\nSúbelo a Drive compartido SOLO con el correo de quien instala (Acceso general: Restringido),\n"
          "y bórralo de Drive cuando termine la instalación.")


if __name__ == "__main__":
    main()
