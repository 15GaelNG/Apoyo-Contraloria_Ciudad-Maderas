"""Corre un módulo de Python con el intérprete BASE (firmado) y los paquetes de un .venv.

Por qué: Smart App Control bloquea el python.exe que se crea dentro de cada .venv (no viene firmado;
"os error 4551"). El Python instalado sí está firmado, así que se usa ese y solo se le agregan:
- los paquetes del .venv (dependencias), y
- el CÓDIGO del repo (src/ o la raíz), directo de la carpeta: así un `git pull` se usa al instante,
  sin reinstalar nada.

    python -X utf8 tools/arranque.py eficiencia app                        # usa .venv del proyecto
    python -X utf8 tools/arranque.py --venv <Downloader>/.venv downloader doctor --json

Sin consola (pythonw.exe, lo que usa el acceso directo para que no quede una ventana negra en la barra de
tareas): lo que se imprimiría va a salida/eficiencia_app.log y, si algo truena, sale un aviso de Windows.
"""

import runpy
import site
import sys
from pathlib import Path

MOTOR = Path(__file__).resolve().parents[1]
LOG = MOTOR / "salida" / "eficiencia_app.log"


def _sin_consola() -> bool:
    """pythonw.exe: no hay a dónde imprimir. Todo va al log (se recorta si crece de más)."""
    if sys.stdout is not None:
        return False
    try:
        LOG.parent.mkdir(parents=True, exist_ok=True)
        if LOG.exists() and LOG.stat().st_size > 2_000_000:
            LOG.unlink()
        f = open(LOG, "a", encoding="utf-8", buffering=1)
    except OSError:
        import os
        f = open(os.devnull, "w", encoding="utf-8")
    sys.stdout = sys.stderr = f
    from datetime import datetime
    print(f"\n=== {datetime.now():%Y-%m-%d %H:%M:%S} {' '.join(sys.argv[1:])}")
    return True


def _aviso(texto: str) -> None:
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, texto, "Eficiencia", 0x10)
    except Exception:
        pass


def main() -> None:
    if not _sin_consola():
        return _main()
    try:
        _main()
    except SystemExit as ex:
        if ex.code not in (None, 0):
            print(ex.code)
            _aviso(f"La app Eficiencia no pudo abrir:\n\n{ex.code}\n\nMándale a Ayrton el archivo:\n{LOG}")
            raise
    except BaseException:
        import traceback
        traceback.print_exc()
        _aviso(f"La app Eficiencia se cerró por un error.\n\nMándale a Ayrton el archivo:\n{LOG}")
        raise


def _main() -> None:
    args = sys.argv[1:]
    venv = MOTOR / ".venv"
    if args[:1] == ["--venv"]:
        venv, args = Path(args[1]), args[2:]
    if not args:
        raise SystemExit("Uso: arranque.py [--venv RUTA] modulo [argumentos…]")
    paquetes = venv / "Lib" / "site-packages"
    if not paquetes.is_dir():
        raise SystemExit(f"No encuentro los paquetes en {paquetes}. ¿Falta instalar? (tools\\instalar.cmd)")
    repo = venv.parent
    for codigo in (repo / "src", repo):          # el código del repo va primero que cualquier copia instalada
        if codigo.is_dir():
            sys.path.insert(0, str(codigo))
            break
    site.addsitedir(str(paquetes))
    modulo = args[0]
    sys.argv = [modulo] + args[1:]
    runpy.run_module(modulo, run_name="__main__", alter_sys=True)


if __name__ == "__main__":
    main()
