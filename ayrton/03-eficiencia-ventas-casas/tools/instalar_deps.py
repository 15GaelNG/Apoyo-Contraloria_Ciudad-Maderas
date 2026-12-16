"""Instala las DEPENDENCIAS de un repo (las de pyproject.toml) en <repo>/.venv/Lib/site-packages.

Usa el Python oficial (firmado) con `pip --target`, así nunca se corre el python.exe del .venv que
Windows puede bloquear. El código del repo NO se instala: arranque.py lo toma directo de la carpeta.

Las versiones salen del uv.lock del repo (como restricciones `-c` de pip): cada PC instala exactamente lo
que se probó. Sin esto, pip toma lo más nuevo que permita pyproject.toml (p. ej. `polars>=1.39`) y el
25-nov eso bajó polars 2.2.0, que se queda colgado al importarse; el lock fija 1.44.1, que carga en 0.5 s.

    python tools/instalar_deps.py <carpeta del repo>
"""

import shutil
import subprocess
import sys
import tempfile
import tomllib
from pathlib import Path


def restricciones(repo: Path) -> list[str]:
    """«nombre==versión» de cada paquete del uv.lock que viene de PyPI (no el propio proyecto)."""
    lock = repo / "uv.lock"
    if not lock.is_file():
        return []
    paquetes = tomllib.loads(lock.read_text(encoding="utf-8")).get("package", [])
    return sorted({f"{p['name']}=={p['version']}" for p in paquetes
                   if "registry" in (p.get("source") or {}) and p.get("version")})


def main() -> None:
    repo = Path(sys.argv[1]).resolve()
    deps = tomllib.loads((repo / "pyproject.toml").read_text(encoding="utf-8"))["project"].get("dependencies", [])
    destino = repo / ".venv" / "Lib" / "site-packages"
    destino.mkdir(parents=True, exist_ok=True)
    if not deps:
        return
    fijas = restricciones(repo)
    print(f"  {len(deps)} dependencias → {destino}"
          + (f" (versiones del uv.lock: {len(fijas)})" if fijas else " (sin uv.lock: versiones más nuevas)"))
    # Se instala en una carpeta NUEVA y limpia y al final se reemplaza la anterior: `pip --target --upgrade` deja
    # restos de la versión vieja (dist-info duplicados) y, si algo tiene un .pyd abierto, se queda a medias.
    nueva = destino.with_name("site-packages.nuevo")
    vieja = destino.with_name("site-packages.viejo")
    for d in (nueva, vieja):
        if d.exists():
            shutil.rmtree(d, ignore_errors=True)
    with tempfile.TemporaryDirectory() as tmp:
        extra = []
        if fijas:
            c = Path(tmp) / "restricciones.txt"
            c.write_text("\n".join(fijas) + "\n", encoding="utf-8")
            extra = ["-c", str(c)]
        r = subprocess.run([sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "-q",
                            "--target", str(nueva), *extra, *deps])
    if r.returncode != 0:
        shutil.rmtree(nueva, ignore_errors=True)
        raise SystemExit(r.returncode)
    try:
        if destino.exists():
            destino.rename(vieja)
        nueva.rename(destino)
    except OSError as ex:
        if vieja.exists() and not destino.exists():
            vieja.rename(destino)          # deja todo como estaba
        raise SystemExit(f"No pude reemplazar las librerías ({ex}). ¿La app Eficiencia está abierta? Ciérrala y vuelve a intentar.")
    shutil.rmtree(vieja, ignore_errors=True)


if __name__ == "__main__":
    main()
