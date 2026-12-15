"""Lo que hacen los botones del panel que no es la corrida: estado, meses, sesiones, Google, actualizar, mandar error."""
from __future__ import annotations

import datetime as dt
import json
import os
import shutil
import subprocess
import time
import zipfile
from pathlib import Path

from .. import correr as cr
from .. import cuenta
from ..casas import excel, reporte
from ..config import Config

_SIN_VENTANA = getattr(subprocess, "CREATE_NO_WINDOW", 0)
_cache: dict = {}
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre",
         "Noviembre", "Diciembre"]


def _git_exe() -> str:
    encontrado = shutil.which("git")
    if encontrado:
        return encontrado
    for base in (os.environ.get("LOCALAPPDATA") and Path(os.environ["LOCALAPPDATA"]) / "Programs",
                 os.environ.get("ProgramFiles") and Path(os.environ["ProgramFiles"])):
        if base and (base / "Git" / "cmd" / "git.exe").is_file():
            return str(base / "Git" / "cmd" / "git.exe")
    return "git"


def _git(repo: Path, *args: str) -> tuple[int, str]:
    try:
        p = subprocess.run([_git_exe(), "-C", str(repo), *args], capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=120, creationflags=_SIN_VENTANA)
        return p.returncode, (p.stdout + p.stderr).strip()
    except (OSError, subprocess.TimeoutExpired) as ex:
        return 1, str(ex)


def version(repo: Path) -> str:
    if not (repo / ".git").exists():
        return "sin versión"
    c, t = _git(repo, "log", "-1", "--format=%h · %cd", "--date=format:%d-%m-%Y %H:%M")
    return t if c == 0 and t else "sin versión"


def _doctor(cfg: Config) -> dict:
    if time.time() - _cache.get("doctor_t", 0) > 60:
        _, d = cr.dl(cfg, ["doctor"])
        _cache["doctor"], _cache["doctor_t"] = d, time.time()
    return _cache.get("doctor") or {}


def _nivel(lineas: list[str]) -> tuple[str, str]:
    t = " ".join(lineas).lower()
    if "descarga en curso" in t:
        return "warn", "Descargando ahora"
    if "contraseña" in t and ": sí" in t:
        return "ok", "Entra solo con tu usuario"
    if "vencid" in t:
        return "bad", "La sesión venció: escribe tu usuario y contraseña"
    if "sesión guardada: sí" in t:
        return "ok", "Conectado"
    return "bad", "Falta tu usuario y contraseña del CRM"


def mes_sugerido(hoy: dt.date | None = None) -> tuple[int, int]:
    """El mes cerrado más reciente (el anterior al de hoy)."""
    hoy = hoy or dt.date.today()
    return (hoy.year - 1, 12) if hoy.month == 1 else (hoy.year, hoy.month - 1)


def meses(cfg: Config) -> list[dict]:
    """Meses generados (con su resumen) + el sugerido aunque no exista todavía."""
    out, vistos = [], set()
    base = cfg.salida / "meses"
    for d in sorted(base.glob("*-*"), reverse=True) if base.is_dir() else []:
        try:
            anio, mes = map(int, d.name.split("-"))
        except ValueError:
            continue
        r = reporte.ultimo_resultado(cfg, anio, mes) or {}
        excel_p = Path(r.get("excel") or cfg.reportes / excel.nombre(anio, mes))
        out.append({"clave": d.name, "anio": anio, "mes": mes, "nombre": f"{MESES[mes - 1]} {anio}",
                    "generado": r.get("generado"), "foto": (r.get("foto") or {}).get("tomada"),
                    "asesores": r.get("asesores"), "monto": r.get("monto_comisionable"),
                    "pendientes": (r.get("pendientes") or {}).get("lotes"), "avisos": r.get("avisos") or [],
                    "excel": excel_p.is_file()})
        vistos.add((anio, mes))
    a, m = mes_sugerido()
    if (a, m) not in vistos:
        out.insert(0, {"clave": f"{a}-{m:02d}", "anio": a, "mes": m, "nombre": f"{MESES[m - 1]} {a}", "generado": None})
    return out


def leer_env(env: Path, variable: str) -> str:
    if not env.is_file():
        return ""
    for l in env.read_text(encoding="utf-8").splitlines():
        k, _, v = l.partition("=")
        if k.strip() == variable:
            return v.strip().strip('"')
    return ""


def _guardar_en_env(env: Path, variable: str, valor: str) -> None:
    lineas = env.read_text(encoding="utf-8").splitlines() if env.is_file() else []
    nueva = f"{variable}={valor}"
    for i, l in enumerate(lineas):
        if l.split("=", 1)[0].strip() == variable:
            lineas[i] = nueva
            break
    else:
        lineas.append(nueva)
    tmp = env.with_name(env.name + ".tmp")
    tmp.write_text("\n".join(lineas) + "\n", encoding="utf-8")
    tmp.replace(env)


def guardar_crm(cfg: Config, usuario: str, clave: str, emitir) -> bool:
    """Usuario y contraseña del CRM (sirven para el CRM Terrenos y el CRM Casas) en el .env del Downloader.
    La contraseña no se devuelve, no se imprime y no va al log. Vacía = se conserva la que había."""
    usuario, clave = usuario.strip(), clave.strip()
    if not usuario or any(c.isspace() for c in usuario):
        emitir({"paso": "sesion", "estado": "error", "mensaje": "Escribe tu usuario del CRM (sin espacios)"})
        return False
    env = cfg.downloader / ".env"
    if not clave and not leer_env(env, "DL_CRM_PASSWORD"):
        emitir({"paso": "sesion", "estado": "error", "mensaje": "Falta la contraseña del CRM"})
        return False
    _guardar_en_env(env, "DL_CRM_USUARIO", usuario)
    if clave:
        _guardar_en_env(env, "DL_CRM_PASSWORD", clave)
    _cache.pop("doctor_t", None)
    emitir({"paso": "sesion", "estado": "ok", "mensaje": "Usuario del CRM guardado"})
    return True


def estado(cfg: Config) -> dict:
    sistemas = (_doctor(cfg).get("sistemas") or {})
    google = cuenta.hay_sesion(cfg.token)
    conexiones = [{"id": "google", "nombre": "Google", "para": "Leer tus excepciones y publicar el reporte en el Sheet",
                   "nivel": "ok" if google else "bad", "texto": "Conectado" if google else "Sin conectar"}]
    for sid, para in (("crm", "Lista e historial de usuarios (asesores, coordinadores, gerentes)"),
                      ("casas", "Ventas del mes, corridas y órdenes de compra")):
        info = sistemas.get(sid) or {}
        nivel, texto = _nivel(info.get("estado", [])) if info else ("bad", "No se pudo revisar (¿Downloader?)")
        conexiones.append({"id": sid, "nombre": cr.NOMBRE_SISTEMA[sid], "para": para, "nivel": nivel, "texto": texto})
    return {"version": version(cfg.raiz), "persona": cfg.persona, "conexiones": conexiones,
            "usuario_crm": leer_env(cfg.downloader / ".env", "DL_CRM_USUARIO"),
            "sheet": f"https://docs.google.com/spreadsheets/d/{cfg.sheet_id}" if cfg.sheet_id else "",
            "sugerido": "%d-%02d" % mes_sugerido(), "intervalo": cfg.intervalo}


def google_login(cfg: Config, emitir) -> None:
    emitir({"paso": "google", "estado": "inicio", "mensaje": "Se abrió una pestaña para iniciar sesión con Google"})
    try:
        cuenta.login(cfg.cliente_oauth, cfg.token)
        emitir({"paso": "google", "estado": "ok", "mensaje": "Google conectado"})
    except Exception as ex:
        emitir({"paso": "google", "estado": "error", "mensaje": f"No se pudo conectar Google: {ex}"})


def abrir(cfg: Config, que: str, mes: str = "") -> dict:
    """Abre algo conocido (nunca una ruta que mande la página): la carpeta de reportes o el Excel de un mes."""
    if que == "reportes":
        p = cfg.reportes
        p.mkdir(parents=True, exist_ok=True)
    elif que == "excel":
        try:
            anio, m = map(int, mes.split("-"))
        except ValueError:
            return {"ok": False}
        p = cfg.reportes / excel.nombre(anio, m)
        if not p.is_file():
            return {"ok": False, "mensaje": "Ese Excel no existe todavía"}
    else:
        return {"ok": False}
    try:
        os.startfile(str(p))  # noqa: S606 (solo Windows)
    except (OSError, AttributeError):
        return {"ok": False}
    return {"ok": True}


def actualizar(cfg: Config) -> dict:
    """git pull --ff-only de la app y del Downloader."""
    out = {}
    for nombre, repo in (("app", cfg.raiz), ("downloader", cfg.downloader)):
        if not (repo / ".git").exists():
            out[nombre] = "sin git"
            continue
        c, t = _git(repo, "pull", "--ff-only")
        out[nombre] = "al día" if c == 0 and "up to date" in t.lower() else ("actualizado" if c == 0 else f"error: {t[-200:]}")
    return {"ok": all(not v.startswith("error") for v in out.values()), "repos": out}


def paquete_error(cfg: Config) -> dict:
    """Un .zip en el Escritorio con el log de hoy (sin descargas ni datos del reporte) para mandárselo a Ayrton."""
    hoy = dt.datetime.now().strftime("%Y-%m-%d")
    log = cfg.salida / "corridas" / hoy / "log.jsonl"
    app_log = cfg.salida / "eficiencia_app.log"
    escritorio = Path(os.environ.get("USERPROFILE", str(Path.home()))) / "Desktop"
    if not escritorio.is_dir():
        escritorio = Path.home()
    destino = escritorio / f"Eficiencia - error {dt.datetime.now():%Y-%m-%d %H%M}.zip"
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for p in (log, app_log):
            if p.is_file():
                z.write(p, p.name)
        z.writestr("version.json", json.dumps({"app": version(cfg.raiz), "downloader": version(cfg.downloader)}))
    return {"ok": True, "archivo": str(destino)}
