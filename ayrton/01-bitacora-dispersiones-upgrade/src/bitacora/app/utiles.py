"""Lo que hacen los botones del panel que no es la corrida: estado, resumen, historial, sesiones,
actualizar, mandar error."""

from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
import threading
import time
import zipfile
from datetime import datetime
from pathlib import Path

from .. import correr as cr
from .. import cuenta_lectura
from ..config import Config

MOTOR = cr.MOTOR
_SIN_VENTANA = getattr(subprocess, "CREATE_NO_WINDOW", 0)
_cache: dict = {}


def _git_exe() -> str:
    """git.exe aunque no esté en el PATH de este proceso: el instalador lo pone con winget «solo para mí» y el PATH
    nuevo no le llega a la Bitácora hasta reiniciar sesión (27-nov: «sin versión» y Actualizar sin git). Mismas
    rutas que Buscar-Git de instalar.ps1."""
    import shutil
    encontrado = shutil.which("git")
    if encontrado:
        return encontrado
    for base in (os.environ.get("LOCALAPPDATA", "") and Path(os.environ["LOCALAPPDATA"]) / "Programs",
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


def version(repo: Path = MOTOR) -> str:
    if not (repo / ".git").exists():
        return "sin versión (no es repo git)"
    c, t = _git(repo, "log", "-1", "--format=%h · %cd", "--date=format:%d-%m-%Y %H:%M")
    return t if c == 0 and t else "sin versión"


def _doctor(cfg: Config) -> dict:
    """`dl doctor`, guardado 60 s para no correrlo en cada refresco de la página."""
    if time.time() - _cache.get("doctor_t", 0) > 60:
        _, d = cr.dl(cfg, ["doctor"])
        _cache["doctor"], _cache["doctor_t"] = d, time.time()
    return _cache.get("doctor") or {}


def _leer_log(log: Path) -> list[dict]:
    out = []
    for linea in log.read_text(encoding="utf-8").splitlines():
        try:
            out.append(json.loads(linea))
        except ValueError:
            continue
    return out


def corridas(cfg: Config, maximo: int = 30) -> list[dict]:
    """Historial: una fila por día con corrida (la última del día), de la más nueva a la más vieja."""
    base = cfg.salida / "corridas"
    if not base.is_dir():
        return []
    out = []
    for carpeta in sorted((p for p in base.iterdir() if (p / "log.jsonl").is_file()), reverse=True)[:maximo]:
        evs = _leer_log(carpeta / "log.jsonl")
        fin = next((e for e in reversed(evs) if e.get("paso") == "fin"), None)
        inicio = next((e for e in reversed(evs) if e.get("paso") == "revisar" and e.get("estado") == "inicio"), None)
        costo = next((e for e in reversed(evs) if e.get("paso") == "costo" and e.get("estado") == "ok"), {})
        gen = next((e for e in reversed(evs) if e.get("paso") == "generar" and e.get("estado") == "ok"), {})
        if fin is None:
            estado = "en curso"
        elif fin.get("estado") == "fin":
            estado = "ok" if fin.get("url") else "cancelada"
        else:
            estado = "error"
        out.append({"dia": carpeta.name, "inicio": (inicio or {}).get("t"), "fin": (fin or {}).get("t"),
                    "estado": estado, "mensaje": (fin or {}).get("mensaje", ""), "url": (fin or {}).get("url", ""),
                    "peticiones": costo.get("peticiones"), "etiquetas": gen.get("etiquetas") or {},
                    "revisar": gen.get("mensaje", "")})
    return out


def _ultima_corrida(cfg: Config) -> dict:
    """La última hoja PUBLICADA (si no hay ninguna, la última corrida terminada)."""
    lista = corridas(cfg, 30)
    candidatas = [x for x in lista if x["estado"] == "ok"] or [x for x in lista if x["estado"] != "en curso"]
    if not candidatas:
        return {}
    c = candidatas[0]
    return {"cuando": c["fin"], "estado": "fin" if c["estado"] in ("ok", "cancelada") else "error",
            "mensaje": c["mensaje"], "url": c["url"], "dia": c["dia"], "resultado": c["estado"]}


_VIGENTE = re.compile(r"vigente hasta ([\d/]+ [\d:]+)")


def _nivel(sistema: str, lineas: list[str]) -> tuple[str, str]:
    """De las líneas de `dl doctor`: (ok|warn|bad, frase corta para la persona)."""
    t = " ".join(lineas).lower()
    if "descarga en curso" in t:
        return "warn", "Descargando ahora"
    if "vencid" in t:
        return "bad", "La sesión venció: pega una nueva"
    if sistema == "crm":
        if "contraseña en .env: sí" in t or "sesión guardada: sí" in t:
            return "ok", "Entra solo con tu usuario"
        return "bad", "Falta tu usuario y contraseña del CRM"
    if "sesión guardada: sí" in t or "vigente" in t:
        m = _VIGENTE.search(t)
        return "ok", "Conectado" + (f" hasta el {m.group(1)}" if m else "")
    return "warn", "Sin sesión (solo hace falta para lotes con leyenda de mensualidad)"


_LIBRO: dict = {"t": 0.0, "nombre": "", "v": {}}


def libro_bere(cfg: Config, fresco: bool = False) -> dict:
    """¿Ya existe la pestaña de hoy en el libro de Bere? Guardado 60 s (una llamada de lectura a Google)."""
    if not cfg.permitir_bitacora_real or not cfg.bere_sheet_id:
        return {"activo": False}
    from datetime import date
    from ..fuentes.bitacora_bere import nombre_hoja
    nombre = nombre_hoja(date.today())
    base = f"https://docs.google.com/spreadsheets/d/{cfg.bere_sheet_id}/edit"
    if not cuenta_lectura.hay_sesion(cfg):   # PC recién instalada: todavía no conecta Google
        return {"activo": True, "nombre": nombre, "existe": None, "url": base}
    if fresco or _LIBRO["nombre"] != nombre or time.time() - _LIBRO["t"] > 60:
        try:
            ws = next((w for w in cuenta_lectura.para_leer(cfg).open_by_key(cfg.bere_sheet_id).worksheets()
                       if w.title == nombre), None)
            v = {"existe": ws is not None, "url": f"{base}#gid={ws.id}" if ws else base}
        except (Exception, SystemExit):   # sin red o sesión inválida (cuenta_lectura lanza SystemExit): no se sabe
            v = {"existe": None, "url": base}
        _LIBRO.update(t=time.time(), nombre=nombre, v=v)
    return {"activo": True, "nombre": nombre, **_LIBRO["v"]}


def olvidar_libro_bere() -> None:
    _LIBRO["t"] = 0.0


def estado(cfg: Config) -> dict:
    sistemas = (_doctor(cfg).get("sistemas") or {})
    edo = "neo" if cfg.estados_cuenta == "neodata" else "gph"
    google = cuenta_lectura.hay_sesion(cfg)
    conexiones = [{"id": "google", "nombre": "Google", "para": "Leer tu bitácora y publicar la hoja",
                   "nivel": "ok" if google else "bad", "texto": "Conectado" if google else "Sin conectar",
                   "detalle": [], "accion": "google"}]
    # «login»: botón «Entrar con Google» (dl <sistema> login --google) y, de plan B, «Pegar sesión»
    for sid, para, accion in (("crm", "Panel de dispersión, ventanitas e historiales", "login"),
                              (edo, "Estados de cuenta (solo lotes con leyenda de 2ª/3ª mensualidad)", "login")):
        info = sistemas.get(sid) or {}
        nivel, texto = _nivel(sid, info.get("estado", [])) if info else ("bad", "No se pudo revisar (¿Downloader?)")
        c = {"id": sid, "nombre": info.get("nombre", sid.upper()), "para": para, "nivel": nivel,
             "texto": texto, "detalle": info.get("estado", []), "accion": accion}
        if sid == "crm":   # usuario y contraseña se escriben en la página (26-nov; antes en el instalador)
            c["usuario"] = leer_env(cfg.downloader / ".env", "DL_CRM_USUARIO")
        conexiones.append(c)
    return {
        "version": version(), "version_downloader": version(cfg.downloader),
        "persona": cfg.persona, "estados_cuenta": cfg.estados_cuenta, "edo": edo,
        "sheet": f"https://docs.google.com/spreadsheets/d/{cfg.sheet_id}" if cfg.sheet_id else "",
        "google": google, "conexiones": conexiones,
        "ultima": _ultima_corrida(cfg), "hoy": datetime.now().strftime("%Y-%m-%d"),
        "libro_bere": libro_bere(cfg), "modo_prueba": cfg.modo_prueba,
        "novedades": novedades(cfg),
    }


def resumen(cfg: Config) -> dict:
    """Los números de la última hoja generada (salida/dia.json): para el tablero de Inicio."""
    archivo = cfg.salida / "dia.json"
    if not archivo.is_file():
        return {"hay": False}
    d = json.loads(archivo.read_text(encoding="utf-8"))
    r, filas = d.get("resumen", {}), d.get("dia", [])
    enc = [str(x).strip().upper() for x in (filas[0] if filas else [])]
    alertas = 0
    if "ALERTA SISTEMAS" in enc:
        i = enc.index("ALERTA SISTEMAS")
        alertas = sum(1 for f in filas[1:] if i < len(f) and str(f[i] or "").strip())
    etiquetas = dict(sorted((r.get("etiquetas") or {}).items(), key=lambda kv: -kv[1]))
    return {"hay": True, "generado": r.get("generado"), "hoja_bere": r.get("hoja_bere"), "lotes": max(len(filas) - 1, 0),
            "dispersar": etiquetas.get("REVISADO SIN DISPERSAR", 0), "revisar": r.get("para_revisar", r.get("con_revision_manual", 0)),
            "advertencia": r.get("con_advertencia", 0),
            "alertas": alertas, "etiquetas": etiquetas, "avisos": r.get("avisos", []),
            "sheet": f"https://docs.google.com/spreadsheets/d/{cfg.sheet_id}" if cfg.sheet_id else ""}


def abrir(cfg: Config, que: str) -> dict:
    """Abre en el Explorador una carpeta conocida (nunca una ruta que mande la página)."""
    p = {"corridas": cfg.salida / "corridas", "salida": cfg.salida}.get(que)
    if not p:
        return {"ok": False}
    p.mkdir(parents=True, exist_ok=True)
    try:
        os.startfile(str(p))   # noqa: S606 (solo Windows)
    except (OSError, AttributeError):
        return {"ok": False}
    return {"ok": True}


# ---------------------------------------------------------------- sesiones
# Sesión copiada del Chrome de la persona (Downloader: core/sesion_pegada.py). Igual en los tres sistemas.
SESIONES = {
    "gph": ("DL_GPH_SESION", "GPH"),
    "crm": ("DL_CRM_SESION", "CRM"),
    "neo": ("DL_NEO_SESION", "Neodata"),
}


def _guardar_en_env(env: Path, variable: str, valor: str) -> None:
    """Pone VARIABLE=valor en el .env (reemplaza la línea si ya existe). El valor nunca se imprime."""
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


def leer_env(env: Path, variable: str) -> str:
    """Lee UNA variable del .env (solo las que no son secretas, p. ej. el usuario del CRM)."""
    if not env.is_file():
        return ""
    for l in env.read_text(encoding="utf-8").splitlines():
        k, _, v = l.partition("=")
        if k.strip() == variable:
            return v.strip().strip('"')
    return ""


def guardar_crm(cfg: Config, usuario: str, clave: str, emitir) -> bool:
    """Usuario y contraseña del CRM en el .env del Downloader: con ellos `dl` entra solo cuando la sesión vence.
    La contraseña no se devuelve, no se imprime y no va al log. Vacía = se conserva la que ya había."""
    usuario, clave = usuario.strip(), clave.strip()
    if not usuario or any(c.isspace() for c in usuario):
        emitir({"paso": "sesion", "estado": "error", "sistema": "crm", "mensaje": "Escribe tu usuario del CRM (sin espacios)"})
        return False
    env = cfg.downloader / ".env"
    if not clave and not leer_env(env, "DL_CRM_PASSWORD"):
        emitir({"paso": "sesion", "estado": "error", "sistema": "crm", "mensaje": "Falta la contraseña del CRM"})
        return False
    _guardar_en_env(env, "DL_CRM_USUARIO", usuario)
    if clave:
        _guardar_en_env(env, "DL_CRM_PASSWORD", clave)
    _cache.pop("doctor_t", None)
    emitir({"paso": "sesion", "estado": "ok", "sistema": "crm", "mensaje": "Usuario del CRM guardado"})
    return True


def pegar_sesion(cfg: Config, sistema: str, valor: str, emitir) -> bool:
    """Guarda la sesión pegada en el .env del Downloader y corre `dl <sistema> import-session` (0 peticiones)."""
    if sistema not in SESIONES:
        return False
    variable, nombre = SESIONES[sistema]
    valor = valor.strip().strip('"').strip()
    if len(valor) < 10 or any(c.isspace() for c in valor):
        emitir({"paso": "sesion", "estado": "error", "sistema": sistema,
                "mensaje": f"Eso no parece una sesión de {nombre}: copia solo el valor, sin espacios"})
        return False
    _guardar_en_env(cfg.downloader / ".env", variable, valor)
    env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    p = subprocess.run(cr.comando_dl(cfg, sistema, "import-session"), cwd=cfg.downloader, env=env, text=True,
                       encoding="utf-8", errors="replace", capture_output=True, timeout=120,
                       creationflags=_SIN_VENTANA)
    _cache.pop("doctor_t", None)
    ok = p.returncode == 0
    emitir({"paso": "sesion", "estado": "ok" if ok else "error", "sistema": sistema,
            "mensaje": f"Sesión de {nombre} guardada" if ok else
                       f"No se pudo guardar la sesión de {nombre}: {(p.stdout + p.stderr).strip()[-300:]}"})
    return ok


def sistema_login(cfg: Config, sistema: str, emitir) -> None:
    """`dl <sistema> login --google`: abre Chrome/Edge para que la persona entre con su cuenta (sin consola).
    El perfil queda guardado en el Downloader y las siguientes veces la sesión se renueva sola."""
    if sistema not in SESIONES:
        return
    nombre = SESIONES[sistema][1]
    emitir({"paso": "sesion", "estado": "inicio", "sistema": sistema,
            "mensaje": f"Se abrió una ventana para entrar a {nombre} con tu cuenta de Google"})
    env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    try:
        p = subprocess.run(cr.comando_dl(cfg, sistema, "login", "--google"), cwd=cfg.downloader, env=env, text=True,
                           encoding="utf-8", errors="replace", capture_output=True, timeout=600,
                           creationflags=_SIN_VENTANA)
        ok, detalle = p.returncode == 0, (p.stdout + p.stderr).strip()[-300:]
    except subprocess.TimeoutExpired:
        ok, detalle = False, "pasaron 10 minutos sin terminar de entrar"
    _cache.pop("doctor_t", None)
    emitir({"paso": "sesion", "estado": "ok" if ok else "error", "sistema": sistema,
            "mensaje": f"{nombre} conectado" if ok else
                       f"No se pudo entrar a {nombre} ({detalle}). Plan B: «Pegar sesión»."})


def google_login(cfg: Config, emitir) -> None:
    from .. import cli
    emitir({"paso": "google", "estado": "inicio", "mensaje": "Se abrió una pestaña para iniciar sesión con Google"})
    try:
        cli.login(cfg)
        emitir({"paso": "google", "estado": "ok", "mensaje": "Google conectado"})
    except Exception as ex:
        emitir({"paso": "google", "estado": "error", "mensaje": f"No se pudo conectar Google: {ex}"})


# ---------------------------------------------------------------- actualizar
# Aviso de «hay versión nueva»: `git fetch` en segundo plano (va a GitHub, no a los servidores de la empresa)
# y se cuentan los commits que faltan. Cada 30 min; nunca bloquea /api/estado.
_REVISAR_CADA = 30 * 60
_novedades: dict = {"t": 0.0, "repos": {}, "corriendo": False}
_candado_nov = threading.Lock()
# Un solo git a la vez por repo: el `fetch` de la revisión en segundo plano y el `pull` de «Actualizar»
# escriben el mismo FETCH_HEAD; juntos, git dice «Cannot fast-forward to multiple branches» (27-nov, Gus:
# presionó Actualizar recién abierta la Bitácora; al segundo clic funcionó).
_candado_git = threading.Lock()


def _revisar_novedades(repos: dict[str, Path]) -> None:
    res = {}
    for nombre, repo in repos.items():
        if not (repo / ".git").exists():
            continue
        with _candado_git:
            if _git(repo, "fetch", "--quiet")[0] != 0:
                continue                  # sin internet o sin llave: no se avisa nada
            c, n = _git(repo, "rev-list", "--count", "HEAD..@{u}")
            _, cambios = _git(repo, "log", "--format=%s", "HEAD..@{u}") if c == 0 and n.isdigit() and int(n) else (0, "")
        if c == 0 and n.isdigit():
            res[nombre] = {"faltan": int(n), "cambios": [x for x in cambios.splitlines() if x][:8]}
    with _candado_nov:
        _novedades.update(repos=res, t=time.time(), corriendo=False)


def novedades(cfg: Config) -> dict:
    """{"Bitácora": {"faltan": 3, "cambios": [...]}, ...} con lo último que se supo; lanza otra revisión si toca."""
    with _candado_nov:
        if not _novedades["corriendo"] and time.time() - _novedades["t"] > _REVISAR_CADA:
            _novedades["corriendo"] = True
            threading.Thread(target=_revisar_novedades, args=({"Bitácora": MOTOR, "Downloader": cfg.downloader},),
                             daemon=True).start()
        return {k: v for k, v in _novedades["repos"].items() if v["faltan"]}


def _huella(archivo: Path) -> str:
    return hashlib.sha256(archivo.read_bytes()).hexdigest() if archivo.is_file() else ""


def actualizar(cfg: Config) -> dict:
    """git pull --ff-only en el motor y el Downloader. Nunca mezcla: si alguien movió algo a mano, se detiene."""
    repos, deps = [], False
    for nombre, repo in (("Bitácora", MOTOR), ("Downloader", cfg.downloader)):
        if not (repo / ".git").exists():
            repos.append({"nombre": nombre, "ok": False, "salida": "No es un repo git (¿se instaló con instalar.cmd?)"})
            continue
        antes_lock = _huella(repo / "pyproject.toml")
        with _candado_git:                # espera a que termine la revisión en segundo plano, si está corriendo
            _, antes = _git(repo, "rev-parse", "HEAD")
            codigo, salida = _git(repo, "pull", "--ff-only")
            _, despues = _git(repo, "rev-parse", "HEAD")
        _, cambios = _git(repo, "log", "--format=%s", f"{antes}..{despues}") if antes != despues else (0, "")
        deps |= _huella(repo / "pyproject.toml") != antes_lock
        repos.append({"nombre": nombre, "ok": codigo == 0, "nuevo": antes != despues, "salida": salida,
                      "cambios": [c for c in cambios.splitlines() if c], "version": version(repo)})
    with _candado_nov:
        _novedades.update(repos={}, t=0.0)     # que la siguiente consulta vuelva a revisar
    return {"repos": repos, "dependencias": deps,
            "reiniciar": any(r.get("nuevo") for r in repos)}


# ---------------------------------------------------------------- mandar error
def _escritorio() -> Path:
    for p in (Path.home() / "Desktop", Path.home() / "OneDrive" / "Desktop", Path.home() / "Escritorio"):
        if p.is_dir():
            return p
    return Path.home()


def paquete_error(cfg: Config) -> dict:
    """Un .zip en el Escritorio con el log de hoy, las versiones y la config SIN rutas ni credenciales."""
    hoy = datetime.now().strftime("%Y-%m-%d")
    carpeta = cfg.salida / "corridas" / hoy
    destino = _escritorio() / f"bitacora_error_{datetime.now():%Y%m%d_%H%M}.zip"
    info = {"persona": cfg.persona, "version": version(), "version_downloader": version(cfg.downloader),
            "estados_cuenta": cfg.estados_cuenta, "intervalo": cfg.intervalo, "tope_peticiones": cfg.tope_peticiones,
            "sheet_id": cfg.sheet_id, "generado": datetime.now().isoformat(timespec="seconds")}
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("info.json", json.dumps(info, ensure_ascii=False, indent=2))
        for nombre in ("log.jsonl", "lotes.txt"):
            if (carpeta / nombre).is_file():
                z.write(carpeta / nombre, nombre)
        app_log = Path(__file__).resolve().parents[3] / "salida" / "bitacora_app.log"   # lo de pythonw (sin consola)
        if app_log.is_file():
            z.write(app_log, app_log.name)
        resumen = cfg.salida / "dia.json"
        if resumen.is_file():
            try:
                z.writestr("resumen.json", json.dumps(json.loads(resumen.read_text(encoding="utf-8"))["resumen"],
                                                      ensure_ascii=False, indent=2, default=str))
            except (ValueError, KeyError):
                pass
    try:
        subprocess.Popen(["explorer", "/select,", str(destino)], creationflags=_SIN_VENTANA)
    except OSError:
        pass
    return {"ok": True, "archivo": str(destino)}
