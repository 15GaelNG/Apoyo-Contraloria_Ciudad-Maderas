"""Panel local de la bitácora: una página en http://127.0.0.1:<puerto> (Alpine.js, sin build).

Sin dependencias nuevas (http.server de la librería estándar). Solo escucha en 127.0.0.1: nadie más en la
red puede abrirla. Los POST solo se aceptan como JSON desde la propia página (otra web no puede mandarlos).
Una corrida a la vez; su avance llega por Server-Sent Events (/api/eventos).

Para agregar algo al panel: una ruta aquí (GET → `LECTURAS`, POST → `do_POST`), su lógica en `utiles.py` y
una página/bloque en `estatico/index.html` + su estado en `estatico/app.js`.

  GET  /api/estado        versión, persona, conexiones (con nivel ok/warn/bad), fase de la corrida
  GET  /api/resumen       números de la última hoja generada (salida/dia.json)
  GET  /api/corridas      historial de corridas (salida/corridas/*/log.jsonl)
  GET  /api/eventos?desde=n   avance en vivo (SSE)
  POST /api/costo         revisa, lee los lotes y calcula el costo (no pide nada al servidor)
  POST /api/confirmar     {"si": true|false} → descarga, genera y publica (o cancela)
  POST /api/sesion        {"sistema": "neo"|"gph"|"crm", "valor": "..."} → sesión pegada de Chrome
  POST /api/crm           {"usuario": "...", "clave": "..."} → usuario y contraseña del CRM en el .env del Downloader
  POST /api/sistema/login {"sistema": "neo"|"gph"|"crm"} → `dl <sistema> login --google` (ventana para entrar)
  POST /api/google/login  abre el navegador para conectar Google
  POST /api/actualizar    git pull --ff-only del motor y del Downloader
  POST /api/error         arma un .zip con el log del día para mandárselo a Ayrton
  POST /api/apagar        cierra el panel
"""

from __future__ import annotations

import json
import mimetypes
import os
import subprocess
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.error import URLError
from urllib.parse import parse_qs, urlparse
from urllib.request import urlopen

from .. import correr as cr
from ..config import Config, faltantes
from . import utiles

ESTATICO = Path(__file__).parent / "estatico"
TIPOS = {".js": "text/javascript; charset=utf-8", ".css": "text/css; charset=utf-8",
         ".html": "text/html; charset=utf-8", ".svg": "image/svg+xml", ".png": "image/png", ".webmanifest": "application/manifest+json"}


class Estado:
    """Lo que la página necesita saber de la corrida en curso."""

    def __init__(self, cfg: Config):
        self.cfg = cfg
        self.eventos: list[dict] = []
        self.fase = "libre"      # libre | calculando | esperando_si | trabajando | fin | error
        self.plan: dict | None = None
        self._decision = threading.Event()
        self._si = False
        self._candado = threading.Lock()
        self._nuevo = threading.Condition()
        # Ventanas abiertas = conexiones /api/eventos vivas. Sin consola (pythonw) no hay ventana negra que cerrar:
        # el panel se apaga solo cuando nadie lo tiene abierto (ver `_vigilar`).
        self.ventanas = 0
        self.sin_ventana_desde = time.monotonic()
        self._cuenta = threading.Lock()

    def ventana(self, delta: int) -> None:
        with self._cuenta:
            self.ventanas += delta
            if self.ventanas <= 0:
                self.ventanas, self.sin_ventana_desde = 0, time.monotonic()

    def ocioso(self, segundos: float) -> bool:
        """Nadie lo tiene abierto desde hace `segundos` y no hay corrida a medias."""
        with self._cuenta:
            libre = self.ventanas == 0 and time.monotonic() - self.sin_ventana_desde >= segundos
        return libre and self.fase not in ("calculando", "esperando_si", "trabajando")

    def emitir(self, ev: dict) -> None:
        with self._nuevo:
            ev = {"n": len(self.eventos), **ev}
            self.eventos.append(ev)
            self._nuevo.notify_all()

    def esperar(self, desde: int, segundos: float = 15) -> list[dict]:
        with self._nuevo:
            if len(self.eventos) <= desde:
                self._nuevo.wait(timeout=segundos)
            return self.eventos[desde:]

    def releer(self) -> None:
        """Vuelve a leer config.toml y config.local.toml: un cambio de config se ve sin reiniciar el panel
        (no mientras hay una corrida, para que no cambie a la mitad)."""
        if self.fase in ("calculando", "esperando_si", "trabajando"):
            return
        from ..config import cargar
        try:
            self.cfg = cargar()
        except Exception:   # config a medio editar: se sigue con la anterior
            pass

    # --- corrida ---
    def iniciar(self) -> bool:
        if not self._candado.acquire(blocking=False):
            return False
        self.releer()
        self.eventos.clear()
        self.fase, self.plan = "calculando", None
        self._decision.clear()
        threading.Thread(target=self._correr, daemon=True).start()
        return True

    def _confirmar(self, plan: cr.Plan) -> bool:
        self.plan = {"peticiones": plan.peticiones, "minutos": plan.minutos(self.cfg.intervalo), "lotes": plan.lotes,
                     "pasos": [{"titulo": p.titulo, "costo": p.costo, "peticiones": p.peticiones} for p in plan.pasos]}
        # Modo sencillo (default): presionar «Generar» ya es el «sí». El tope sigue protegiendo: si un día la
        # corrida pasa de `tope_peticiones`, `correr.descargar` la detiene con «avísale a Ayrton».
        # Con [pc] preguntar_costo = true se muestra el costo y se pregunta siempre (modo técnico).
        if not self.cfg.preguntar_costo:
            self.emitir({"paso": "costo", "estado": "ok", "auto": True, "plan": self.plan,
                         "mensaje": f"~{plan.peticiones} peticiones (aprobado al presionar Generar)"})
            self.fase = "trabajando"
            return True
        self.fase = "esperando_si"
        self.emitir({"paso": "costo", "estado": "pregunta", "mensaje": "¿Descargar?", "plan": self.plan})
        self._decision.wait()
        self._decision.clear()
        self.fase = "trabajando" if self._si else "fin"
        return self._si

    def decidir(self, si: bool) -> None:
        self._si = si
        self._decision.set()

    def _correr(self) -> None:
        import dataclasses
        try:
            cr.correr(dataclasses.replace(self.cfg, todos=True), self.emitir, self._confirmar)
            self.fase = "fin"
        except Exception:
            self.fase = "error"
        finally:
            utiles.olvidar_libro_bere()   # la pestaña de hoy pudo crearse: que la página lo vea ya
            self._candado.release()


def _manejador(est: Estado, apagar):
    lecturas = {
        "/api/estado": lambda: utiles.estado(est.cfg) | {"fase": est.fase, "plan": est.plan, "faltan": faltantes(est.cfg),
                                                         "n_eventos": len(est.eventos)},
        "/api/resumen": lambda: utiles.resumen(est.cfg),
        "/api/corridas": lambda: utiles.corridas(est.cfg),
    }

    class H(BaseHTTPRequestHandler):
        def log_message(self, *a):   # sin ruido en la consola
            pass

        def _enviar(self, codigo: int, cuerpo: bytes, tipo: str) -> None:
            self.send_response(codigo)
            self.send_header("Content-Type", tipo)
            self.send_header("Content-Length", str(len(cuerpo)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            self.wfile.write(cuerpo)

        def _json(self, obj, codigo=200):
            self._enviar(codigo, json.dumps(obj, ensure_ascii=False, default=str).encode("utf-8"),
                         "application/json; charset=utf-8")

        def _cuerpo(self) -> dict:
            n = int(self.headers.get("Content-Length") or 0)
            try:
                return json.loads(self.rfile.read(n) or b"{}")
            except ValueError:
                return {}

        def _post_ok(self) -> bool:
            # Solo la propia página: origen local y JSON (un formulario de otra web no puede mandar JSON
            # sin que el navegador pregunte antes, y aquí no se responde a esa pregunta).
            o = self.headers.get("Origin") or ""
            local = not o or o.startswith(("http://127.0.0.1", "http://localhost"))
            return local and (self.headers.get("Content-Type") or "").startswith("application/json")

        def _estatico(self, ruta: str) -> None:
            rel = "index.html" if ruta in ("/", "/index.html") else ruta.lstrip("/")
            archivo = (ESTATICO / rel).resolve()
            if ESTATICO.resolve() not in archivo.parents or not archivo.is_file():
                return self._json({"error": "no existe"}, 404)
            tipo = TIPOS.get(archivo.suffix) or mimetypes.guess_type(archivo.name)[0] or "application/octet-stream"
            self._enviar(200, archivo.read_bytes(), tipo)

        def do_GET(self):
            u = urlparse(self.path)
            if u.path == "/api/ping":
                return self._json({"bitacora": True})
            if u.path in lecturas:
                if u.path == "/api/estado":
                    est.releer()
                try:
                    return self._json(lecturas[u.path]())
                except Exception as ex:
                    return self._json({"error": str(ex)}, 500)
            if u.path == "/api/eventos":
                return self._sse(int(parse_qs(u.query).get("desde", ["0"])[0]))
            if u.path.startswith("/api/"):
                return self._json({"error": "no existe"}, 404)
            self._estatico(u.path)

        def _sse(self, desde: int):
            self.send_response(200)
            self.send_header("Content-Type", "text/event-stream; charset=utf-8")
            self.send_header("Cache-Control", "no-cache")
            self.end_headers()
            est.ventana(+1)
            try:
                while True:
                    nuevos = est.esperar(desde)
                    for ev in nuevos:
                        self.wfile.write(f"data: {json.dumps(ev, ensure_ascii=False, default=str)}\n\n".encode("utf-8"))
                        desde = ev["n"] + 1
                    if not nuevos:
                        self.wfile.write(b": sigo aqui\n\n")
                    self.wfile.flush()
            except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError, OSError):
                return
            finally:
                est.ventana(-1)

        def do_POST(self):
            if not self._post_ok():
                return self._json({"error": "petición no permitida"}, 403)
            ruta, body = urlparse(self.path).path, self._cuerpo()
            if ruta == "/api/costo":
                ok = est.iniciar()
                return self._json({"ok": ok, "mensaje": "" if ok else "Ya hay una corrida en curso"})
            if ruta == "/api/confirmar":
                est.decidir(bool(body.get("si")))
                return self._json({"ok": True})
            if ruta == "/api/sesion":
                ok = utiles.pegar_sesion(est.cfg, str(body.get("sistema", "")), str(body.get("valor", "")), est.emitir)
                return self._json({"ok": ok})
            if ruta == "/api/crm":
                ok = utiles.guardar_crm(est.cfg, str(body.get("usuario", "")), str(body.get("clave", "")), est.emitir)
                return self._json({"ok": ok})
            if ruta == "/api/sistema/login":
                sistema = str(body.get("sistema", ""))
                if sistema not in utiles.SESIONES:
                    return self._json({"ok": False}, 400)
                threading.Thread(target=utiles.sistema_login, args=(est.cfg, sistema, est.emitir), daemon=True).start()
                return self._json({"ok": True})
            if ruta == "/api/google/login":
                threading.Thread(target=utiles.google_login, args=(est.cfg, est.emitir), daemon=True).start()
                return self._json({"ok": True})
            if ruta == "/api/actualizar":
                return self._json(utiles.actualizar(est.cfg))
            if ruta == "/api/error":
                return self._json(utiles.paquete_error(est.cfg))
            if ruta == "/api/abrir":
                return self._json(utiles.abrir(est.cfg, str(body.get("que", ""))))
            if ruta == "/api/apagar":
                if est.fase in ("calculando", "trabajando"):
                    return self._json({"ok": False, "mensaje": "Hay una corrida en curso: espera a que termine"})
                threading.Timer(0.5, apagar).start()
                return self._json({"ok": True})
            return self._json({"error": "no existe"}, 404)

    return H


def _navegador_app() -> str | None:
    """Edge o Chrome instalado (para abrir la app en su propia ventana, sin pestañas ni barra)."""
    raices = [os.environ.get(v, "") for v in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA")]
    for relativo in (r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"):
        for raiz in raices:
            exe = Path(raiz) / relativo
            if raiz and exe.is_file():
                return str(exe)
    return None


def abrir_ventana(url: str) -> None:
    """Abre la Bitácora como «programa»: ventana propia de Edge/Chrome (--app). Si no hay, el navegador normal."""
    exe = _navegador_app()
    if exe:
        try:
            subprocess.Popen([exe, f"--app={url}", "--window-size=1280,880"], close_fds=True)
            return
        except OSError:
            pass
    webbrowser.open(url)


def _ya_abierta(url: str) -> bool:
    try:
        with urlopen(url + "/api/ping", timeout=1.5) as r:
            return b"bitacora" in r.read()
    except (URLError, OSError, ValueError):
        return False


OCIOSO_SEG = 5 * 60   # sin ninguna ventana abierta este tiempo → se apaga (la siguiente vez arranca de cero)


def _vigilar(est: Estado, apagar, segundos: float = OCIOSO_SEG, cada: float = 30) -> None:
    while True:
        time.sleep(cada)
        if est.ocioso(segundos):
            print("  Nadie la tiene abierta: se apaga sola.")
            apagar()
            return


def servir(cfg: Config, puerto: int = 8765, abrir: bool = True) -> None:
    url = f"http://127.0.0.1:{puerto}"
    abrir = abrir and not os.environ.get("BITACORA_NO_ABRIR")
    if _ya_abierta(url):   # doble clic con el panel ya abierto: solo se abre otra pestaña
        print(f"La Bitácora ya estaba abierta: {url}")
        if abrir:
            abrir_ventana(url)
        return
    est = Estado(cfg)
    srv: ThreadingHTTPServer | None = None
    srv = ThreadingHTTPServer(("127.0.0.1", puerto), _manejador(est, lambda: srv.shutdown()))
    srv.daemon_threads = True
    print(f"\n  Bitácora abierta en {url}\n  NO CIERRES ESTA VENTANA mientras la uses.\n")
    threading.Thread(target=_vigilar, args=(est, srv.shutdown), daemon=True).start()
    if abrir:
        threading.Timer(0.8, lambda: abrir_ventana(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    print("  Bitácora cerrada.")
