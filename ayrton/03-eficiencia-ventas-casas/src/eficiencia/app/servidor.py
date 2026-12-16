"""Panel local de Eficiencia: una página en http://127.0.0.1:8766 (Alpine.js, sin build). Molde: Bitácora Upgrade.

Solo escucha en 127.0.0.1 (nadie más en la red puede abrirla). Los POST solo se aceptan como JSON desde la propia
página. Una corrida a la vez; su avance llega por Server-Sent Events (/api/eventos). Se apaga sola a los 5 min de
que nadie la tenga abierta. No hay tarea programada: Silvia la abre cuando quiere.

  GET  /api/estado            versión, persona, conexiones, fase de la corrida, plan pendiente de «sí»
  GET  /api/meses             meses generados (resumen) + el mes cerrado sugerido
  GET  /api/eventos?desde=n   avance en vivo (SSE)
  POST /api/generar {mes}     descargas base → costo → espera el «sí» → descarga → foto → Sheet → Excel
  POST /api/regenerar {mes}   sin descargar: vuelve a armar el mes con su foto y lo nuevo del Sheet
  POST /api/confirmar {si}    respuesta al costo
  POST /api/crm {usuario, clave}   usuario y contraseña del CRM en el .env del Downloader
  POST /api/google/login      abre el navegador para conectar Google
  POST /api/abrir {que, mes}  abre la carpeta de reportes o el Excel de un mes
  POST /api/actualizar        git pull --ff-only de la app y del Downloader
  POST /api/error             .zip con el log de hoy en el Escritorio
  POST /api/apagar            cierra el panel
"""
from __future__ import annotations

import json
import mimetypes
import os
import re
import subprocess
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.error import URLError
from urllib.parse import parse_qs, urlparse
from urllib.request import Request, urlopen

from .. import correr as cr
from ..config import Config, cargar, faltantes
from . import utiles

ESTATICO = Path(__file__).parent / "estatico"
TIPOS = {".js": "text/javascript; charset=utf-8", ".css": "text/css; charset=utf-8",
         ".html": "text/html; charset=utf-8", ".svg": "image/svg+xml", ".png": "image/png",
         ".webmanifest": "application/manifest+json"}
PUERTO = 8766
MES_RE = re.compile(r"^(20\d\d)-(0[1-9]|1[0-2])$")
OCIOSO_SEG = 5 * 60


class Estado:
    def __init__(self, cfg: Config):
        self.cfg = cfg
        self.codigo = utiles.version(cfg.raiz)   # el código con el que arrancó (para saber si quedó vieja)
        self.eventos: list[dict] = []
        self.fase = "libre"          # libre | trabajando | esperando_si | fin | error
        self.mes = ""
        self.plan: dict | None = None
        self._decision = threading.Event()
        self._si = False
        self._candado = threading.Lock()
        self._nuevo = threading.Condition()
        self.ventanas = 0
        self.sin_ventana_desde = time.monotonic()
        self._cuenta = threading.Lock()

    def ventana(self, delta: int) -> None:
        with self._cuenta:
            self.ventanas += delta
            if self.ventanas <= 0:
                self.ventanas, self.sin_ventana_desde = 0, time.monotonic()

    def ocioso(self, segundos: float) -> bool:
        with self._cuenta:
            libre = self.ventanas == 0 and time.monotonic() - self.sin_ventana_desde >= segundos
        return libre and self.fase not in ("trabajando", "esperando_si")

    def emitir(self, ev: dict) -> None:
        with self._nuevo:
            self.eventos.append({"n": len(self.eventos), **ev})
            self._nuevo.notify_all()

    def esperar(self, desde: int, segundos: float = 15) -> list[dict]:
        with self._nuevo:
            if len(self.eventos) <= desde:
                self._nuevo.wait(timeout=segundos)
            return self.eventos[desde:]

    def iniciar(self, mes: str, regenerar: bool) -> tuple[bool, str]:
        if not self._candado.acquire(blocking=False):
            return False, "Ya hay una corrida en curso"
        try:
            self.cfg = cargar(self.cfg.raiz)     # un cambio de config se ve sin reiniciar el panel
        except Exception:
            pass
        self.eventos.clear()
        self.fase, self.plan, self.mes = "trabajando", None, mes
        self._decision.clear()
        anio, m = map(int, mes.split("-"))
        threading.Thread(target=self._correr, args=(anio, m, regenerar), daemon=True).start()
        return True, ""

    def _confirmar(self, plan: cr.Plan) -> bool:
        self.plan = plan.para_mostrar(self.cfg.intervalo)
        self.fase = "esperando_si"
        self.emitir({"paso": "costo", "estado": "pregunta", "mensaje": "¿Descargar?", "plan": self.plan})
        self._decision.wait()
        self._decision.clear()
        self.fase = "trabajando" if self._si else "fin"
        self.plan = None
        return self._si

    def decidir(self, si: bool) -> None:
        self._si = si
        self._decision.set()

    def _correr(self, anio: int, mes: int, regenerar: bool) -> None:
        try:
            cr.correr(self.cfg, anio, mes, self.emitir, self._confirmar, solo_regenerar=regenerar)
            self.fase = "fin"
        except Exception:
            self.fase = "error"
        finally:
            self._candado.release()


def _manejador(est: Estado, apagar):
    lecturas = {
        "/api/estado": lambda: utiles.estado(est.cfg) | {"fase": est.fase, "mes_en_curso": est.mes, "plan": est.plan,
                                                         "faltan": faltantes(est.cfg), "n_eventos": len(est.eventos)},
        "/api/meses": lambda: utiles.meses(est.cfg),
    }

    class H(BaseHTTPRequestHandler):
        def log_message(self, *a):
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
                d = json.loads(self.rfile.read(n) or b"{}")
                return d if isinstance(d, dict) else {}
            except ValueError:
                return {}

        def _post_ok(self) -> bool:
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
                return self._json({"eficiencia": True, "codigo": est.codigo, "fase": est.fase})
            if u.path in lecturas:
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
            if ruta in ("/api/generar", "/api/regenerar"):
                mes = str(body.get("mes", ""))
                if not MES_RE.match(mes):
                    return self._json({"ok": False, "mensaje": "Mes inválido"}, 400)
                ok, msj = est.iniciar(mes, regenerar=ruta.endswith("regenerar"))
                return self._json({"ok": ok, "mensaje": msj})
            if ruta == "/api/confirmar":
                est.decidir(bool(body.get("si")))
                return self._json({"ok": True})
            if ruta == "/api/crm":
                return self._json({"ok": utiles.guardar_crm(est.cfg, str(body.get("usuario", "")),
                                                            str(body.get("clave", "")), est.emitir)})
            if ruta == "/api/google/login":
                threading.Thread(target=utiles.google_login, args=(est.cfg, est.emitir), daemon=True).start()
                return self._json({"ok": True})
            if ruta == "/api/abrir":
                return self._json(utiles.abrir(est.cfg, str(body.get("que", "")), str(body.get("mes", ""))))
            if ruta == "/api/actualizar":
                if est.fase in ("trabajando", "esperando_si"):
                    return self._json({"ok": False, "mensaje": "Hay una corrida en curso"})
                return self._json(utiles.actualizar(est.cfg))
            if ruta == "/api/error":
                return self._json(utiles.paquete_error(est.cfg))
            if ruta == "/api/apagar":
                if est.fase in ("trabajando", "esperando_si"):
                    return self._json({"ok": False, "mensaje": "Hay una corrida en curso: espera a que termine"})
                threading.Timer(0.5, apagar).start()
                return self._json({"ok": True})
            return self._json({"error": "no existe"}, 404)

    return H


def _navegador_app() -> str | None:
    raices = [os.environ.get(v, "") for v in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA")]
    for relativo in (r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"):
        for raiz in raices:
            exe = Path(raiz) / relativo
            if raiz and exe.is_file():
                return str(exe)
    return None


def abrir_ventana(url: str) -> None:
    """Abre el panel como «programa»: ventana propia de Edge/Chrome (--app). Si no hay, el navegador normal."""
    exe = _navegador_app()
    if exe:
        try:
            subprocess.Popen([exe, f"--app={url}", "--window-size=1240,860"], close_fds=True)
            return
        except OSError:
            pass
    webbrowser.open(url)


def _ping(url: str) -> dict | None:
    """Lo que contesta una Eficiencia ya abierta en ese puerto, o None si no hay."""
    try:
        with urlopen(url + "/api/ping", timeout=1.5) as r:
            d = json.loads(r.read() or b"{}")
            return d if d.get("eficiencia") else None
    except (URLError, OSError, ValueError):
        return None


def _ya_abierta(url: str) -> bool:
    return _ping(url) is not None


def _cerrar_vieja(url: str, espera: float = 15) -> bool:
    """Pide a la Eficiencia abierta que se cierre y espera a que suelte el puerto. False si no quiso (corrida en curso)."""
    try:
        req = Request(url + "/api/apagar", data=b"{}", headers={"Content-Type": "application/json"}, method="POST")
        with urlopen(req, timeout=3) as r:
            if not json.loads(r.read() or b"{}").get("ok"):
                return False
    except (URLError, OSError, ValueError):
        pass
    fin = time.monotonic() + espera
    while time.monotonic() < fin:
        if _ping(url) is None:
            time.sleep(0.5)       # que el sistema libere el puerto
            return True
        time.sleep(0.3)
    return False


def _vigilar(est: Estado, apagar, segundos: float = OCIOSO_SEG, cada: float = 30) -> None:
    while True:
        time.sleep(cada)
        if est.ocioso(segundos):
            print("  Nadie la tiene abierta: se apaga sola.")
            apagar()
            return


def servir(cfg: Config, puerto: int = PUERTO, abrir: bool = True) -> None:
    url = f"http://127.0.0.1:{puerto}"
    abrir = abrir and not os.environ.get("EFICIENCIA_NO_ABRIR")
    vieja = _ping(url)
    if vieja is not None:
        # Si la abierta arrancó con otro código (se instaló o actualizó mientras seguía corriendo), se cierra y se
        # abre la nueva: si no, seguiría usando el programa viejo que tiene en memoria.
        if vieja.get("codigo") != utiles.version(cfg.raiz) and _cerrar_vieja(url):
            print("Había una Eficiencia con una versión anterior: se cerró para abrir la nueva.")
        else:
            print(f"Eficiencia ya estaba abierta: {url}")
            if abrir:
                abrir_ventana(url)
            return
    est = Estado(cfg)
    srv: ThreadingHTTPServer | None = None
    srv = ThreadingHTTPServer(("127.0.0.1", puerto), _manejador(est, lambda: srv.shutdown()))
    srv.daemon_threads = True
    print(f"\n  Eficiencia abierta en {url}\n  NO CIERRES ESTA VENTANA mientras la uses.\n")
    threading.Thread(target=_vigilar, args=(est, srv.shutdown), daemon=True).start()
    if abrir:
        threading.Timer(0.8, lambda: abrir_ventana(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    print("  Eficiencia cerrada.")
