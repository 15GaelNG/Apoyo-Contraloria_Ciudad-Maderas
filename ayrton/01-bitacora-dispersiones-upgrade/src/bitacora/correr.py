"""La corrida completa: revisar → lista de lotes → costo → descargar → generar → publicar.

Lo usan la terminal (`bitacora correr`) y la app (`bitacora app`). Cada paso avisa por `emitir(evento)`;
un evento es un dict {t, paso, estado, mensaje, ...} con estado en inicio | info | ok | aviso | error | fin.
Todo queda también en salida/corridas/<AAAA-MM-DD>/log.jsonl (es lo que se manda en "Mandar error").

Reglas del Downloader que se respetan aquí:
- Una descarga a la vez, al intervalo de la config (no se baja sin que la persona lo pida).
- Primero se calcula el costo SIN pedir nada (--dry-run); solo con el "sí" de la persona se corre con --yes.
- Desde aquí solo se EJECUTA `dl`; su código no se toca.
"""

from __future__ import annotations

import contextlib
import io
import json
import math
import os
import re
import subprocess
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

from .config import Config

MOTOR = Path(__file__).resolve().parents[2]
ARRANQUE = MOTOR / "tools" / "arranque.py"

Emitir = Callable[[dict], None]


class Detenida(Exception):
    """La corrida no puede seguir; `mensaje` dice qué hacer. `sistema` si es por sesión vencida."""

    def __init__(self, mensaje: str, sistema: str = ""):
        super().__init__(mensaje)
        self.sistema = sistema


class Pasajera(Detenida):
    """Falla que suele arreglarse sola esperando (el CRM no contestó, saturado, se fue el internet un rato).
    La corrida la reintenta sola (ver `ESPERAS_REINTENTO_MIN`); las demás (sesión vencida, acceso denegado,
    respuesta rara) se detienen de inmediato porque esperar no las arregla."""


# Minutos de espera antes de cada reintento automático de un paso. Retomar es seguro: dl no repite lo ya bajado.
ESPERAS_REINTENTO_MIN = (3, 5, 10)


@contextlib.contextmanager
def mantener_despierta():
    """Mientras corre, Windows no suspende el equipo (la pantalla sí se puede apagar). Mismo mecanismo que los
    reproductores de video: SetThreadExecutionState en ESTE hilo; al salir se suelta. Fuera de Windows no hace nada.
    Ojo: cerrar la tapa de la laptop puede dormirla igual (depende de la configuración de energía)."""
    k = None
    try:
        import ctypes
        k = ctypes.windll.kernel32
        k.SetThreadExecutionState(0x80000000 | 0x00000001)   # ES_CONTINUOUS | ES_SYSTEM_REQUIRED
    except Exception:
        k = None
    try:
        yield
    finally:
        if k is not None:
            try:
                k.SetThreadExecutionState(0x80000000)          # ES_CONTINUOUS: vuelve a lo normal
            except Exception:
                pass


@dataclass
class Paso:
    clave: str                      # nombre de la fuente en el motor (fuentes.DESCARGAS)
    titulo: str
    args: list[str]                 # argumentos de `dl` (sin --json/--yes/--interval)
    con_lotes: bool = True          # necesita la lista de lotes
    replay: bool = False            # después corre lo mismo con --replay (0 peticiones)
    peticiones: int = 0
    costo: str = ""
    incremental: bool = False       # solo los lotes que cambiaron (bitacora.incremental)
    por_lote: int = 1               # peticiones por lote (para estimar)
    armar: Callable[[list[str], Path], list[str]] | None = None   # args de dl para una lista de lotes


@dataclass
class Plan:
    lotes: int
    archivo_lotes: Path
    pasos: list[Paso] = field(default_factory=list)

    @property
    def peticiones(self) -> int:
        return sum(p.peticiones for p in self.pasos)

    def minutos(self, intervalo: float) -> int:
        # El limitador cuenta el intervalo desde el INICIO de la petición anterior: la respuesta ya va incluida.
        return round(self.peticiones * intervalo * 1.05 / 60)


def _con_archivo(*base: str):
    return lambda lotes, archivo: [*base, "--lots-file", str(archivo)]


def _gph(lotes: list[str], archivo: Path) -> list[str]:
    return ["gph", "statements", "--cached-index", *[x for lote in lotes for x in ("--lot", lote)]]


def lotes_en_panel(raiz: Path) -> set[str] | None:
    """Lotes que hoy aparecen en el panel de Dispersión (la descarga más reciente). None = no hay panel.
    Los que NO aparecen ya se dispersaron: salen de la hoja (universo.ajustar), así que no se les
    baja nada por lote (24-nov: eran 21 de 442)."""
    from .fuentes import panel
    from .fuentes.base import jsonl, ultima_carpeta
    carpeta = ultima_carpeta(raiz, panel.SISTEMA, panel.CARPETA, panel.TERMINADA)
    if carpeta is None:
        return None
    return {str(o.get("nombreLote") or "").strip().upper() for o in jsonl(carpeta / "filas.jsonl")
            if o.get("tipo_venta") == "Reestructura"}


def pasos(cfg: Config, archivo_lotes: Path, lotes: list[str]) -> list[Paso]:
    """En orden: primero lo que se baja completo (y sirve de señal), luego lo incremental."""
    inc = cfg.incremental

    def por_lotes(clave, titulo, armar, por_lote=1, replay=False):
        return Paso(clave, titulo, armar(lotes, archivo_lotes), replay=replay, incremental=inc,
                    por_lote=por_lote, armar=armar)

    edo = (por_lotes("estados_cuenta", "Estados de cuenta (Neodata)", _con_archivo("neo", "statements"))
           if cfg.estados_cuenta == "neodata" else
           por_lotes("estados_cuenta", "Estados de cuenta (GPH)", _gph))
    if not cfg.verificar_montos:
        # Sin "Verificar montos" no hay detector de dinero nuevo: el estado de cuenta se baja completo cada día,
        # que son pocos (solo lotes con leyenda de 2ª/3ª mensualidad, ~23) — mucho menos que el detector (~350).
        edo.incremental = False
    montos = ([Paso("mensualidades", "Verificar montos (detecta dinero nuevo)",
                    ["crm", "restructure-payments", "--lots-file", str(archivo_lotes)],
                    armar=_con_archivo("crm", "restructure-payments"))] if cfg.verificar_montos else [])
    return [
        Paso("panel", "Panel de dispersión", ["crm", "dispersion"], con_lotes=False),
        Paso("reporte", "Reporte de ventas (reestructura)", ["crm", "restructure-sales"], con_lotes=False),
        # "Verificar montos" (1 petición por lote): solo si está prendido en config (detector de dinero nuevo).
        *montos,
        por_lotes("historial_proceso", "Historial del proceso (fecha de jurídico)",
                  _con_archivo("crm", "restructure-process-history")),
        por_lotes("historial_contratacion", "Historial de contratación", _con_archivo("crm", "restructure-history")),
        # Con --neodata-only (Downloader, 24-nov) cuesta ~1 petición por lote: se baja la de TODOS cada día y
        # queda al día (el Downloader pide la completa solo si cambió algo que lo amerite).
        (Paso("ventana", "Ventanita de dispersión (solo la parte de Neodata)",
              ["crm", "dispersion-detail", "--lots-file", str(archivo_lotes), "--neodata-only"], replay=True,
              armar=lambda ls, a: ["crm", "dispersion-detail", "--lots-file", str(a), "--neodata-only"])
         if cfg.ventana_solo_neodata else
         por_lotes("ventana", "Ventanita de dispersión", _con_archivo("crm", "dispersion-detail"), por_lote=4, replay=True)),
        # Al final (27-nov): con la ventanita de HOY ya se sabe qué reubicaciones tienen disponible (ver
        # `reubicadas_sin_estado`); antes iba antes de la ventanita y en una PC nueva esas nunca se bajaban.
        edo,
    ]


ESTADO_REFRESCAR_DIAS = 7   # reubicación con disponible: se vuelve a bajar su estado de cuenta si es más viejo


def reubicadas_sin_estado(cfg: Config, lotes: list[str], hoy: str | None = None) -> set[str]:
    """Reubicaciones con disponible (según la ventanita más reciente) cuyo estado de cuenta falta o es viejo.

    La regla de saldo compara el CRM contra el dinero nuevo real (Neodata − traspaso) y para eso necesita los pagos
    del estado de cuenta (`reglas/vigencia.py`). Antes solo se bajaba el de los lotes con leyenda de 2ª/3ª
    mensualidad: en la PC de Ayrton había de días anteriores, pero en una instalación nueva (27-nov, PC de Gus)
    salieron 102 lotes «SIN ESTADO DE CUENTA» y ~18 de más «para dispersar». Se piden solo los que faltan o tienen
    más de `ESTADO_REFRESCAR_DIAS` días (el aviso salta a los `dias_max["estados_cuenta"]`): la 1ª vez ~160, luego pocos."""
    from datetime import date

    from .fuentes import estados_cuenta, ventana
    from .fuentes.base import fechas_por_lote, num, ultima_carpeta
    carpeta = ultima_carpeta(cfg.descargas, ventana.SISTEMA, ventana.CARPETA, ventana.TERMINADA)
    if carpeta is None:
        return set()
    datos = ventana.leer(carpeta)
    fechas = fechas_por_lote(cfg.descargas, estados_cuenta)
    hoy_d = date.fromisoformat(hoy) if hoy else date.today()
    out = set()
    for lote in lotes:
        d = datos.get(lote) or {}
        origen = ((d.get("totales") or {}).get("origen") or "").split(",")
        disponible = num((d.get("saldos") or {}).get("suma disponible usuarios")) or 0
        if not any(o and o != lote for o in origen) or disponible <= cfg.tolerancia_pesos:
            continue
        f = fechas.get(lote)
        try:
            viejo = f is None or (hoy_d - date.fromisoformat(f)).days > ESTADO_REFRESCAR_DIAS
        except ValueError:
            viejo = True
        if viejo:
            out.add(lote)
    return out


# ---------------------------------------------------------------- llamar a dl
def comando_dl(cfg: Config, *args: str) -> list[str]:
    return [sys.executable, "-X", "utf8", str(ARRANQUE), "--venv", str(cfg.downloader / ".venv"), "downloader", *args]


def _json_final(texto: str) -> dict:
    """`dl --json` imprime un objeto JSON al final (puede haber texto antes)."""
    t = texto.strip()
    for i in [0] + [k + 1 for k, c in enumerate(t) if c == "\n" and t[k + 1:k + 2] == "{"]:
        try:
            return json.loads(t[i:])
        except ValueError:
            continue
    return {}


# La lista del panel de Dispersión (Comisiones/getDataDispersionPago) es UNA petición pesada: en unas PCs/redes tarda
# más de los 2 min que el Downloader espera por defecto (DL_TIMEOUT) y fallaba 3 veces seguidas («sin conexión tras
# 3 reintentos», 27-nov, PC del compañero de auditoría). A esas dos descargas se les da más tiempo.
ESPERA_LISTA_MS = 10 * 60 * 1000
CON_LISTA_PESADA = ("panel", "ventana")


def dl(cfg: Config, args: list[str], emitir: Emitir | None = None, paso: str = "",
       espera_ms: int | None = None) -> tuple[int, dict]:
    """Corre `dl <args> --json`; reenvía su avance (stderr) como eventos y devuelve (código, json)."""
    env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    if espera_ms:
        env["DL_TIMEOUT"] = str(espera_ms)
    proc = subprocess.Popen(comando_dl(cfg, *args, "--json"), cwd=cfg.downloader, env=env, text=True,
                            encoding="utf-8", errors="replace", stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    salida: list[str] = []
    ultima: list[str] = []

    def leer_err():
        for linea in proc.stderr:
            linea = linea.rstrip()
            if linea:
                ultima[:] = [linea]
            if linea and emitir:
                emitir({"paso": paso, "estado": "info", "mensaje": linea})

    import threading
    hilo = threading.Thread(target=leer_err, daemon=True)
    hilo.start()
    for linea in proc.stdout:
        salida.append(linea)
    proc.wait()
    hilo.join(timeout=5)
    r = _json_final("".join(salida))
    if proc.returncode and not (r or {}).get("mensaje") and ultima:
        cabeza, _, resto = ultima[0].partition(": ")   # «modulo.Excepcion: motivo» → «motivo»
        r = {**(r or {}), "mensaje": resto if resto and " " not in cabeza else ultima[0]}
    return proc.returncode, r


def _con_leyenda(bit, lotes: list[str], cfg: Config, control: dict | None = None) -> list[str]:
    """Lotes con leyenda de pago hasta la 2ª/3ª mensualidad (comentarios de Bere, historial de contratación o, desde el
    10-dic, columnas APLICA 2DA / 3ERA MENS del Control UPGRADE).
    Son los ÚNICOS que necesitan estado de cuenta (GPH/Neodata): lo demás sale de la ventanita del CRM."""
    from .expediente import _leyenda
    from .fuentes import historial_contratacion
    from .fuentes.base import LOTE_RE, leer_varias
    try:
        historial, _ = leer_varias(cfg.descargas, historial_contratacion)
    except Exception:
        historial = {}
    out = []
    for fila in bit.filas.values():
        m = LOTE_RE.match(str(fila.get("C", "")).strip().upper())
        lote = m.group() if m else ""
        if lote in lotes and lote not in out and max(
                ((control or {}).get(lote) or {}).get("mensualidad") or 0,
                _leyenda(historial.get(lote, [])),
                _leyenda([{"comentario": fila.get("AB")}, {"comentario": fila.get("AC")}])):
            out.append(lote)
    return [l for l in lotes if l in out]


def _cuantos_lotes(args: list[str]) -> int:
    """Lotes que pide un comando de dl (--lots-file o --lot repetido); 1 si es una descarga masiva."""
    if "--lots-file" in args:
        f = Path(args[args.index("--lots-file") + 1])
        try:
            return sum(1 for l in f.read_text(encoding="utf-8").splitlines() if l.strip())
        except OSError:
            return 0
    return args.count("--lot") or 1


def _lee_neodata() -> bool:
    """¿El motor lee los estados de cuenta de Neodata? (es uno de los orígenes de fuentes.estados_cuenta)"""
    from .fuentes import estados_cuenta
    return any(o.sistema == "neo" for o in estados_cuenta.ORIGENES)


def _peticiones(r: dict) -> int:
    """Peticiones del plan de `dl --dry-run --json`."""
    pl = r.get("plan") or {}
    if pl.get("peticiones"):
        return int(pl["peticiones"])
    # El texto del costo es el cálculo fino (p. ej. --neodata-only: 1 por lote aunque por_elemento diga 4).
    import re
    m = re.search(r"([\d,]+) peticiones", str(pl.get("costo") or ""))
    if m:
        return int(m.group(1).replace(",", ""))
    return int(pl.get("estimado") or 0) * int(pl.get("por_elemento") or 1) + int(pl.get("previas") or 0)


_SESION = {"neo": "Neodata", "gph": "GPH", "crm": "CRM"}


def contrato_de_prueba_neo(raiz: Path) -> str | None:
    """Un contrato de Neodata ya conocido (EMP:ID), de la última descarga de estados de cuenta, para probar la sesión
    con `--id` (2 peticiones; por lote haría falta el catálogo de clientes, ~115 MB). None si nunca se ha bajado."""
    base = Path(raiz) / "neo" / "estados_cuenta"
    for dia in sorted((d for d in base.glob("*") if d.is_dir()), reverse=True):
        hechos = dia / "hechos.txt"
        if not hechos.is_file():
            continue
        for renglon in hechos.read_text(encoding="utf-8", errors="ignore").splitlines():
            clave = renglon.split("\t")[0].strip()
            if "-" in clave:
                emp, num = clave.rsplit("-", 1)
                if emp and num.isdigit():
                    return f"{emp}:{num}"
    return None


SIN_NEODATA = ("Neodata: la sesión no está vigente, así que no se genera la hoja del día (sin estados de cuenta las "
               "mensualidades y reubicaciones saldrían mal). Renueva la sesión y vuelve a presionar «Generar».")


REINTENTAR = "Vuelve a presionar «Generar»: lo que ya se bajó hoy no se repite, sigue desde donde se quedó."


def avance(r: dict | None) -> dict:
    """El conteo que da dl al final: descargados (nuevos), saltados (ya estaban de hoy: se retomó), fallidos, vacios."""
    a = (r or {}).get("avance") or {}
    return {k: int(a.get(k) or 0) for k in ("descargados", "saltados", "fallidos", "vacios")}


def texto_avance(r: dict | None) -> str:
    a = avance(r)
    partes = []
    if a["descargados"]:
        partes.append(f"{a['descargados']} nuevos")
    if a["saltados"]:
        partes.append(f"{a['saltados']} ya estaban de hoy (se retomó)")
    if a["fallidos"]:
        partes.append(f"{a['fallidos']} no se pudieron bajar")
    return " · ".join(partes)


def _revisar_resultado(paso: Paso, codigo: int, r: dict) -> None:
    msj = str(r.get("mensaje") or r.get("estado") or "")
    a = avance(r)
    if codigo == 0 and r.get("estado") not in ("error", "detenido"):
        # dl dice «completo» aunque TODO haya fallado (27-nov: el panel sin conexión salió «completo»)
        if a["fallidos"] and not (a["descargados"] or a["saltados"] or a["vacios"]):
            raise Pasajera(f"{paso.titulo}: el {_SESION.get(paso.args[0], paso.args[0])} no contestó. {REINTENTAR}")
        return
    bajo = msj.lower()
    sistema = paso.args[0]
    if "sesión" in bajo or "sesion" in bajo or "token" in bajo or "login" in bajo:
        raise Detenida(f"{_SESION.get(sistema, sistema)}: {msj}", sistema=sistema)
    if "sin conexión" in bajo or "sin conexion" in bajo or "timeout" in bajo or "timed out" in bajo:
        raise Pasajera(f"{paso.titulo}: el {_SESION.get(sistema, sistema)} no contestó a tiempo. {REINTENTAR}")
    if "reintentos" in bajo and ("429" in bajo or re.search(r"\b5\d\d\b", bajo)):
        raise Pasajera(f"{paso.titulo}: el {_SESION.get(sistema, sistema)} está saturado. {REINTENTAR}")
    if "horario" in bajo:
        raise Detenida(f"{paso.titulo}: {msj} (el CRM solo deja descargar el historial en horario de oficina)")
    raise Detenida(f"{paso.titulo}: {msj or f'dl terminó con código {codigo}'}")


# ---------------------------------------------------------------- la corrida
class Corrida:
    def __init__(self, cfg: Config, emitir: Emitir | None = None):
        self.cfg = cfg
        self.dia = datetime.now().strftime("%Y-%m-%d")
        self.carpeta = cfg.salida / "corridas" / self.dia
        self.carpeta.mkdir(parents=True, exist_ok=True)
        self.log = self.carpeta / "log.jsonl"
        self.dormir: Callable[[float], None] = time.sleep   # las pruebas lo cambian para no esperar de verdad
        # Ya hubo una corrida hoy (p. ej. se interrumpió): lo ya bajado se salta, el costo de arriba es el máximo.
        self.retoma = self.log.is_file() and self.log.stat().st_size > 0
        self._emitir = emitir
        self.confirmar: Callable[[Plan], bool] | None = None   # para volver a preguntar si hace falta más
        self.lotes_corrida: list[str] = []
        self.lotes_mensualidad: list[str] | None = None        # None = no se sabe: estado de cuenta de todos
        self.sin_estados = False                               # True = se omite el estado de cuenta
        self.en_panel: set[str] | None = None                  # lotes en el panel de Dispersión (ver lotes_de)

    def lotes_de(self, p: Paso) -> list[str]:
        """Los lotes que le tocan a un paso:
        - ninguno que ya no esté en el panel de Dispersión (sale de la hoja: no necesita datos);
        - "Verificar montos", solo los del Reporte de ventas (a los demás no se les puede pedir);
        - el estado de cuenta, los de leyenda de 2ª/3ª mensualidad + las reubicaciones con disponible que no tienen
          estado de cuenta al día (`reubicadas_sin_estado`)."""
        base = self.lotes_corrida
        if p.clave in ("panel", "reporte"):
            return base
        if self.en_panel:
            base = [l for l in base if l in self.en_panel]
        if p.clave == "mensualidades":
            from .incremental import lotes_del_reporte
            rep = lotes_del_reporte(self.cfg.descargas)
            if rep is not None:
                base = [l for l in base if l in rep]
        if p.clave == "estados_cuenta" and self.cfg.estados_solo_mensualidad and self.lotes_mensualidad is not None:
            quiero = set(self.lotes_mensualidad) | reubicadas_sin_estado(self.cfg, base)
            base = [l for l in base if l in quiero]
        return base

    def _archivo_de(self, p: Paso) -> list[str]:
        """Escribe la lista de lotes del paso y devuelve sus args de dl (si el paso trabaja por lote)."""
        suyos = self.lotes_de(p)
        sub = self.carpeta / f"lotes_{p.clave}_todos.txt"
        sub.write_text("\n".join(suyos) + ("\n" if suyos else ""), encoding="utf-8")
        return p.armar(suyos, sub)

    def emitir(self, ev: dict) -> None:
        ev = {"t": datetime.now().isoformat(timespec="seconds"), **ev}
        with open(self.log, "a", encoding="utf-8") as f:
            f.write(json.dumps(ev, ensure_ascii=False, default=str) + "\n")
        if self._emitir:
            self._emitir(ev)

    # 1. revisar
    def revisar(self) -> dict:
        self.emitir({"paso": "revisar", "estado": "inicio", "mensaje": "Revisando sesiones y configuración"})
        from .config import faltantes
        falta = faltantes(self.cfg)
        if falta:
            raise Detenida("Falta configurar: " + "; ".join(falta))
        if self.cfg.estados_cuenta == "neodata" and not _lee_neodata():
            # No detiene: solo los lotes con leyenda de 2ª/3ª mensualidad quedan para revisar en Neodata.
            self.sin_estados = True
            self.emitir({"paso": "revisar", "estado": "aviso",
                         "mensaje": "El motor aún no lee los estados de cuenta de Neodata: se omiten; los lotes con "
                                    "leyenda de 2ª/3ª mensualidad quedarán para revisar a mano"})
        codigo, doc = dl(self.cfg, ["doctor"])
        if not doc:
            raise Detenida(f"No pude correr el Downloader (código {codigo}). ¿Está instalado en {self.cfg.downloader}?")
        for s, info in (doc.get("sistemas") or {}).items():
            if info.get("en_curso"):
                raise Detenida(f"Hay otra descarga de {info.get('nombre', s)} en curso. Espera a que termine.")
        if self.cfg.estados_cuenta == "neodata" and not self.sin_estados:
            self._probar_neodata()
        self.emitir({"paso": "revisar", "estado": "ok", "mensaje": "Todo listo", "doctor": doc.get("sistemas")})
        return doc

    def _probar_neodata(self) -> None:
        """11-dic: sin sesión de Neodata no se genera la hoja del día. `dl doctor` no lo sabe (la cookie «se renueva con
        cada petición»), así que se pide UN estado de cuenta ya conocido: 2 peticiones (sesión + 1)."""
        contrato = contrato_de_prueba_neo(self.cfg.descargas)
        if not contrato:   # nunca se ha bajado nada de Neodata: lo detiene el paso de estados de cuenta
            return
        self.emitir({"paso": "revisar", "estado": "inicio", "mensaje": "Probando la sesión de Neodata"})
        codigo, r = dl(self.cfg, ["neo", "statements", "--id", contrato, "--refresh", "--yes",
                                  "--interval", f"{self.cfg.intervalo:g}"])
        msj = str(r.get("mensaje") or "")
        if any(k in msj.lower() for k in ("sesión", "sesion", "token", "login")):
            raise Detenida(f"{SIN_NEODATA} ({msj})", sistema="neo")
        if codigo != 0 or r.get("estado") in ("error", "detenido"):
            raise Detenida(f"No pude comprobar la sesión de Neodata ({msj or f'código {codigo}'}). {REINTENTAR}",
                           sistema="neo")

    # 2. lista de lotes
    def lotes(self) -> tuple[list[str], Path]:
        self.emitir({"paso": "lotes", "estado": "inicio", "mensaje": "Leyendo la bitácora de Bere (en vivo)"})
        from .fuentes import bitacora_bere
        from .fuentes.base import LOTE_RE
        cfg = self.cfg
        from . import cuenta_lectura
        if cfg.bere_sheet_id and cuenta_lectura.hay_sesion(cfg):
            bit, _ = bitacora_bere.leer_google(cuenta_lectura.para_leer(cfg), cfg.bere_sheet_id)
        else:
            raise Detenida("No hay sesión de Google: conéctala en la app (o `bitacora login`).")
        asignados = None if cfg.todos or not cfg.asignados else set(cfg.asignados)
        lotes = []
        for fila in sorted(bit.filas.values(), key=lambda f: f["_fila"]):
            if asignados and str(fila.get("AD", "")).strip().upper() not in asignados:
                continue
            m = LOTE_RE.match(str(fila.get("C", "")).strip().upper())
            if m and m.group() not in lotes:
                lotes.append(m.group())
        archivo = self.carpeta / "lotes.txt"
        archivo.write_text("\n".join(lotes) + "\n", encoding="utf-8")
        control = None
        if cfg.control_ids:
            try:   # el Control también marca la leyenda (10-dic); sin él se sigue con CRM y comentarios
                from .fuentes import control_upgrade
                control = control_upgrade.leer_google(cuenta_lectura.para_leer(cfg), list(cfg.control_ids))
            except Exception:
                control = None
        self.lotes_mensualidad = _con_leyenda(bit, lotes, cfg, control)
        self.emitir({"paso": "lotes", "estado": "ok",
                     "mensaje": f"Pestaña {bit.hoja}: {len(lotes)} lotes ({len(self.lotes_mensualidad)} con leyenda de "
                                "2ª/3ª mensualidad: solo a esos se les pide estado de cuenta)"})
        return lotes, archivo

    # 3. costo (sin pedir nada)
    def planear(self, lotes: list[str], archivo: Path) -> Plan:
        self.emitir({"paso": "costo", "estado": "inicio", "mensaje": "Calculando cuántas peticiones se necesitan (sin pedir nada)"})
        plan = Plan(len(lotes), archivo, [p for p in pasos(self.cfg, archivo, lotes)
                                          if not (self.sin_estados and p.clave == "estados_cuenta")])
        self.lotes_corrida = lotes
        self._actualizar_panel()
        for p in plan.pasos:
            suyos = self.lotes_de(p)
            if p.armar:                               # solo los lotes que le tocan (ver lotes_de)
                p.args = self._archivo_de(p)
            if p.incremental:
                # Estimado con lo que ya hay: el dinero nuevo de hoy se sabe hasta bajar "Verificar montos",
                # así que se suma un margen. Si al final hace falta más, se vuelve a preguntar.
                from . import incremental
                sel = incremental.elegir(p.clave, suyos, self.cfg.descargas, self.cfg)
                margen = math.ceil(len(suyos) * 0.05) + 5 if suyos else 0
                n = min(len(suyos), len(sel.refrescar) + margen)
                p.peticiones = n * p.por_lote + (1 if n else 0)
                p.costo = f"~{n} de {len(suyos)} lotes, ~{p.peticiones} peticiones (solo los que cambian)"
                self.emitir({"paso": "costo", "estado": "info", "mensaje": f"{p.titulo}: {p.costo} · {sel.texto()}"})
                continue
            codigo, r = dl(self.cfg, [*p.args, "--dry-run", "--interval", f"{self.cfg.intervalo:g}"])
            if not r:
                raise Detenida(f"{p.titulo}: no pude calcular el costo (código {codigo})")
            p.peticiones = _peticiones(r)
            p.costo = str((r.get("plan") or {}).get("costo") or "")
            self.emitir({"paso": "costo", "estado": "info", "mensaje": f"{p.titulo}: {p.costo or 'ya está descargado'}"})
        self.emitir({"paso": "costo", "estado": "ok", "peticiones": plan.peticiones,
                     "minutos": plan.minutos(self.cfg.intervalo),
                     "retoma": self.retoma,
                     "mensaje": f"~{plan.peticiones} peticiones, ~{plan.minutos(self.cfg.intervalo)} min"
                                + (" como máximo: hoy ya se bajó una parte y eso no se repite" if self.retoma else "")})
        return plan

    # 4. descargar
    def descargar(self, plan: Plan) -> None:
        if plan.peticiones > self.cfg.tope_peticiones:
            raise Detenida(f"La corrida pediría ~{plan.peticiones} peticiones y el tope es {self.cfg.tope_peticiones}. "
                           "Avísale a Ayrton.")
        aprobado, gastado = plan.peticiones, 0
        for i, p in enumerate(plan.pasos, 1):
            self.emitir({"paso": "descargar", "estado": "inicio", "fuente": p.clave, "i": i, "de": len(plan.pasos),
                         "mensaje": f"{i}/{len(plan.pasos)} {p.titulo}"})
            args = p.args
            if p.armar and not p.incremental:     # con el panel de HOY ya bajado: la lista definitiva del paso
                args = self._archivo_de(p)
            if p.incremental:
                args, costo = self._solo_cambios(p)
                if args is None:
                    self.emitir({"paso": "descargar", "estado": "ok", "fuente": p.clave, "i": i, "de": len(plan.pasos),
                                 "mensaje": f"{p.titulo}: nada cambió, se usa lo que ya hay"})
                    continue
                if gastado + costo > aprobado * 1.1 + 20:
                    extra = Plan(plan.lotes, plan.archivo_lotes,
                                 [Paso(p.clave, p.titulo, args, peticiones=gastado + costo - aprobado,
                                       costo=f"hoy cambiaron más lotes de lo estimado: ~{costo} peticiones")])
                    if not (self.confirmar and self.confirmar(extra)):
                        raise Detenida(f"{p.titulo}: se necesitaban más peticiones de las aprobadas y se canceló")
                    aprobado = gastado + costo
                gastado += costo
            else:
                gastado += p.peticiones
            # Cuántos lotes trae esta descarga: el panel cuenta los «✓ LOTE» que imprime dl y saca el % real.
            self.emitir({"paso": "descargar", "estado": "lotes", "fuente": p.clave, "i": i, "de": len(plan.pasos),
                         "total": _cuantos_lotes(args), "mensaje": f"{p.titulo}: {_cuantos_lotes(args)} lotes"})
            try:
                codigo, r = self._bajar(p, args, i, len(plan.pasos))
            except Detenida as ex:
                if p.clave != "estados_cuenta" or ex.sistema == "neo":   # 11-dic: sin Neodata no hay hoja del día
                    if ex.sistema == "neo":
                        raise Detenida(f"{SIN_NEODATA} ({ex})", sistema="neo") from ex
                    raise
                # Sin sesión de GPH/Neodata no se detiene todo: solo los lotes con leyenda de 2ª/3ª mensualidad
                # quedan para revisar a mano (la regla `mensualidad` lo dice).
                self.emitir({"paso": "descargar", "estado": "aviso", "fuente": p.clave, "i": i, "de": len(plan.pasos),
                             "mensaje": f"{p.titulo}: no se pudo ({ex}). Sigo sin ellos: los lotes con leyenda de "
                                        "mensualidad quedarán para revisar en Neodata"})
                continue
            if p.replay:
                codigo, r = dl(self.cfg, [*args, "--replay"], self.emitir, "descargar")
                _revisar_resultado(p, codigo, r)
            if p.clave == "ventana" and self.cfg.verificar_montos:
                self._comparar_senales()
            if p.clave == "panel":
                self._actualizar_panel()
            cuenta = texto_avance(r)
            if avance(r)["fallidos"]:   # unos sí y otros no: se sigue; los que faltan se reintentan la próxima vez
                self.emitir({"paso": "descargar", "estado": "aviso", "fuente": p.clave, "i": i, "de": len(plan.pasos),
                             "mensaje": f"{p.titulo}: {cuenta}. {REINTENTAR}"})
                continue
            self.emitir({"paso": "descargar", "estado": "ok", "fuente": p.clave, "i": i, "de": len(plan.pasos),
                         "mensaje": f"{p.titulo}: {cuenta or r.get('estado', 'listo')}"})

    def _bajar(self, p: Paso, args: list[str], i: int, de: int) -> tuple[int, dict]:
        """Corre la descarga del paso. Si falla por algo pasajero (o quedan lotes fallidos), espera y la reintenta
        sola: dl retoma, no repite lo ya bajado. Tras `ESPERAS_REINTENTO_MIN` se rinde con el último error."""
        espera = ESPERA_LISTA_MS if p.clave in CON_LISTA_PESADA else None
        for intento in range(len(ESPERAS_REINTENTO_MIN) + 1):
            ultimo = intento == len(ESPERAS_REINTENTO_MIN)
            codigo, r = dl(self.cfg, [*args, "--yes", "--interval", f"{self.cfg.intervalo:g}"], self.emitir,
                           "descargar", espera_ms=espera)
            try:
                _revisar_resultado(p, codigo, r)
                if avance(r)["fallidos"] and not ultimo:
                    raise Pasajera(f"{p.titulo}: {texto_avance(r)}")
                return codigo, r
            except Pasajera as ex:
                if ultimo:
                    raise Pasajera(f"{ex} (ya lo reintenté solo {len(ESPERAS_REINTENTO_MIN)} veces)") from ex
                minutos = ESPERAS_REINTENTO_MIN[intento]
                motivo = str(ex).replace(" " + REINTENTAR, "").rstrip(".")
                self.emitir({"paso": "descargar", "estado": "espera", "fuente": p.clave, "i": i, "de": de,
                             "reintento": intento + 1, "de_reintentos": len(ESPERAS_REINTENTO_MIN),
                             "segundos": minutos * 60,
                             "mensaje": f"{motivo}. Lo reintento solo en {minutos} min "
                                        f"({intento + 1} de {len(ESPERAS_REINTENTO_MIN)}); no tienes que hacer nada"})
                self.dormir(minutos * 60)
                self.emitir({"paso": "descargar", "estado": "inicio", "fuente": p.clave, "i": i, "de": de,
                             "mensaje": f"{i}/{de} {p.titulo} (reintento {intento + 1} de {len(ESPERAS_REINTENTO_MIN)})"})
        raise AssertionError("inalcanzable")

    def _actualizar_panel(self) -> None:
        """Quién sigue en el panel de Dispersión; a los que ya no están no se les baja nada por lote."""
        en = lotes_en_panel(self.cfg.descargas)
        self.en_panel = en or None                 # panel vacío o sin descarga: no se filtra (por seguridad)
        if self.en_panel:
            # Lotes NUEVOS del panel (3-dic): entran a la hoja de hoy (universo.ajustar), así que también se les
            # bajan sus datos. Con la misma seguridad que allá: si el panel parece incompleto, no se agrega nada.
            from . import universo
            asignados = None if self.cfg.todos or not self.cfg.asignados else set(self.cfg.asignados)
            en_comun = sum(1 for l in self.lotes_corrida if l in self.en_panel)
            confiable = en_comun >= universo.MINIMO_EN_COMUN * len(self.lotes_corrida)
            if confiable and (asignados is None or universo.ASIGNAR_NUEVOS in asignados):
                nuevos = sorted(self.en_panel - set(self.lotes_corrida))
                if nuevos:
                    self.lotes_corrida = [*self.lotes_corrida, *nuevos]
                    (self.carpeta / "lotes_nuevos_del_panel.txt").write_text("\n".join(nuevos) + "\n", encoding="utf-8")
                    self.emitir({"paso": "descargar", "estado": "info",
                                 "mensaje": f"{len(nuevos)} lotes nuevos en el panel: se agregan a la hoja de hoy"})
            fuera = [l for l in self.lotes_corrida if l not in self.en_panel]
            (self.carpeta / "lotes_fuera_del_panel.txt").write_text("\n".join(fuera) + ("\n" if fuera else ""),
                                                                    encoding="utf-8")
            if fuera:
                self.emitir({"paso": "descargar", "estado": "info",
                             "mensaje": f"{len(fuera)} lotes ya no están en el panel (ya dispersados): no se les baja nada"})

    def _comparar_senales(self) -> None:
        """Semana de prueba: deja en la carpeta de la corrida si Neodata y "Verificar montos" vieron el mismo
        dinero nuevo (incremental.comparar_senales). Nunca detiene la corrida."""
        from . import incremental
        try:
            c = incremental.comparar_senales(self.cfg.descargas, self.lotes_corrida, self.dia)
        except Exception as ex:   # es solo una medición
            self.emitir({"paso": "descargar", "estado": "aviso", "mensaje": f"No se pudo comparar señales: {ex}"})
            return
        (self.carpeta / "comparacion_senales.json").write_text(json.dumps(c, ensure_ascii=False, indent=1),
                                                               encoding="utf-8")
        self.emitir({"paso": "descargar", "estado": "info",
                     "mensaje": f"Dinero nuevo — lo vieron ambas: {len(c['ambas'])}, solo Neodata: {len(c['solo_neodata'])}, "
                                f"solo Verificar montos: {len(c['solo_montos'])}, sin cambio: {c['ninguna']}, "
                                f"sin comparar: {c['sin_comparar']}"})

    def _solo_cambios(self, p: Paso) -> tuple[list[str] | None, int]:
        """Con los datos de HOY (panel y Verificar montos ya bajados): qué lotes de esta fuente cambiaron.
        Deja la lista y los motivos en la carpeta de la corrida. Devuelve (args de dl, peticiones) o (None, 0)."""
        from . import incremental
        sel = incremental.elegir(p.clave, self.lotes_de(p), self.cfg.descargas, self.cfg)
        archivo = self.carpeta / f"lotes_{p.clave}.txt"
        archivo.write_text("\n".join(sel.refrescar) + ("\n" if sel.refrescar else ""), encoding="utf-8")
        (self.carpeta / f"motivos_{p.clave}.json").write_text(
            json.dumps(sel.motivos, ensure_ascii=False, indent=1), encoding="utf-8")
        self.emitir({"paso": "descargar", "estado": "info",
                     "mensaje": f"{p.titulo}: {len(sel.refrescar)} de {len(self.lotes_corrida)} lotes · {sel.texto()}"})
        if not sel.refrescar:
            return None, 0
        args = p.armar(sel.refrescar, archivo)
        codigo, r = dl(self.cfg, [*args, "--dry-run", "--interval", f"{self.cfg.intervalo:g}"])
        costo = _peticiones(r) if r else len(sel.refrescar) * p.por_lote + 1
        return args, costo

    # 5 y 6. generar y publicar (el motor de siempre)
    def _motor(self, paso: str, funcion) -> object:
        self.emitir({"paso": paso, "estado": "inicio", "mensaje": "Generando la hoja" if paso == "generar" else "Publicando en Google Sheets"})
        buf = _Lineas(lambda t: self.emitir({"paso": paso, "estado": "info", "mensaje": t}))
        with contextlib.redirect_stdout(buf):
            r = funcion(self.cfg)
        buf.flush()
        return r

    def generar(self) -> dict:
        from . import cli
        resumen = self._motor("generar", cli.generar)
        self.emitir({"paso": "generar", "estado": "ok", "mensaje": f"{resumen['para_revisar']} para revisar y {resumen['con_advertencia']} con advertencia",
                     "etiquetas": dict(resumen["etiquetas"])})
        return resumen

    def publicar(self) -> str:
        from . import cli
        url = ""
        if self.cfg.sheet_id:   # libro de prueba: solo en la PC de Ayrton (en la de Bere no se configura)
            self._motor("publicar", cli.publicar)
            url = f"https://docs.google.com/spreadsheets/d/{self.cfg.sheet_id}"
            self.emitir({"paso": "publicar", "estado": "ok", "mensaje": "Publicado en el libro de prueba", "url": url})
        if self.cfg.permitir_bitacora_real:
            # Libro REAL de Bere: crea la pestaña de hoy, o la actualiza si ya existe (se puede presionar dos veces).
            r = self._motor("publicar", cli.publicar_bere)
            url, self.modo = r["url"], r["modo"]
            self.emitir({"paso": "publicar", "estado": "ok", "url": url, "modo": self.modo,
                         "mensaje": f"Libro de Bere: «{r['nombre']}» {self.modo}"})
        return url


class _Lineas(io.TextIOBase):
    """Convierte lo que imprime el motor en eventos, una línea a la vez."""

    def __init__(self, cb):
        self.cb, self.buf = cb, ""

    def write(self, s):
        self.buf += s
        while "\n" in self.buf:
            linea, self.buf = self.buf.split("\n", 1)
            if linea.strip():
                self.cb(linea.rstrip())
        return len(s)

    def flush(self):
        if self.buf.strip():
            self.cb(self.buf.rstrip())
        self.buf = ""


def correr(cfg: Config, emitir: Emitir | None = None, confirmar: Callable[[Plan], bool] | None = None,
           solo_costo: bool = False) -> dict:
    """Todo seguido. `confirmar(plan)` decide si se descarga (la app pregunta; la terminal usa input())."""
    c = Corrida(cfg, emitir)
    c.confirmar = confirmar
    with mantener_despierta():
        return _correr(c, confirmar, solo_costo)


def _correr(c: "Corrida", confirmar, solo_costo: bool) -> dict:
    try:
        c.revisar()
        lotes, archivo = c.lotes()
        plan = c.planear(lotes, archivo)
        if solo_costo:
            c.emitir({"paso": "fin", "estado": "fin", "mensaje": "Solo costo: no se pidió nada"})
            return {"plan": plan}
        if plan.peticiones and not (confirmar and confirmar(plan)):
            c.emitir({"paso": "fin", "estado": "fin", "mensaje": "Cancelado: no se descargó nada"})
            return {"plan": plan, "cancelado": True}
        c.descargar(plan)
        resumen = c.generar()
        url = c.publicar()
        actualizada = getattr(c, "modo", "") == "actualizada"
        c.emitir({"paso": "fin", "estado": "fin", "url": url, "modo": getattr(c, "modo", ""),
                  "mensaje": "¡Listo! Tu hoja de hoy quedó actualizada" if actualizada else "¡Listo! Tu hoja del día está publicada"})
        return {"plan": plan, "resumen": resumen, "url": url}
    except Detenida as ex:
        c.emitir({"paso": "fin", "estado": "error", "mensaje": str(ex), "sistema": ex.sistema})
        raise
    except Exception as ex:   # cualquier otra cosa: queda en el log para "Mandar error"
        import traceback
        c.emitir({"paso": "fin", "estado": "error", "mensaje": f"Error inesperado: {ex}", "detalle": traceback.format_exc()})
        raise
