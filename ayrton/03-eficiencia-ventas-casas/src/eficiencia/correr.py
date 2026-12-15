"""La corrida de un mes: revisar → descargas base → costo → (sí) → descargas por usuario y lote → foto → Sheet → Excel.

Lo usan la terminal (`eficiencia generar 2026 11`) y el panel (`eficiencia app`). Cada paso avisa con
`emitir(evento)`: un dict {t, paso, estado, mensaje, ...}, con estado igual a inicio | info | ok | aviso | espera |
error | fin. Todo queda también en salida/corridas/<AAAA-MM-DD>/log.jsonl (es lo que se manda en «Mandar error»).

Reglas del Downloader que se respetan (adaptado de la Bitácora Upgrade):
- una descarga a la vez, al intervalo de la config; nunca se baja el intervalo;
- primero se calcula el costo SIN pedir nada (--dry-run) y solo con el «sí» de la persona se corre con --yes;
- tope de peticiones por corrida: si se pasa, se detiene y pide avisar;
- «detenido» o «error» → se para y se explica; lo pasajero (sin conexión, saturado) se reintenta solo con espera;
- desde aquí solo se EJECUTA `dl`; su código no se toca.

Las descargas base (lista de usuarios y los tres reportes de ventas, ~8 peticiones) se bajan sin preguntar: son
fijas, baratas y las necesita el cálculo del costo de lo demás.
"""
from __future__ import annotations

import contextlib
import datetime as dt
import json
import os
import re
import subprocess
import sys
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from . import foto as foto_mod
from .config import Config, faltantes

RAIZ = Path(__file__).resolve().parents[2]
ARRANQUE = RAIZ / "tools" / "arranque.py"
Emitir = Callable[[dict], None]
ESPERAS_REINTENTO_MIN = (3, 5, 10)
REINTENTAR = "Vuelve a presionar «Generar»: lo que ya se bajó hoy no se repite, sigue desde donde se quedó."
_SIN_VENTANA = getattr(subprocess, "CREATE_NO_WINDOW", 0)
NOMBRE_SISTEMA = {"crm": "CRM Terrenos", "casas": "CRM Casas"}


class Detenida(Exception):
    """La corrida no puede seguir; el mensaje dice qué hacer. `sistema` si es por sesión vencida."""

    def __init__(self, mensaje: str, sistema: str = ""):
        super().__init__(mensaje)
        self.sistema = sistema


class Pasajera(Detenida):
    """Falla que suele arreglarse sola esperando (el CRM no contestó, saturado, se fue el internet un rato)."""


@contextlib.contextmanager
def mantener_despierta():
    """Mientras corre, Windows no suspende el equipo (SetThreadExecutionState en este hilo)."""
    k = None
    try:
        import ctypes
        k = ctypes.windll.kernel32
        k.SetThreadExecutionState(0x80000000 | 0x00000001)
    except Exception:
        k = None
    try:
        yield
    finally:
        if k is not None:
            try:
                k.SetThreadExecutionState(0x80000000)
            except Exception:
                pass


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


def dl(cfg: Config, args: list[str], emitir: Emitir | None = None, paso: str = "") -> tuple[int, dict]:
    """Corre `dl <args> --json`; reenvía su avance (stderr) como eventos y devuelve (código, json)."""
    env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    proc = subprocess.Popen(comando_dl(cfg, *args, "--json"), cwd=cfg.downloader, env=env, text=True,
                            encoding="utf-8", errors="replace", stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            creationflags=_SIN_VENTANA)
    salida, ultima = [], []

    def leer_err():
        for linea in proc.stderr:
            linea = linea.rstrip()
            if linea:
                ultima[:] = [linea]
                if emitir:
                    emitir({"paso": paso, "estado": "info", "mensaje": linea})

    hilo = threading.Thread(target=leer_err, daemon=True)
    hilo.start()
    for linea in proc.stdout:
        salida.append(linea)
    proc.wait()
    hilo.join(timeout=5)
    r = _json_final("".join(salida))
    if proc.returncode and not (r or {}).get("mensaje") and ultima:
        cabeza, _, resto = ultima[0].partition(": ")
        r = {**(r or {}), "mensaje": resto if resto and " " not in cabeza else ultima[0]}
    return proc.returncode, r


def peticiones(r: dict) -> int:
    pl = (r or {}).get("plan") or {}
    if pl.get("peticiones"):
        return int(pl["peticiones"])
    m = re.search(r"([\d,]+) peticiones", str(pl.get("costo") or ""))
    if m:
        return int(m.group(1).replace(",", ""))
    return int(pl.get("estimado") or 0) * int(pl.get("por_elemento") or 1) + int(pl.get("previas") or 0)


def avance(r: dict | None) -> dict:
    a = (r or {}).get("avance") or {}
    return {k: int(a.get(k) or 0) for k in ("descargados", "saltados", "fallidos", "vacios")}


def texto_avance(r: dict | None) -> str:
    a = avance(r)
    partes = [f"{a['descargados']} nuevos"] if a["descargados"] else []
    if a["saltados"]:
        partes.append(f"{a['saltados']} ya estaban de hoy")
    if a["fallidos"]:
        partes.append(f"{a['fallidos']} no se pudieron bajar")
    return " · ".join(partes)


@dataclass
class Paso:
    clave: str
    titulo: str
    args: list[str]
    peticiones: int = 0
    costo: str = ""
    elementos: int = 0


@dataclass
class Plan:
    pasos: list[Paso] = field(default_factory=list)
    detalle: dict = field(default_factory=dict)

    @property
    def peticiones(self) -> int:
        return sum(p.peticiones for p in self.pasos)

    def minutos(self, intervalo: float) -> int:
        return round(self.peticiones * intervalo * 1.05 / 60)

    def para_mostrar(self, intervalo: float) -> dict:
        return {"peticiones": self.peticiones, "minutos": self.minutos(intervalo), "detalle": self.detalle,
                "pasos": [{"titulo": p.titulo, "costo": p.costo, "peticiones": p.peticiones} for p in self.pasos]}


def _revisar_resultado(p: Paso, codigo: int, r: dict) -> None:
    msj = str(r.get("mensaje") or r.get("estado") or "")
    a = avance(r)
    sistema = p.args[0]
    nombre = NOMBRE_SISTEMA.get(sistema, sistema)
    if codigo == 0 and r.get("estado") not in ("error", "detenido"):
        if a["fallidos"] and not (a["descargados"] or a["saltados"] or a["vacios"]):
            raise Pasajera(f"{p.titulo}: el {nombre} no contestó. {REINTENTAR}")
        return
    bajo = msj.lower()
    if any(x in bajo for x in ("sesión", "sesion", "token", "login", "contraseña")):
        raise Detenida(f"{nombre}: {msj}", sistema=sistema)
    if any(x in bajo for x in ("sin conexión", "sin conexion", "timeout", "timed out")):
        raise Pasajera(f"{p.titulo}: el {nombre} no contestó a tiempo. {REINTENTAR}")
    if "reintentos" in bajo and ("429" in bajo or re.search(r"\b5\d\d\b", bajo)):
        raise Pasajera(f"{p.titulo}: el {nombre} está saturado. {REINTENTAR}")
    raise Detenida(f"{p.titulo}: {msj or f'el Downloader terminó con código {codigo}'}")


# ---------------------------------------------------------------- qué pedir (incremental)
def _ultima_lista_anterior(cfg: Config, sin: tuple[int, int]) -> dict | None:
    """La lista de usuarios de la foto más reciente que no sea la de este mes (para ver quién cambió)."""
    for p in sorted((cfg.salida / "meses").glob("*/foto.json.gz"), reverse=True):
        anio, mes = map(int, p.parent.name.split("-"))
        if (anio, mes) != sin:
            try:
                return foto_mod.cargar(cfg, anio, mes)["usuarios"]
            except Exception:
                continue
    return None


def usuarios_a_revisar(anterior: dict | None, lista: dict, revisados: set[str], procesos: dict, anio: int, mes: int,
                       campos: tuple[str, ...]) -> tuple[list[str], dict]:
    """IDs a los que hay que pedirles el historial: los que importan al reporte (tipo Casas/Casas-Terrenos, su línea
    de jefes y los que aparecen en ventas del mes) y que son nuevos, cambiaron desde la foto anterior o nunca se
    revisaron."""
    campos = tuple("lider" if c == "id_lider" else c for c in campos)
    importan = {u for u, d in lista.items() if d.get("tipo") in ("3", "7")}
    if anterior:
        importan |= {u for u, d in anterior.items() if d.get("tipo") in ("3", "7") and u in lista}
    for p in procesos.values():
        f = p.get("fecha_apartado")
        if f and (f.year, f.month) == (anio, mes):
            for ln in p.get("lineas") or []:
                importan |= {str(v) for v in ln.values() if v not in (None, "", 0, "0")}
    jefes = {str(lista[u].get("lider")) for u in importan if u in lista and lista[u].get("lider")}
    importan |= {j for j in jefes if j in lista}
    motivos = {"nuevos": 0, "cambiaron": 0, "nunca_revisados": 0}
    out = []
    for u in sorted(importan, key=lambda x: int(x) if x.isdigit() else 0):
        if u not in lista:
            continue
        if anterior is not None and u not in anterior:
            motivos["nuevos"] += 1
        elif anterior is not None and any(str(anterior[u].get(c)) != str(lista[u].get(c)) for c in campos):
            motivos["cambiaron"] += 1
        elif u not in revisados:
            motivos["nunca_revisados"] += 1
        else:
            continue
        out.append(u)
    return out, motivos


def lotes_sin_monto(procesos: dict, montos: dict, anio: int, mes: int, corte: dt.date | None = None) -> list[str]:
    """Lotes con venta viva (en proceso o finalizada) en el mes que todavía no tienen corrida ni orden de compra.
    Con `corte` (reconstruir un mes viejo), también las canceladas después del corte: a esa fecha seguían vivas y el
    reporte les pone monto (`base.al_corte`)."""
    def viva(p: dict) -> bool:
        if p["fuente"] != "cancelados":
            return True
        fc = p.get("fecha_cancelacion")
        return bool(corte and fc and fc > corte)
    out = set()
    for p in procesos.values():
        f = p.get("fecha_apartado")
        if f and (f.year, f.month) == (anio, mes) and viva(p):
            lote = str(p.get("nombreLote") or "").strip()
            if lote and lote not in montos:
                out.add(lote)
    return sorted(out)


# ---------------------------------------------------------------- la corrida
class Corrida:
    def __init__(self, cfg: Config, anio: int, mes: int, emitir: Emitir | None = None):
        self.cfg, self.anio, self.mes = cfg, anio, mes
        self.dia = dt.datetime.now().strftime("%Y-%m-%d")
        self.carpeta = cfg.salida / "corridas" / self.dia
        self.carpeta.mkdir(parents=True, exist_ok=True)
        self.log = self.carpeta / "log.jsonl"
        self._emitir = emitir
        self.dormir: Callable[[float], None] = time.sleep
        self.confirmar: Callable[[Plan], bool] | None = None

    def emitir(self, ev: dict) -> None:
        ev = {"t": dt.datetime.now().isoformat(timespec="seconds"), "mes": f"{self.anio}-{self.mes:02d}", **ev}
        with open(self.log, "a", encoding="utf-8") as f:
            f.write(json.dumps(ev, ensure_ascii=False, default=str) + "\n")
        if self._emitir:
            self._emitir(ev)

    # 1. revisar
    def revisar(self) -> None:
        self.emitir({"paso": "revisar", "estado": "inicio", "mensaje": "Revisando conexiones y configuración"})
        falta = faltantes(self.cfg)
        if falta:
            raise Detenida("Falta configurar: " + "; ".join(falta))
        codigo, doc = dl(self.cfg, ["doctor"])
        if not doc:
            raise Detenida(f"No pude correr el Downloader (código {codigo}). ¿Está instalado en {self.cfg.downloader}?")
        for s, info in (doc.get("sistemas") or {}).items():
            if info.get("en_curso"):
                raise Detenida(f"Hay otra descarga de {info.get('nombre', s)} en curso. Espera a que termine.")
        self.emitir({"paso": "revisar", "estado": "ok", "mensaje": "Todo listo"})

    def _bajar(self, p: Paso, i: int, de: int) -> dict:
        """Corre la descarga; lo pasajero se reintenta solo (dl retoma, no repite lo ya bajado)."""
        self.emitir({"paso": "descargar", "estado": "inicio", "fuente": p.clave, "i": i, "de": de,
                     "total": p.elementos, "mensaje": f"{p.titulo}"})
        for intento in range(len(ESPERAS_REINTENTO_MIN) + 1):
            ultimo = intento == len(ESPERAS_REINTENTO_MIN)
            codigo, r = dl(self.cfg, [*p.args, "--yes", "--interval", f"{self.cfg.intervalo:g}"], self.emitir, "descargar")
            try:
                _revisar_resultado(p, codigo, r)
                if avance(r)["fallidos"] and not ultimo:
                    raise Pasajera(f"{p.titulo}: {texto_avance(r)}")
                self.emitir({"paso": "descargar", "estado": "aviso" if avance(r)["fallidos"] else "ok", "fuente": p.clave,
                             "i": i, "de": de, "mensaje": f"{p.titulo}: {texto_avance(r) or r.get('estado', 'listo')}"})
                return r
            except Pasajera as ex:
                if ultimo:
                    raise Pasajera(f"{ex} (ya lo reintenté solo {len(ESPERAS_REINTENTO_MIN)} veces)") from ex
                minutos = ESPERAS_REINTENTO_MIN[intento]
                self.emitir({"paso": "descargar", "estado": "espera", "fuente": p.clave, "i": i, "de": de,
                             "segundos": minutos * 60,
                             "mensaje": f"{str(ex).replace(' ' + REINTENTAR, '')}. Lo reintento solo en {minutos} min; "
                                        "no tienes que hacer nada"})
                self.dormir(minutos * 60)
        raise AssertionError("inalcanzable")

    def _costo(self, p: Paso) -> Paso:
        codigo, r = dl(self.cfg, [*p.args, "--dry-run", "--interval", f"{self.cfg.intervalo:g}"])
        if not r:
            raise Detenida(f"{p.titulo}: no pude calcular el costo (código {codigo})")
        p.peticiones = peticiones(r)
        p.costo = str((r.get("plan") or {}).get("costo") or "")
        return p

    # 2. descargas base (fijas y baratas)
    def base(self) -> None:
        pasos = [Paso("usuarios", "Lista de usuarios (CRM Terrenos)", ["crm", "users"]),
                 Paso("en_proceso", "Ventas en proceso (CRM Casas)", ["casas", "in-process"]),
                 Paso("finalizados", "Ventas finalizadas (CRM Casas)", ["casas", "finished"]),
                 Paso("cancelados", "Ventas canceladas (CRM Casas)", ["casas", "cancelled"])]
        for p in pasos:
            self._costo(p)
        total = sum(p.peticiones for p in pasos)
        if total > 40:
            raise Detenida(f"Las descargas base pedirían {total} peticiones (se esperan ~10). Avísale a Ayrton.")
        self.emitir({"paso": "base", "estado": "inicio", "mensaje": f"Descargas base: {total} peticiones"})
        for i, p in enumerate(pasos, 1):
            self._bajar(p, i, len(pasos))
        self.emitir({"paso": "base", "estado": "ok", "mensaje": "Usuarios y ventas del CRM al día"})

    # 3. costo de lo que depende del mes
    def planear(self) -> Plan:
        from .casas import fuentes
        self.emitir({"paso": "costo", "estado": "inicio", "mensaje": "Calculando qué falta bajar (sin pedir nada)"})
        d = self.cfg.descargas
        lista, _ = fuentes.lista_usuarios(d)
        hist, revisados = fuentes.historial_usuarios(d)
        procs, _ = fuentes.procesos(d)
        montos = fuentes.montos(d, self.cfg.pdftotext)
        # PC nueva: lo que ya trae la foto de otro mes (historial, montos) no se vuelve a pedir
        foto_mod.completar_con_base(foto_mod.base_anterior(self.cfg, (self.anio, self.mes)), hist, revisados, montos)
        anterior = _ultima_lista_anterior(self.cfg, (self.anio, self.mes))
        ids, motivos = usuarios_a_revisar(anterior, lista, revisados, procs, self.anio, self.mes, self.cfg.campos_vigilados)
        lotes = lotes_sin_monto(procs, montos, self.anio, self.mes)
        plan = Plan(detalle={"usuarios": len(ids), "motivos": motivos, "lotes_sin_monto": len(lotes),
                             "con_foto_anterior": anterior is not None})
        if ids:
            p = Paso("historial", f"Historial de {len(ids)} usuarios (nuevos o con cambios)",
                     ["crm", "user-history", *[x for u in ids for x in ("--id", u)]], elementos=len(ids))
            plan.pasos.append(self._costo(p))
        if lotes:
            archivo = self.carpeta / f"lotes_sin_monto_{self.anio}-{self.mes:02d}.txt"
            archivo.write_text("\n".join(lotes) + "\n", encoding="utf-8")
            p = self._costo(Paso("documentos", f"Documentos de {len(lotes)} lotes sin corrida",
                                 ["casas", "documents", "--lots-file", str(archivo)], elementos=len(lotes)))
            plan.pasos.append(p)
            # Las corridas y órdenes de compra se cuentan hasta tener la lista de documentos: se estima (medido en
            # septiembre: 199 archivos para 152 lotes) y se vuelve a preguntar si sale más.
            est = round(len(lotes) * 1.35) + 1
            plan.pasos.append(Paso("archivos", "Corridas y órdenes de compra de esos lotes",
                                   ["casas", "files", *[x for doc in self.cfg.documentos_monto for x in ("--document", doc)]],
                                   peticiones=est, costo=f"~{est} peticiones (estimado)", elementos=len(lotes)))
        for p in plan.pasos:
            self.emitir({"paso": "costo", "estado": "info", "mensaje": f"{p.titulo}: {p.costo or 'nada que bajar'}"})
        self.emitir({"paso": "costo", "estado": "ok", "peticiones": plan.peticiones,
                     "minutos": plan.minutos(self.cfg.intervalo),
                     "mensaje": f"~{plan.peticiones} peticiones, ~{plan.minutos(self.cfg.intervalo)} min"})
        return plan

    # 4. descargar
    def descargar(self, plan: Plan) -> None:
        if plan.peticiones > self.cfg.tope_peticiones:
            if not plan.detalle.get("con_foto_anterior", True):
                raise Detenida(f"Esta computadora no tiene meses ya armados de base, por eso pediría ~{plan.peticiones} "
                               f"peticiones (el tope es {self.cfg.tope_peticiones}). Vuelve a correr el instalador "
                               "más reciente que te pasó Ayrton: trae los meses de base. Después, para un mes que ya "
                               "aparece armado, usa «Regenerar».")
            raise Detenida(f"La corrida pediría ~{plan.peticiones} peticiones y el tope es {self.cfg.tope_peticiones}. "
                           "Avísale a Ayrton.")
        for i, p in enumerate(plan.pasos, 1):
            if p.clave == "archivos":
                estimado = p.peticiones
                self._costo(p)       # ya con la lista de documentos de hoy: el costo real
                if p.peticiones > estimado * 1.2 + 10:
                    extra = Plan([p], {"motivo": f"salieron más archivos de lo estimado (~{estimado})"})
                    if not (self.confirmar and self.confirmar(extra)):
                        raise Detenida(f"{p.titulo}: se necesitaban más peticiones de las aprobadas y se canceló")
            if p.peticiones == 0:
                self.emitir({"paso": "descargar", "estado": "ok", "fuente": p.clave, "i": i, "de": len(plan.pasos),
                             "mensaje": f"{p.titulo}: ya estaba todo"})
                continue
            self._bajar(p, i, len(plan.pasos))

    # 5. foto, Sheet, motor, Excel
    def armar(self, tomar_foto: bool = True) -> dict:
        from . import cuenta, hojas
        from .casas import reporte
        if tomar_foto:
            self.emitir({"paso": "foto", "estado": "inicio", "mensaje": "Congelando la foto del mes"})
            f = foto_mod.tomar(self.cfg, self.anio, self.mes)
            self.emitir({"paso": "foto", "estado": "ok", "mensaje": "Foto lista", "foto": foto_mod.resumen(f)})
        libro = None
        if self.cfg.sheet_id and cuenta.hay_sesion(self.cfg.token):
            self.emitir({"paso": "sheet", "estado": "inicio", "mensaje": "Leyendo tus excepciones y montos del Sheet"})
            libro = hojas.Libro(cuenta.cliente(self.cfg.token), self.cfg.sheet_id)
            b = libro.bajar(self.cfg.datos)
            self.emitir({"paso": "sheet", "estado": "aviso" if b["avisos"] else "ok",
                         "mensaje": f"{b['excepciones']} excepciones, {b['montos_manuales']} montos capturados, "
                                    f"{b['directores']} directores", "avisos": b["avisos"]})
        else:
            self.emitir({"paso": "sheet", "estado": "aviso",
                         "mensaje": "Sin Google conectado: se usan las últimas excepciones guardadas en esta PC"})
        self.emitir({"paso": "generar", "estado": "inicio", "mensaje": "Armando el reporte"})
        r = reporte.generar(self.cfg, self.anio, self.mes)
        res = r["resumen"]
        self.emitir({"paso": "generar", "estado": "ok", "mensaje": f"Excel listo: {Path(res['excel']).name}",
                     "resumen": {k: v for k, v in res.items() if k != "lista_pendientes"}})
        url = ""
        if libro:
            self.emitir({"paso": "publicar", "estado": "inicio", "mensaje": "Publicando en Google Sheets"})
            libro.publicar_mes(res["mes"], r["tablas"], hojas.fila_meses(res, self.cfg.persona), res["lista_pendientes"])
            url = libro.url
            self.emitir({"paso": "publicar", "estado": "ok", "mensaje": "Publicado", "url": url})
        return {"resumen": res, "url": url, "excel": res["excel"]}


def correr(cfg: Config, anio: int, mes: int, emitir: Emitir | None = None,
           confirmar: Callable[[Plan], bool] | None = None, solo_regenerar: bool = False) -> dict:
    """Todo seguido. `solo_regenerar`: no baja nada; vuelve a armar el mes con su foto y lo del Sheet."""
    c = Corrida(cfg, anio, mes, emitir)
    c.confirmar = confirmar
    with mantener_despierta():
        try:
            if solo_regenerar:
                if not foto_mod.existe(cfg, anio, mes):
                    raise Detenida("Ese mes todavía no se ha generado: usa «Generar».")
                out = c.armar(tomar_foto=False)
            else:
                c.revisar()
                c.base()
                plan = c.planear()
                if plan.peticiones and not (confirmar and confirmar(plan)):
                    c.emitir({"paso": "fin", "estado": "fin", "mensaje": "Cancelado: no se descargó nada más"})
                    return {"cancelado": True}
                c.descargar(plan)
                out = c.armar()
            res = out["resumen"]
            c.emitir({"paso": "fin", "estado": "fin", "url": out["url"], "excel": out["excel"],
                      "mensaje": f"¡Listo! {res['mes']}: {res['pendientes']['lotes']} lotes con monto pendiente"})
            return out
        except Detenida as ex:
            c.emitir({"paso": "fin", "estado": "error", "mensaje": str(ex), "sistema": ex.sistema})
            raise
        except Exception as ex:
            import traceback
            c.emitir({"paso": "fin", "estado": "error", "mensaje": f"Error inesperado: {ex}",
                      "detalle": traceback.format_exc()})
            raise
