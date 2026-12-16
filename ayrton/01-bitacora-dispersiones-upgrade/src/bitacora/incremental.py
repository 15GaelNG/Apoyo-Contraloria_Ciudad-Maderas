"""¿De qué lotes hay que volver a bajar cada fuente hoy?

Las fuentes por lote cuestan 1–4 peticiones por lote y casi nunca cambian. Medido el 23-nov: en 3 días
cambiaron 4 de 83 ventanitas, siempre solo la parte de Neodata. El panel (1 petición para todos) NO trae el
dinero de Neodata, pero "Verificar montos" (`restructure-payments`, 1 petición por lote) sí: detectó el único
caso de dinero nuevo real (MGUH-033) sin falsas alarmas. Por eso "Verificar montos" se baja COMPLETO cada
día (es el detector) y las demás fuentes por lote solo cuando hay señal:

  fuente                   señal de cambio                                    red de seguridad
  ventana                  dinero nuevo (Verificar montos) o cambió el panel  dias_max["ventana"] (7)
  estados_cuenta           dinero nuevo (Verificar montos)                    dias_max (14)
  historial_proceso        cambió el estatus de contratación en el panel      dias_max (14)
  historial_contratacion   cambió el estatus de contratación en el panel      dias_max (14)

Además, siempre: lotes que nunca se han bajado. Y los lotes que no salen en "Verificar montos" (Upgrades
recién apartados) se refrescan cada `dias_sin_senal` días en las fuentes que dependen del dinero.

La red de seguridad (el CRM a veces reacomoda la cuenta sin que cambie el dinero: DURH-113, TABH-081, ZAZH-021)
va ESCALONADA: cada día se refresca una tajada de los más viejos (desde la mitad del plazo), para que no venza
todo el mismo día y ninguno pase del plazo. La regla `vigencia` avisa si una ventanita usada es más vieja.
"""

from __future__ import annotations

import json
import math
import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from .config import Config
from .fuentes import DESCARGAS
from .fuentes.base import carpetas_dia, fechas_por_lote

CAMPOS_PANEL = ("Comisiones_Pagadas", "Comisiones_pendientes", "comisionTotal", "Comision_total", "abonadoAnterior",
                "idStatusContratacion", "bandera_dispersion", "registro_comision", "nuevaDispersion", "dispersion2026",
                "enMaderasFlex", "validaLiquidadas", "totalNeto2", "plan_comision")
CAMPOS_MONTOS = ("MontoTotalPagado", "MenPagadas", "MontoEnganches", "NumEnganches")

# fuente -> (¿usa la señal de dinero?, campos del panel que cuentan como cambio)
SENALES: dict[str, tuple[bool, tuple[str, ...]]] = {
    "ventana": (True, CAMPOS_PANEL),
    "estados_cuenta": (True, ()),
    "historial_proceso": (False, ("idStatusContratacion",)),
    "historial_contratacion": (False, ("idStatusContratacion",)),
}
_DIA = re.compile(r"\d{4}-\d\d-\d\d")


@dataclass
class Seleccion:
    fuente: str = ""
    refrescar: list[str] = field(default_factory=list)
    motivos: dict[str, str] = field(default_factory=dict)   # lote -> por qué se baja

    @property
    def resumen(self) -> Counter:
        return Counter(re.sub(r"\d+ días", "N días", m) for m in self.motivos.values())

    def texto(self) -> str:
        return ", ".join(f"{m}: {n}" for m, n in self.resumen.most_common()) or "nada que bajar"


def fechas_fuente(raiz: Path, fuente: str) -> dict[str, str]:
    """lote -> día de su descarga más reciente de esa fuente, en cualquiera de sus orígenes (estados de cuenta:
    Neodata o GPH). Así, al cambiar de sistema no se vuelve a bajar lo que ya está al día en el otro."""
    return fechas_por_lote(raiz, DESCARGAS[fuente])


class _Dias:
    """Lee bajo demanda <raiz>/crm/<carpeta>/<día>/filas.jsonl → {día: {lote: firma de `campos`}}."""

    def __init__(self, raiz: Path, carpeta: str, clave: str, campos: tuple[str, ...]):
        self.base = raiz / "crm" / carpeta
        self.clave, self.campos = clave, campos
        self._cache: dict[str, dict[str, tuple]] = {}
        self.dias = sorted(p.name for p in self.base.iterdir()
                           if p.is_dir() and _DIA.fullmatch(p.name) and (p / "filas.jsonl").is_file()) \
            if self.base.is_dir() else []

    def de(self, dia: str) -> dict[str, tuple]:
        if dia not in self._cache:
            out: dict[str, tuple] = {}
            for linea in (self.base / dia / "filas.jsonl").read_text(encoding="utf-8").splitlines():
                if linea.strip():
                    r = json.loads(linea)
                    out.setdefault(str(r.get(self.clave) or "").upper(), tuple(str(r.get(c)) for c in self.campos))
            self._cache[dia] = out
        return self._cache[dia]

    def ultimo(self, hasta: str) -> str | None:
        previos = [d for d in self.dias if d <= hasta]
        return previos[-1] if previos else None

    def firma(self, lote: str, hasta: str) -> tuple | None:
        d = self.ultimo(hasta)
        return self.de(d).get(lote) if d else None


def _escalonar(candidatos: list[tuple[int, str]], forzados: set[str], n_total: int, plazo: int) -> set[str]:
    """De los que ya pasaron la mitad del plazo, los más viejos primero, hasta una tajada diaria
    (n_total/plazo). Los que ya cumplieron el plazo entran siempre."""
    cupo = max(0, math.ceil(n_total / max(plazo, 1)) - len(forzados))
    viejos = [l for _, l in sorted(candidatos, key=lambda t: -t[0]) if l not in forzados]
    return forzados | set(viejos[:cupo])


def _neodata(j: dict) -> tuple[set[str], str]:
    """Folios de depósito y última fecha de aplicación de getStatusNeodata (cuenta nueva y anterior)."""
    folios, fecha = set(), ""
    for c in j.get("getStatusNeodata") or []:
        for parte in (c, c.get("cuentaAnterior") or {}):
            if parte.get("foliosDeps") is not None:
                folios |= {x.strip() for x in str(parte["foliosDeps"]).split(",") if x.strip()}
            fecha = max(fecha, str(parte.get("FechaAplicacion") or ""))
    return folios, fecha


def comparar_senales(raiz: Path, lotes: list[str], hoy: str | None = None) -> dict:
    """Semana de prueba (24-nov): ¿la ventanita (folio o fecha de aplicación nuevos en getStatusNeodata) detecta
    el dinero nuevo igual que "Verificar montos"? Si coinciden, "Verificar montos" (~350 peticiones diarias)
    se puede quitar. Compara la ventanita de HOY contra la anterior de cada lote."""
    hoy = hoy or date.today().isoformat()
    carpetas = carpetas_dia(raiz, "crm", "dispersion_detalle", "ventana_saldos.xlsx")
    montos = _Dias(raiz, "reestructura_mensualidades", "LOTE", CAMPOS_MONTOS)

    def respuesta(carpeta: Path, lote: str) -> dict | None:
        for f in (carpeta / "respuestas").glob(f"{lote}_*.json"):
            try:
                return json.loads(f.read_text(encoding="utf-8"))
            except ValueError:
                return None
        return None

    hoy_c = next((c for c in carpetas if c.name == hoy), None)
    out = {"dia": hoy, "ambas": [], "solo_neodata": [], "solo_montos": [], "ninguna": 0, "sin_comparar": 0}
    if hoy_c is None:
        return out
    for lote in lotes:
        j = respuesta(hoy_c, lote)
        antes, dia_antes = None, None
        for c in carpetas:
            if c.name >= hoy:
                continue
            antes = respuesta(c, lote)
            if antes is not None:
                dia_antes = str((antes.get("_origen") or {}).get("getStatusNeodata") or c.name)
                break
        m_hoy, m_antes = montos.firma(lote, hoy), (montos.firma(lote, dia_antes) if dia_antes else None)
        if j is None or antes is None or m_hoy is None or m_antes is None:
            out["sin_comparar"] += 1
            continue
        (f1, d1), (f0, d0) = _neodata(j), _neodata(antes)
        neo = bool(f1 - f0) or d1 != d0
        mon = m_hoy != m_antes
        if neo and mon:
            out["ambas"].append(lote)
        elif neo:
            out["solo_neodata"].append(lote)
        elif mon:
            out["solo_montos"].append(lote)
        else:
            out["ninguna"] += 1
    return out


# Fuentes que el Downloader solo puede bajar para lotes del Reporte de ventas de reestructura.
SOLO_DEL_REPORTE = {"historial_proceso", "historial_contratacion", "mensualidades"}


def lotes_del_reporte(raiz: Path) -> set[str] | None:
    """Lotes del Reporte de ventas más reciente (None si no hay reporte)."""
    base = raiz / "crm" / "reestructura"
    dias = sorted(p for p in base.iterdir() if p.is_dir() and _DIA.fullmatch(p.name) and (p / "filas.jsonl").is_file()) \
        if base.is_dir() else []
    if not dias:
        return None
    return {str(json.loads(l).get("nombreLote") or "").upper()
            for l in (dias[-1] / "filas.jsonl").read_text(encoding="utf-8").splitlines() if l.strip()}


def intentos_recientes(salida: Path, fuente: str, hoy: str, dias: int) -> set[str]:
    """Lotes que ya se pidieron en corridas de los últimos `dias` días (para no reintentar a diario
    los que el Downloader no puede bajar: sin botón, sin contrato en el GPH…)."""
    out: set[str] = set()
    base = salida / "corridas"
    if not base.is_dir():
        return out
    for carpeta in base.iterdir():
        if _DIA.fullmatch(carpeta.name) and carpeta.name < hoy and \
                (date.fromisoformat(hoy) - date.fromisoformat(carpeta.name)).days <= dias:
            f = carpeta / f"lotes_{fuente}.txt"
            if f.is_file():
                out |= set(f.read_text(encoding="utf-8").split())
    return out


def elegir(fuente: str, lotes: list[str], raiz: Path, cfg: Config, hoy: str | None = None) -> Seleccion:
    """Los lotes a los que hay que bajarles `fuente` hoy, cada uno con su motivo."""
    hoy = hoy or date.today().isoformat()
    sel = Seleccion(fuente)
    if fuente in SOLO_DEL_REPORTE:
        del_reporte = lotes_del_reporte(raiz)
        if del_reporte is not None:
            lotes = [l for l in lotes if l in del_reporte]
    if not cfg.incremental:
        sel.refrescar, sel.motivos = list(lotes), {l: "todos (incremental apagado)" for l in lotes}
        return sel
    ya_intentados = intentos_recientes(cfg.salida, fuente, hoy, cfg.dias_sin_senal)
    usa_dinero, campos_panel = SENALES[fuente]
    plazo = int(cfg.dias_max.get(fuente, 7))
    ultimas = fechas_fuente(raiz, fuente)
    montos = _Dias(raiz, "reestructura_mensualidades", "LOTE", CAMPOS_MONTOS)
    panel = _Dias(raiz, "dispersion", "nombreLote", campos_panel) if campos_panel else None

    motivos: dict[str, str] = {}
    rot_cand, rot_forz, sin_cand, sin_forz = [], set(), [], set()
    for lote in lotes:
        f = ultimas.get(lote)
        if f is None:
            if lote not in ya_intentados:           # se pidió hace poco y no salió: no reintentar a diario
                motivos[lote] = "nunca se ha bajado"
            continue
        if f >= hoy:
            continue                                       # ya se bajó hoy
        edad = (date.fromisoformat(hoy) - date.fromisoformat(f)).days
        m_hoy = montos.firma(lote, hoy) if usa_dinero else None
        if usa_dinero and m_hoy is None:                   # sin señal de dinero (Upgrade recién apartado)
            if edad >= max(1, cfg.dias_sin_senal // 2):
                sin_cand.append((edad, lote))
                if edad >= cfg.dias_sin_senal:
                    sin_forz.add(lote)
        elif usa_dinero and montos.firma(lote, f) != m_hoy:
            motivos[lote] = "dinero nuevo (Verificar montos)"
            continue
        if panel is not None:
            p_hoy = panel.firma(lote, hoy)
            if p_hoy is not None and panel.firma(lote, f) != p_hoy:
                motivos[lote] = "cambió en el panel"
                continue
        if edad >= max(1, plazo // 2):
            rot_cand.append((edad, lote))
            if edad >= plazo:
                rot_forz.add(lote)

    n_sin = sum(1 for l in lotes if usa_dinero and montos.firma(l, hoy) is None)
    for lote in _escalonar(sin_cand, sin_forz, n_sin, cfg.dias_sin_senal):
        motivos.setdefault(lote, "sin Verificar montos (refresco cada %d días)" % cfg.dias_sin_senal)
    for lote in _escalonar(rot_cand, rot_forz, len(lotes), plazo):
        motivos.setdefault(lote, f"red de seguridad ({plazo} días)")
    sel.refrescar = [l for l in lotes if l in motivos]
    sel.motivos = {l: motivos[l] for l in sel.refrescar}
    return sel
