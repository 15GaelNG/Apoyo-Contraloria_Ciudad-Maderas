"""Adaptadores de fuentes. Agregar una fuente = un módulo nuevo + una línea en DESCARGAS."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from . import estados_cuenta, historial_contratacion, historial_proceso, mensualidades, panel, reporte, ventana
from .base import leer_varias, origenes, ultima_carpeta

# Fuentes que vienen del Downloader, en el orden en que se reportan.
DESCARGAS = {
    "panel": panel,
    "reporte": reporte,
    "historial_proceso": historial_proceso,
    "historial_contratacion": historial_contratacion,
    "mensualidades": mensualidades,
    "ventana": ventana,
    "estados_cuenta": estados_cuenta,
}

# Por lote y caras (1–4 peticiones por lote): la corrida diaria solo baja los lotes que cambiaron
# (bitacora.incremental) y aquí se juntan varios días, tomando de cada lote su descarga más reciente.
# panel, reporte y mensualidades se bajan completos cada día (1 petición, o son la señal de cambio).
INCREMENTALES = ("historial_proceso", "historial_contratacion", "ventana", "estados_cuenta")


@dataclass
class Datos:
    """Todo lo leído de las descargas: nombre de fuente -> datos, y qué carpeta se usó."""
    por_fuente: dict[str, dict] = field(default_factory=dict)
    carpetas: dict[str, str] = field(default_factory=dict)
    avisos: list[str] = field(default_factory=list)
    fechas: dict[str, dict[str, str]] = field(default_factory=dict)   # fuente -> lote -> día de su descarga
    origen: dict[str, dict[str, str]] = field(default_factory=dict)   # fuente -> lote -> sistema (neo, gph, crm…)
    cambios_universo: object = None   # universo.Cambios: lotes que entraron / salieron del panel (cli._cargar)

    @property
    def fechas_ventana(self) -> dict[str, str]:
        return self.fechas.get("ventana", {})

    def __getitem__(self, nombre: str) -> dict:
        return self.por_fuente.get(nombre, {})


def _donde(modulo) -> str:
    return " o ".join(f"{o.sistema}/{o.carpeta}" for o in origenes(modulo))


def leer_descargas(raiz: Path, preferido: dict[str, str] | None = None) -> Datos:
    """Lee todas las fuentes. `preferido`: fuente -> sistema que gana en empate de día (fuentes con varios
    orígenes, p. ej. {"estados_cuenta": "neo"})."""
    d = Datos()
    preferido = preferido or {}
    for nombre, modulo in DESCARGAS.items():
        if nombre in INCREMENTALES:
            origen: dict[str, str] = {}
            datos, fechas = leer_varias(raiz, modulo, preferido=preferido.get(nombre), origen=origen)
            if not datos:
                d.carpetas[nombre] = "NO HAY"
                d.avisos.append(f"No hay descarga terminada de {_donde(modulo)}")
                continue
            dias = Counter(fechas.values())
            ultima = max(dias)
            viejos = sum(n for f, n in dias.items() if f != ultima)
            texto = ultima + (f" (+{viejos} lotes de días anteriores)" if viejos else "")
            if len(origenes(modulo)) > 1:
                texto += " [" + ", ".join(f"{s} {n}" for s, n in Counter(origen.values()).most_common()) + "]"
            d.carpetas[nombre] = texto
            d.por_fuente[nombre], d.fechas[nombre], d.origen[nombre] = datos, fechas, origen
            continue
        o = origenes(modulo)[0]
        carpeta = ultima_carpeta(raiz, o.sistema, o.carpeta, o.terminada)
        if carpeta is None:
            d.carpetas[nombre] = "NO HAY"
            d.avisos.append(f"No hay descarga terminada de {_donde(modulo)}")
            continue
        d.carpetas[nombre] = carpeta.name
        d.por_fuente[nombre] = o.leer(carpeta)
    return d
