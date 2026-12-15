"""Carga la configuración en un objeto de solo lectura.

Dos archivos:
- `config.toml` (en el repo, igual para todos): reglas, Controles, catálogo.
- `config.local.toml` (NO va al repo, uno por PC): rutas, credenciales, Sheet destino, persona.
  Lo que diga el local gana. Plantilla: `config.local.example.toml`.
"""

from __future__ import annotations

import tomllib
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[2]  # carpeta motor/
LOCAL = "config.local.toml"
DIAS_MAX = {"ventana": 7, "estados_cuenta": 14, "historial_proceso": 14, "historial_contratacion": 14}


@dataclass(frozen=True)
class Config:
    asignados: tuple[str, ...]
    bitacora_bere: Path
    descargas: Path
    llave_google: Path
    cliente_oauth: Path
    token_lectura: Path
    correo_lectura: str
    salida: Path
    sheet_id: str
    bere_sheet_id: str
    no_tocar: tuple[str, ...]
    fecha_cinco_comisionistas: date
    factor_superficie: float
    tolerancia_pesos: float
    control_ids: tuple[str, ...] = ()   # Control UPGRADE 2026/2025 (solo lectura)
    control_reestructura_ids: tuple[str, ...] = ()   # «Control reestructura» 2023-24: primer proceso de los 2.º procesos
    todos: bool = False   # --todos: todos los lotes de la pestaña de Bere, no solo los asignados
    # --- de cada PC (config.local.toml) ---
    persona: str = ""                    # quién corre (aparece en el LOG)
    downloader: Path = Path()            # carpeta del Downloader (para llamar a `dl`)
    estados_cuenta: str = "gph"          # "gph" | "neodata"
    intervalo: float = 5.0               # segundos entre peticiones de `dl`
    tope_peticiones: int = 3000          # una corrida nunca pide más que esto
    preguntar_costo: bool = False        # True = el panel muestra el costo y pregunta antes de descargar
    token_escritura: Path = Path()       # OAuth de la persona con permiso de escribir en el Sheet destino
    permitir_bitacora_real: bool = False  # publicar en la bitácora REAL de Bere (apagado hasta que ella lo decida)
    modo_prueba: bool = False            # PC de prueba: lee y publica en una COPIA del libro de Bere, nunca en el real
    bere_sheet_id_real: str = ""         # el de config.toml (compartido): en modo prueba, publicar ahí está prohibido
    # --- descarga incremental de las fuentes por lote (bitacora.incremental) ---
    incremental: bool = True             # False = bajar todo de todos los lotes cada día, como antes
    dias_max: dict = field(default_factory=lambda: dict(DIAS_MAX))   # fuente -> red de seguridad en días
    dias_sin_senal: int = 2              # lotes sin "Verificar montos" (Upgrades nuevos): se refrescan más seguido
    ventana_solo_neodata: bool = True    # `dispersion-detail --neodata-only`: ventanita de todos, ~1 petición por lote
    verificar_montos: bool = False       # `restructure-payments` (~350 peticiones): solo era detector; ya no hace falta
    estados_solo_mensualidad: bool = True  # estado de cuenta (GPH/Neodata) solo de lotes con leyenda de 2ª/3ª mensualidad

    @property
    def ventana_dias_max(self) -> int:
        return int(self.dias_max.get("ventana", 7))


def _mezclar(base: dict, encima: dict) -> dict:
    out = dict(base)
    for k, v in encima.items():
        out[k] = _mezclar(out[k], v) if isinstance(v, dict) and isinstance(out.get(k), dict) else v
    return out


def leer(ruta: Path | None = None) -> tuple[dict, Path]:
    """El dict ya mezclado (compartida + local) y la carpeta contra la que se resuelven rutas relativas."""
    ruta = ruta or RAIZ / "config.toml"
    with open(ruta, "rb") as f:
        d = tomllib.load(f)
    local = ruta.parent / LOCAL
    if local.exists():
        with open(local, "rb") as f:
            d = _mezclar(d, tomllib.load(f))
    return d, ruta.parent


def cargar(ruta: Path | None = None) -> Config:
    d, base = leer(ruta)
    with open(ruta or RAIZ / "config.toml", "rb") as f:   # el libro REAL, antes de que el local lo cambie
        real = tomllib.load(f).get("bere", {}).get("sheet_id", "")

    def ruta_de(valor: str) -> Path:
        if not valor:
            return Path()
        p = Path(valor)
        return p if p.is_absolute() else (base / p).resolve()

    r, reg = d.get("rutas", {}), d["reglas"]
    pc = d.get("pc", {})
    return Config(
        asignados=tuple(x.upper() for x in d.get("personas", {}).get("asignados", [])),
        bitacora_bere=ruta_de(r.get("bitacora_bere", "")),
        descargas=ruta_de(r.get("descargas", "")),
        llave_google=ruta_de(r.get("llave_google", "")),
        cliente_oauth=ruta_de(r.get("cliente_oauth", "")),
        token_lectura=ruta_de(r.get("token_lectura", "")),
        correo_lectura=r.get("correo_lectura", ""),
        salida=ruta_de(r.get("salida", "salida")),
        sheet_id=d.get("sheet", {}).get("id", ""),
        bere_sheet_id=d.get("bere", {}).get("sheet_id", ""),
        control_ids=tuple(d.get("control", {}).get("upgrade", [])),
        control_reestructura_ids=tuple(d.get("control", {}).get("reestructura", [])),
        no_tocar=tuple(d.get("sheet", {}).get("no_tocar", [])),
        fecha_cinco_comisionistas=date.fromisoformat(reg["fecha_cinco_comisionistas"]),
        factor_superficie=float(reg["factor_superficie"]),
        tolerancia_pesos=float(reg["tolerancia_pesos"]),
        persona=str(pc.get("persona", "")),
        downloader=ruta_de(r.get("downloader", "")),
        estados_cuenta=str(pc.get("estados_cuenta", "gph")).lower(),
        intervalo=float(pc.get("intervalo", 5)),
        tope_peticiones=int(pc.get("tope_peticiones", 3000)),
        preguntar_costo=bool(pc.get("preguntar_costo", False)),
        token_escritura=ruta_de(r.get("token_escritura", "")),
        permitir_bitacora_real=bool(d.get("sheet", {}).get("permitir_bitacora_real", False)),
        modo_prueba=bool(pc.get("modo_prueba", False)),
        bere_sheet_id_real=real,
        incremental=bool(d.get("descarga", {}).get("incremental", True)),
        dias_max={**DIAS_MAX, **{k: int(v) for k, v in d.get("descarga", {}).get("dias_max", {}).items()}},
        dias_sin_senal=int(d.get("descarga", {}).get("dias_sin_senal", 2)),
        ventana_solo_neodata=bool(d.get("descarga", {}).get("ventana_solo_neodata", True)),
        estados_solo_mensualidad=bool(d.get("descarga", {}).get("estados_solo_mensualidad", True)),
        verificar_montos=bool(d.get("descarga", {}).get("verificar_montos", False)),
    )


def faltantes(cfg: Config) -> list[str]:
    """Lo que falta configurar en esta PC (lo usa el asistente de primera vez)."""
    out = []
    if not cfg.downloader or not (cfg.downloader / "downloader").is_dir():
        out.append("rutas.downloader: carpeta del Downloader")
    if not cfg.descargas or not cfg.descargas.is_dir():
        out.append("rutas.descargas: carpeta de descargas")
    if not cfg.cliente_oauth.is_file():
        out.append("rutas.cliente_oauth: cliente OAuth de Google")
    if not cfg.sheet_id and not cfg.permitir_bitacora_real:   # con el libro de Bere basta (la PC de Bere)
        out.append("sheet.id: Sheet donde se publica la hoja del día")
    return out
