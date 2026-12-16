"""Configuración en un objeto de solo lectura.

- `config.toml` (en el repo, igual para todos): reglas y topes.
- `config.local.toml` (NO va al repo, uno por PC): rutas, credenciales, Sheet y persona. Lo del local gana.
Las rutas relativas son relativas a la carpeta del proyecto.
"""
from __future__ import annotations

import tomllib
from dataclasses import dataclass, field
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[2]


@dataclass(frozen=True)
class Config:
    raiz: Path = RAIZ
    persona: str = ""
    downloader: Path = Path()
    descargas: Path = Path()
    reportes: Path = RAIZ / "salida" / "reportes"
    salida: Path = RAIZ / "salida"
    datos: Path = RAIZ / "datos"
    cliente_oauth: Path = Path()
    token: Path = Path()
    pdftotext: str = ""
    sheet_id: str = ""
    intervalo: float = 6.0
    tope_peticiones: int = 1500
    campos_vigilados: tuple[str, ...] = ()
    documentos_monto: tuple[str, ...] = ("CORRIDA CASAS", "ORDEN DE COMPRA (COMPLETO)")
    extra: dict = field(default_factory=dict)

    def mes_dir(self, anio: int, mes: int) -> Path:
        return self.salida / "meses" / f"{anio}-{mes:02d}"


def _mezclar(base: dict, encima: dict) -> dict:
    out = dict(base)
    for k, v in encima.items():
        out[k] = _mezclar(out[k], v) if isinstance(v, dict) and isinstance(out.get(k), dict) else v
    return out


def leer(raiz: Path = RAIZ) -> dict:
    datos: dict = {}
    for nombre in ("config.toml", "config.local.toml"):
        p = raiz / nombre
        if p.is_file():
            datos = _mezclar(datos, tomllib.loads(p.read_text(encoding="utf-8")))
    return datos


def cargar(raiz: Path = RAIZ) -> Config:
    d = leer(raiz)
    rutas, pc, desc, casas = d.get("rutas", {}), d.get("pc", {}), d.get("descarga", {}), d.get("casas", {})

    def ruta(clave: str, defecto: Path = Path()) -> Path:
        v = str(rutas.get(clave) or "").strip()
        if not v:
            return defecto
        p = Path(v)
        return p if p.is_absolute() else raiz / p

    return Config(
        raiz=raiz,
        persona=str(pc.get("persona", "")),
        downloader=ruta("downloader"),
        descargas=ruta("descargas"),
        reportes=ruta("reportes", raiz / "salida" / "reportes"),
        salida=ruta("salida", raiz / "salida"),
        datos=ruta("datos", raiz / "datos"),
        cliente_oauth=ruta("cliente_oauth"),
        token=ruta("token"),
        pdftotext=str(rutas.get("pdftotext", "") or ""),
        sheet_id=str(d.get("sheet", {}).get("id", "") or ""),
        intervalo=float(desc.get("intervalo", 6)),
        tope_peticiones=int(desc.get("tope_peticiones", 1500)),
        campos_vigilados=tuple(casas.get("campos_vigilados", ())),
        documentos_monto=tuple(casas.get("documentos_monto", ("CORRIDA CASAS", "ORDEN DE COMPRA (COMPLETO)"))),
        extra=d,
    )


def faltantes(cfg: Config) -> list[str]:
    """Lo que falta configurar para poder correr (texto para la persona)."""
    out = []
    if not cfg.descargas or not Path(cfg.descargas).is_dir():
        out.append("la carpeta de descargas del Downloader")
    if not cfg.downloader or not Path(cfg.downloader).is_dir():
        out.append("la carpeta del Downloader")
    return out
