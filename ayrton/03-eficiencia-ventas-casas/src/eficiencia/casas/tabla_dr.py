"""Tabla subdirector → director regional (la «tablita» de Silvia).

El CRM no la trae de forma confiable (ni subiendo por «líder» ni en el campo regional de las ventas: ~55 %). En los
reportes de Silvia cada subdirector tiene siempre el mismo DR, así que se mantiene a mano. Vive en el Sheet (pestaña
«Directores regionales») y la app la baja a `datos/tabla_dr.csv`: ID SUBDIRECTOR, SUBDIRECTOR, ID DIRECTOR REGIONAL,
DIRECTOR REGIONAL.
"""
from __future__ import annotations

import csv
from pathlib import Path

COLUMNAS = ["ID SUBDIRECTOR", "SUBDIRECTOR", "ID DIRECTOR REGIONAL", "DIRECTOR REGIONAL"]


def _n(v) -> str:
    return " ".join(str(v or "").upper().split())


def archivo(datos: Path) -> Path:
    return datos / "tabla_dr.csv"


def leer(datos: Path) -> list[dict]:
    p = archivo(datos)
    if not p.is_file():
        return []
    with p.open(encoding="utf-8-sig", newline="") as f:
        return [{k: (r.get(k) or "").strip() for k in COLUMNAS} for r in csv.DictReader(f)]


def guardar(datos: Path, filas: list[dict]) -> Path:
    datos.mkdir(parents=True, exist_ok=True)
    p = archivo(datos)
    with p.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=COLUMNAS, extrasaction="ignore")
        w.writeheader()
        w.writerows(filas)
    return p


def cargar(datos: Path) -> dict[str, str]:
    """{ID SUBDIRECTOR (o su nombre): ID DIRECTOR REGIONAL (o su nombre)}."""
    return {(r["ID SUBDIRECTOR"] or _n(r["SUBDIRECTOR"])): r["ID DIRECTOR REGIONAL"] or _n(r["DIRECTOR REGIONAL"])
            for r in leer(datos)}
