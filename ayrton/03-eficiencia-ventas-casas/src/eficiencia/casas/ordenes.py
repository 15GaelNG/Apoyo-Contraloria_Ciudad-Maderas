"""Montos de la ORDEN DE COMPRA (COMPLETO) en PDF: respaldo para los lotes sin corrida.

La baja `dl casas files --document "ORDEN DE COMPRA (COMPLETO)"`. Se convierte a texto con `pdftotext` (viene con Git
para Windows) y se leen solo tres renglones de la hoja de costos:
- «Total Aditivas»                  → aditivas
- «Total Construcción + Aditivas»   → precio casa (el monto del reporte, igual que F5 de la corrida)
- «Monto total del proyecto»        → precio total (incluye el adeudo del lote)
Del resto del PDF (planos y firmas) no se lee nada.
"""
from __future__ import annotations

import re
import os
import shutil
import subprocess
from pathlib import Path

ETIQUETAS = {
    "aditivas": r"Total\s+Aditivas",
    "precio_casa": r"Total\s+Construcci.n\s*\+\s*Aditivas",
    "precio_total": r"Monto\s+total\s+del\s+proyecto",
}


def ejecutable(pdftotext: str = "") -> str | None:
    local = os.environ.get("LOCALAPPDATA", "")
    for c in (pdftotext, shutil.which("pdftotext"), r"C:\Program Files\Git\mingw64\bin\pdftotext.exe",
              local and os.path.join(local, "Programs", "Git", "mingw64", "bin", "pdftotext.exe"),
              r"D:\dev\Git\mingw64\bin\pdftotext.exe"):
        if c and Path(c).is_file():
            return str(c)
    return None


def _monto(txt: str, etiqueta: str) -> float | None:
    m = re.search(etiqueta + r"[^\n$]*\$\s*([\d,]+(?:\.\d+)?)", txt, re.I)
    return float(m.group(1).replace(",", "")) if m else None


def _texto(pdf: Path, exe: str, modo: str) -> str | None:
    try:
        return subprocess.run([exe, modo, "-l", "3", str(pdf), "-"], capture_output=True, timeout=60, check=True,
                              creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout.decode("latin-1", "replace")
    except (subprocess.SubprocessError, OSError):
        return None


def _monto_raw(txt: str, etiqueta: str) -> float | None:
    m = re.search(etiqueta + r"[ \t]+([\d,]+\.\d+)", txt, re.I)
    return float(m.group(1).replace(",", "")) if m else None


def leer(pdf: Path, exe: str) -> dict | None:
    """Aditivas y precio casa se leen con -raw (el número va pegado a su etiqueta). Con -layout el importe se corre de
    renglón en ~1 de cada 7 órdenes (11/12/2026: 51 de 360 no cuadraban con la corrida ni con costo + aditivas). El
    monto total del proyecto sale de -layout (en -raw queda lejos de su etiqueta)."""
    raw = _texto(pdf, exe, "-raw")
    if raw is None:
        return None
    out = {"aditivas": _monto_raw(raw, ETIQUETAS["aditivas"]), "precio_casa": _monto_raw(raw, ETIQUETAS["precio_casa"])}
    if not out["precio_casa"]:
        return None
    out["precio_total"] = _monto(_texto(pdf, exe, "-layout") or "", ETIQUETAS["precio_total"])
    return out


def cargar(carpeta: Path, pdftotext: str = "") -> dict[str, dict]:
    """{nombreLote: {precio_casa, aditivas, precio_total, archivo}} con la orden de compra más reciente de cada lote."""
    out = {}
    exe = ejecutable(pdftotext)
    if not exe or not carpeta.is_dir():
        return out
    for f in sorted(carpeta.rglob("*.pdf"), key=lambda p: p.stat().st_mtime):
        m = leer(f, exe)          # sin filtro por nombre («0RDEN_C…», «…2TC…»): solo la orden trae esas etiquetas
        if m:
            m["archivo"] = str(f)
            out[f.parent.name] = m
    return out
