"""Precio casa y aditivas de la corrida de cada lote.

La corrida SYSTEM (`CASAS_…_SYSTEM.xlsx`) la baja `dl casas files --document "CORRIDA CASAS"`. openpyxl no la abre
(la hoja de estilos viene mal formada), así que se lee el XML directo:
- F5 = precio casa (construcción + aditivas) → el monto del reporte
- G5 = aditivas
- F11 = precio total

Plantilla vieja (corridas manuales de principios de 2026): H3 = «Precio Contruccion» → H4 = precio casa (sup × $/m² +
aditivas, igual a la orden de compra), G4 = aditivas; G9 = «Total consolidado» → H9 = casa + lote.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path


def celdas(xlsx: Path, refs=("F5", "G5", "F11")) -> dict:
    z = zipfile.ZipFile(xlsx)
    hojas = sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml", n))
    xml = z.read(hojas[0]).decode("utf-8", "replace")
    compartidas = []
    if "xl/sharedStrings.xml" in z.namelist():
        ss = z.read("xl/sharedStrings.xml").decode("utf-8", "replace")
        compartidas = [re.sub(r"<[^>]+>", "", m) for m in re.findall(r"<si>(.*?)</si>", ss, re.S)]
    out = {}
    for r in refs:
        m = re.search(r'<c r="%s"([^>]*)>(?:<f[^>]*>.*?</f>|<f[^>]*/>)?<v>([^<]*)</v>' % r, xml, re.S)
        if not m:
            out[r] = None
        elif 't="s"' in m.group(1):
            out[r] = compartidas[int(m.group(2))]
        else:
            out[r] = float(m.group(2))
    return out


def cargar(carpeta: Path) -> dict[str, dict]:
    """{nombreLote: {precio_casa, aditivas, precio_total, archivo, fuente}} con la corrida más reciente de cada lote."""
    out = {}
    if not carpeta.is_dir():
        return out
    # La del sistema (…_SYSTEM.xlsx) gana sobre las hechas a mano; las dos usan la misma plantilla (F4 = «Precio casa»).
    archivos = [f for f in carpeta.rglob("*.xlsx") if f.name.lower() != "archivos.xlsx"]
    archivos.sort(key=lambda p: ("SYSTEM" in p.name.upper(), p.stat().st_mtime))
    for f in archivos:
        lote = f.parent.name
        try:
            c = celdas(f, ("F4", "F5", "G5", "F11", "H3", "H4", "G4", "G9", "H9"))
        except (zipfile.BadZipFile, KeyError, ValueError, IndexError):
            continue
        num = lambda k: c[k] if isinstance(c[k], float) else None
        if str(c["F4"]).strip().lower() == "precio casa" and num("F5"):
            m = {"precio_casa": c["F5"], "aditivas": num("G5"), "precio_total": num("F11")}
        elif str(c["H3"]).strip().lower().startswith("precio con") and num("H4"):
            total = num("H9") if str(c["G9"]).strip().lower() == "total consolidado" else None
            m = {"precio_casa": c["H4"], "aditivas": num("G4"), "precio_total": total}
        else:
            continue
        out[lote] = {**m, "archivo": str(f),
                     "fuente": "corrida del sistema" if "SYSTEM" in f.name.upper() else "corrida manual"}
    return out
