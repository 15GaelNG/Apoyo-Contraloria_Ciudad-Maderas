"""Origen GPH de los estados de cuenta (`dl gph statements`): html -> `PagoEC` por lote.

Es uno de los ORIGENES de `fuentes.estados_cuenta` (el otro es Neodata). Lee
<descargas>/gph/estados_cuenta/<día>/html/<LOTE>_<contrato>.html.
"""

from __future__ import annotations

import html as html_mod
import re
from pathlib import Path

from .base import Origen, num
from .estados_cuenta_comun import PagoEC, pago, plan_de

SISTEMA, CARPETA, TERMINADA = "gph", "estados_cuenta", "estados_cuenta.xlsx"

def lotes_en(carpeta: Path) -> set[str]:
    """Lotes con estado de cuenta ese día (por los nombres de html/<LOTE>_<contrato>.html)."""
    return {f.name.split("_")[0] for f in (carpeta / "html").glob("*.html")}


_TITULO_NO_PLAN = re.compile(r"^(Cargo|Abono|Saldo|Concepto|DETALLE|ESTADO)", re.I)


def pagos_de_html(texto: str) -> list[PagoEC]:
    """Extrae los pagos de un estado de cuenta. Cada tabla de pagos va precedida del nombre del plan."""
    t = re.sub(r"<(script|style)\b.*?</\1>", "", texto, flags=re.I | re.S)
    t = re.sub(r"\s+", " ", t)
    t = re.sub(r"</tr>", "\n", t, flags=re.I)
    t = re.sub(r"</t[dh]>", "\t", t, flags=re.I)
    t = re.sub(r"<(h\d|caption)[^>]*>", "\n## ", t, flags=re.I)
    t = html_mod.unescape(re.sub(r"<[^>]+>", "", t))
    # El plan de cada pago es el de su RENGLÓN DE CONCEPTO ("PLAN DE CREDITO REFINANCIAMIENTO UPG 1 - 3"), no el
    # título de la sección: en Cancún los pagos UPG van dentro de la sección "PLAN DE CREDITO 1- 1" (SACH-070, 23-nov).
    plan, concepto, pagos = "", "", []
    for linea in t.split("\n"):
        c = [x.strip() for x in linea.split("\t") if x.strip()]
        if not c:
            continue
        if c[0].startswith("## "):
            titulo = c[0][3:].strip()
            if not _TITULO_NO_PLAN.match(titulo):
                plan, concepto = titulo, ""
            continue
        if re.fullmatch(r"\d{4}-\d\d-\d\d", c[0]) and len(c) >= 8 and c[1].isdigit():
            pagos.append(pago(c[0], c[1], concepto or plan, num(c[3]), num(c[7])))
        elif re.match(r"(PLAN DE CREDITO|ENGANCHE)", c[0], re.I) and len(c) >= 2:
            concepto = plan_de(c[0])
    return pagos


def leer(carpeta: Path) -> dict[str, list[PagoEC]]:
    out: dict[str, list[PagoEC]] = {}
    for f in sorted((carpeta / "html").glob("*.html")):
        lote = f.name.split("_")[0]
        out.setdefault(lote, []).extend(pagos_de_html(f.read_text(encoding="utf-8", errors="replace")))
    return out


ORIGEN = Origen(SISTEMA, CARPETA, TERMINADA, leer, lotes_en)
