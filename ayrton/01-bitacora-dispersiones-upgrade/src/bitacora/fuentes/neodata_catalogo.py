"""Catálogo de contratos de Neodata: qué contratos tiene cada lote y si están cancelados (0 peticiones).

Lo baja el Downloader al ubicar estados de cuenta (`dl neo statements`, catálogo completo, ~268 mil contratos) y lo
guarda en su caché (`.cache/neo_clientes_todos_v2.json`, solo columnas del cruce: nada de nombres ni teléfonos). Aquí
solo se LEE ese archivo; si no está o cambió de forma, no pasa nada (el motor sigue como antes).

Para qué (Bere, LAMH-098, 20-nov): cuando el CRM muestra Neodata en $0 con comisiones ya pagadas, es porque el lote en
Neodata se llama distinto (CMNQRO-LAMH-098-C1 / -C2, re-contrataciones) o porque sus contratos están cancelados
(«Administración indica cancelación por demanda»). El catálogo lo dice sin abrir Neodata.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

ARCHIVO = Path(".cache") / "neo_clientes_todos_v2.json"
_SUFIJO = re.compile(r"-C\d+$")


def leer(downloader: Path, lotes: set[str]) -> dict[str, list[dict]]:
    """{lote: [{"contrato", "cancelado", "estatus", "fecha"}, …]} solo de `lotes` (nombre del lote, sin sufijo -Cn)."""
    f = Path(downloader) / ARCHIVO
    if not f.is_file():
        return {}
    d = json.loads(f.read_text(encoding="utf-8"))
    c = d["columnas"]
    i_c, i_can, i_st, i_f = (c.index(x) for x in ("Contrato", "Cancelado", "estatus", "Fechacontrato"))
    out: dict[str, list[dict]] = {}
    for fila in d["filas"]:
        k = str(fila[i_c] or "").strip().upper()
        base = _SUFIJO.sub("", k)
        if base in lotes:
            out.setdefault(base, []).append({"contrato": k, "cancelado": str(fila[i_can]).strip().upper() in ("SÍ", "SI"),
                                             "estatus": str(fila[i_st] or "").strip(), "fecha": str(fila[i_f] or "")[:10]})
    for v in out.values():
        v.sort(key=lambda x: x["contrato"])
    return out


def explicar_neodata_en_cero(lote: str, contratos: list[dict]) -> str:
    """Por qué el CRM ve Neodata en $0, según el catálogo. "" si el catálogo no aclara nada."""
    if not contratos:
        return ""
    con_nombre = [x for x in contratos if x["contrato"] == lote and not x["cancelado"]]
    otros_vigentes = [x for x in contratos if x["contrato"] != lote and not x["cancelado"]]
    if all(x["cancelado"] for x in contratos):
        lista = ", ".join(f"{x['contrato']} ({x['fecha']})" for x in contratos)
        estatus = ", ".join(sorted({x["estatus"] for x in contratos if x["estatus"]})) or "sin estatus"
        return (f"en Neodata el lote solo tiene contratos CANCELADOS: {lista}; estatus {estatus}. Posible cancelación "
                f"del lote: confirmar con Administración antes de dispersar")
    if otros_vigentes and not con_nombre:
        lista = ", ".join(x["contrato"] for x in otros_vigentes)
        return (f"en Neodata el contrato vigente se llama {lista} (no {lote}): el CRM lo busca con el nombre normal y "
                f"no lo encuentra; revisar el estado de cuenta de {lista}")
    return ""


def resumen_corto(lote: str, contratos: list[dict]) -> str:
    """Para ALERTA SISTEMAS."""
    if contratos and all(x["cancelado"] for x in contratos):
        return "NEODATA EN $0: CONTRATOS CANCELADOS (" + ", ".join(x["contrato"].replace(lote, "") or "MISMO NOMBRE"
                                                                   for x in contratos) + ")"
    vig = [x["contrato"] for x in contratos if x["contrato"] != lote and not x["cancelado"]]
    if vig and not any(x["contrato"] == lote and not x["cancelado"] for x in contratos):
        return f"NEODATA EN $0: EL CONTRATO VIGENTE ES {', '.join(vig)}"
    return "NEODATA EN $0 (¿OTRA NOMENCLATURA?)"
