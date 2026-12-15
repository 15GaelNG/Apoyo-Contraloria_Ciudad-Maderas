"""Excepciones de Silvia (con razón) y montos capturados a mano.

Todo lo que antes eran ajustes a mano en su Excel queda escrito aquí, con su razón, y el motor lo aplica al armar
el mes. Viven en el Sheet «Eficiencia Casas» (pestañas Excepciones y Pendientes); la app las baja a
`datos/excepciones.json` antes de armar, así el motor no depende de Google.

Tipos:
- «Excluir del reporte»   (usuario) no aparece como «sin ventas» (simbólicos, proveedores, usuarios de prueba de TI,
                           esquemas especiales: lo que era «ASESORES QUE NO APLICAN.xlsx»). Si vendió, su venta sí va.
- «No aplica»             (usuario) va en el reporte, pero NO APLICA; la razón queda en COMENTARIOS CONTRALORIA.
- «Sí aplica»             (usuario) se evalúa aunque la regla diga lo contrario (p. ej. un cambio de puesto que no cuenta).
- «Agregar lote al mes»   (lote) la venta cuenta en ese mes aunque su fecha de apartado sea de otro.
- «Quitar lote del mes»   (lote) la venta no cuenta en ese mes.

Sin razón, la excepción NO se aplica (sale en avisos). Mes vacío = aplica a todos los meses.
"""
from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from pathlib import Path

TIPOS = ("Excluir del reporte", "No aplica", "Sí aplica", "Agregar lote al mes", "Quitar lote del mes")
DE_LOTE = ("Agregar lote al mes", "Quitar lote del mes")


@dataclass
class Excepcion:
    tipo: str
    id: str                 # id de usuario del CRM, o nombre del lote
    razon: str
    mes: str = ""           # "AAAA-MM"; vacío = siempre
    quien: str = ""
    fecha: str = ""


@dataclass
class Reglas:
    """Las excepciones que tocan a un mes, listas para el motor."""
    excluir: set[str] = field(default_factory=set)
    no_aplica: dict[str, str] = field(default_factory=dict)      # usuario → razón
    si_aplica: dict[str, str] = field(default_factory=dict)      # usuario → razón
    agregar: dict[str, str] = field(default_factory=dict)        # lote → razón
    quitar: dict[str, str] = field(default_factory=dict)         # lote → razón
    montos: dict[str, dict] = field(default_factory=dict)        # lote → {precio_casa, precio_total, fuente}
    avisos: list[str] = field(default_factory=list)


def _limpio(v) -> str:
    s = "" if v is None else str(v).strip()
    return s[:-2] if s.endswith(".0") and s[:-2].isdigit() else s


def validar(filas: list[dict]) -> tuple[list[Excepcion], list[str]]:
    """De renglones crudos (Sheet o JSON) a excepciones válidas + avisos para la persona."""
    ok, avisos = [], []
    for n, f in enumerate(filas, 1):
        tipo, id_, razon = _limpio(f.get("tipo")), _limpio(f.get("id")), _limpio(f.get("razon"))
        if not (tipo or id_ or razon):
            continue
        donde = f"Excepción {n} ({tipo or 'sin tipo'} · {id_ or 'sin ID'})"
        if tipo not in TIPOS:
            avisos.append(f"{donde}: el tipo no es uno de la lista; no se aplicó.")
            continue
        if not id_:
            avisos.append(f"{donde}: falta el ID; no se aplicó.")
            continue
        if not razon:
            avisos.append(f"{donde}: falta la razón; no se aplicó.")
            continue
        mes = _limpio(f.get("mes"))
        if mes and not (len(mes) == 7 and mes[4] == "-" and mes[:4].isdigit() and mes[5:].isdigit()):
            avisos.append(f"{donde}: el mes debe ser AAAA-MM; no se aplicó.")
            continue
        ok.append(Excepcion(tipo, id_, razon, mes, _limpio(f.get("quien")), _limpio(f.get("fecha"))))
    return ok, avisos


def _monto(v) -> float | None:
    if v in (None, ""):
        return None
    try:
        return float(str(v).replace("$", "").replace(",", "").strip())
    except ValueError:
        return None


def montos_manuales(filas: list[dict]) -> tuple[dict[str, dict], list[str]]:
    """Pendientes donde Silvia capturó monto: {lote: {precio_casa, precio_total, aditivas, fuente}}."""
    out, avisos = {}, []
    for f in filas:
        lote = _limpio(f.get("lote"))
        casa, total = _monto(f.get("precio_casa")), _monto(f.get("precio_total"))
        if not lote or (casa is None and total is None):
            continue
        fuente = _limpio(f.get("fuente"))
        if not fuente:
            avisos.append(f"Pendiente {lote}: tiene monto pero no dice de dónde salió; no se usó.")
            continue
        out[lote] = {"precio_casa": casa, "precio_total": total, "aditivas": None, "fuente": f"manual: {fuente}"}
    return out, avisos


def para_mes(excepciones: list[Excepcion], anio: int, mes: int, montos: dict | None = None,
             avisos: list[str] | None = None) -> Reglas:
    clave = f"{anio}-{mes:02d}"
    r = Reglas(montos=dict(montos or {}), avisos=list(avisos or []))
    for e in excepciones:
        if e.mes and e.mes != clave:
            continue
        destino = {"Excluir del reporte": None, "No aplica": r.no_aplica, "Sí aplica": r.si_aplica,
                   "Agregar lote al mes": r.agregar, "Quitar lote del mes": r.quitar}[e.tipo]
        if destino is None:
            r.excluir.add(e.id)
        else:
            destino[e.id] = e.razon
    for uid in set(r.no_aplica) & set(r.si_aplica):
        r.avisos.append(f"Usuario {uid}: tiene «No aplica» y «Sí aplica» a la vez; se dejó «No aplica».")
        r.si_aplica.pop(uid)
    return r


# ---------- archivo local (copia del Sheet) ----------
def archivo(datos: Path) -> Path:
    return datos / "excepciones.json"


def guardar(datos: Path, excepciones: list[Excepcion], pendientes: list[dict] | None = None) -> Path:
    datos.mkdir(parents=True, exist_ok=True)
    p = archivo(datos)
    p.write_text(json.dumps({"excepciones": [asdict(e) for e in excepciones], "pendientes": pendientes or []},
                            ensure_ascii=False, indent=1), encoding="utf-8")
    return p


def cargar(datos: Path) -> tuple[list[Excepcion], dict[str, dict], list[str]]:
    """(excepciones válidas, montos manuales, avisos) del archivo local."""
    p = archivo(datos)
    if not p.is_file():
        return [], {}, []
    d = json.loads(p.read_text(encoding="utf-8"))
    exc, av1 = validar(d.get("excepciones", []))
    mon, av2 = montos_manuales(d.get("pendientes", []))
    return exc, mon, av1 + av2


def semilla_no_aplican(xlsx: Path, quien: str = "") -> list[Excepcion]:
    """«ASESORES QUE NO APLICAN.xlsx» (servidor: 9. REPORTE DE EFICIENCIA VENTAS/2026/) → «Excluir del reporte».
    Columnas: NOMBRE | ID ASESOR | FECHA DE ALTA EN CRM | COMENTARIOS CONTRALORIA (la razón)."""
    import openpyxl
    ws = openpyxl.load_workbook(xlsx, read_only=True).active
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r and len(r) > 1 and isinstance(r[1], (int, float)):
            razon = str(r[3] or "").strip() if len(r) > 3 else ""
            out.append(Excepcion("Excluir del reporte", str(int(r[1])), razon or "ASESORES QUE NO APLICAN", "", quien,
                                 ""))
    return out
