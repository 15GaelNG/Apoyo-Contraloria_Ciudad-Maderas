"""Catálogo de etiquetas → ESTADO (esquema de dos columnas, aprobado por Bere el 26-nov-2026).

Bere elige la ETIQUETA en COMENTARIO (AB); la columna ESTADO sale sola con una fórmula que busca la etiqueta en la
pestaña CATÁLOGO ETIQUETAS de su libro. Seis estados, cada uno contesta una pregunta («¿lo disperso hoy?», «¿qué falta?»).
"""

from __future__ import annotations

from ..modelo import Etiqueta

NOMBRE = "CATÁLOGO ETIQUETAS"
TITULO = "ESTADO"

# (etiqueta, estado, qué significa, quién mueve el lote)
CATALOGO = [
    ("OK", "DISPERSADO", "Ya se dispersó en esta revisión", "—"),
    ("YA DISPERSADO", "DISPERSADO", "Ya no aparece en el panel de dispersión: se dispersó antes", "—"),
    ("REVISADO SIN DISPERSAR", "DISPERSAR", "Revisado y LISTO para dispersar (lo que diga la nota)", "Bere"),
    ("PENDIENTE", "EN ESPERA", "Falta pagar la 1ª comisión (venta original)", "El tiempo"),
    ("SIN SALDO UPGRADE", "EN ESPERA", "No hay dinero nuevo del Upgrade para dispersar", "El tiempo"),
    ("2DA MENSUALIDAD", "EN ESPERA", "El asesor cobra hasta que el cliente pague la 2ª mensualidad", "El tiempo"),
    ("3RA MENSUALIDAD", "EN ESPERA", "El asesor cobra hasta que el cliente pague la 3ª mensualidad", "El tiempo"),
    ("MODIFICACION CONTRALORIA", "EN CORRECCIÓN", "Comisionistas o esquema mal en el panel: lo corrige la coordinadora", "Coordinadora"),
    ("TICKET", "EN CORRECCIÓN", "Incidencia con sistemas (CRM / panel): se sube ticket a TI", "TI"),
    ("INCIDENCIA ADMINISTRACION", "EN CORRECCIÓN", "Incidencia con Administración (Neodata, traspasos)", "Administración"),
    ("CONFIRMAR CON VENTAS", "EN CORRECCIÓN", "Confirmación de comisionistas con el área de Ventas", "Ventas"),
    ("NO DISPERSAR", "NO SE DISPERSA", "Detener hasta nuevo aviso o hasta cumplir una condición (escribirla en la nota)", "Indicación"),
    ("CASAS", "NO SE DISPERSA", "Lote que corresponde a Casas", "Área de Casas"),
    ("LOTE SIN BENEFICIOS", "NO SE DISPERSA", "Comisión sin beneficios: esperar el esquema de Ventas", "Ventas"),
    ("VENTA ESPECIAL", "NO SE DISPERSA", "Venta especial: por indicación", "Indicación"),
    ("BONO DE TIERRA", "NO SE DISPERSA", "Bono de tierra: por indicación", "Indicación"),
    ("REVISAR", "REVISAR", "Nadie ha decidido todavía (el motor no estuvo seguro): reemplaza la celda en blanco", "Bere"),
]
ESTADOS = {   # estado -> (fondo, texto, qué pregunta contesta)
    "DISPERSAR": ("#BFEBD3", "#14532D", "Listo: ¿lo dispersé hoy?"),
    "DISPERSADO": ("#E6F2EA", "#3F6B4F", "Ya se pagó"),
    "EN ESPERA": ("#FBE7B5", "#7A4B00", "Falta algo que llega solo (dinero, mensualidad)"),
    "EN CORRECCIÓN": ("#D3DEFB", "#1E3A8A", "Falta que otra área corrija algo"),
    "NO SE DISPERSA": ("#E7E5E4", "#44403C", "No entra en la dispersión normal"),
    "REVISAR": ("#FAD4C3", "#9A3412", "Nadie ha decidido todavía"),
}
# Chips de pestañas anteriores al catálogo que cambiaron de nombre.
ALIAS = {"VENTAS": "CONFIRMAR CON VENTAS"}
ESTADO_DE = {e: s for e, s, *_ in CATALOGO}
ETIQUETAS = [e for e, *_ in CATALOGO]
assert set(ETIQUETAS) == {str(x) for x in Etiqueta}, "el catálogo debe cubrir todas las etiquetas del motor"


def canonica(texto: str) -> str:
    """Etiqueta como la conoce el catálogo (alias de nombres viejos aplicados). Recibe texto ya normalizado."""
    return ALIAS.get(texto, texto)


def tabla() -> list[list]:
    filas = [["ETIQUETA (la que elige Bere en COMENTARIO)", "ESTADO (sale solo)", "QUÉ SIGNIFICA", "QUIÉN MUEVE EL LOTE"]]
    filas += [list(x) for x in CATALOGO]
    filas += [[""], ["ESTADO", "PREGUNTA QUE CONTESTA"]] + [[e, p] for e, (_, _, p) in ESTADOS.items()]
    return filas


def formula_estado(fila: int, col_ab: str) -> str:
    c = f"{col_ab}{fila}"
    return (f'=IF({c}="","REVISAR",IFERROR(VLOOKUP({c},\'{NOMBRE}\'!$A$2:$B${len(CATALOGO) + 1},2,FALSE),"REVISAR"))')


# ---------------------------------------------------------------- formatos (peticiones de la API de Sheets)
def rgb(h: str) -> dict:
    h = h.lstrip("#")
    return {"red": int(h[0:2], 16) / 255, "green": int(h[2:4], 16) / 255, "blue": int(h[4:6], 16) / 255}


def _fmt(estado: str, negrita: bool = True) -> dict:
    fondo, texto, _ = ESTADOS[estado]
    return {"backgroundColor": rgb(fondo), "textFormat": {"bold": negrita, "foregroundColor": rgb(texto)}}


def _rango(sid, r0, r1, c0, c1=None) -> dict:
    return {"sheetId": sid, "startRowIndex": r0, "endRowIndex": r1, "startColumnIndex": c0,
            "endColumnIndex": c0 + 1 if c1 is None else c1}


def colores_estado(sid: int, i_estado: int, fila0: int, n_lotes: int) -> list[dict]:
    """Color por estado en la columna ESTADO (base 0), más una nota con la firma en el encabezado."""
    r = _rango(sid, fila0, fila0 + max(n_lotes, 1) + 200, i_estado)
    req = [{"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [r], "booleanRule": {
        "condition": {"type": "TEXT_EQ", "values": [{"userEnteredValue": e}]}, "format": _fmt(e)}}}} for e in ESTADOS]
    req.append({"repeatCell": {"range": r, "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}},
                               "fields": "userEnteredFormat.horizontalAlignment"}})
    return req


def es_regla_estado(cf: dict) -> bool:
    """¿Esta regla de formato condicional es un color de ESTADO puesto por el motor?"""
    c = cf.get("booleanRule", {}).get("condition", {})
    vals = c.get("values") or [{}]
    return c.get("type") == "TEXT_EQ" and vals[0].get("userEnteredValue") in ESTADOS


def lista_etiquetas(sid: int, i_ab: int, fila0: int, n_lotes: int) -> list[dict]:
    """Lista desplegable de COMENTARIO con las etiquetas del catálogo. strict=False: no rechaza lo que ya había."""
    return [{"setDataValidation": {"range": _rango(sid, fila0, fila0 + max(n_lotes, 1) + 200, i_ab), "rule": {
        "condition": {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": m} for m in ETIQUETAS]},
        "showCustomUi": True, "strict": False}}}]


def leyenda(i_ab: int) -> tuple[list[list], list[tuple[int, int, str]]]:
    """Leyenda de las filas 1–6 desde COMENTARIO: 3 bloques por familia (etiqueta | estado · qué significa).
    Devuelve (las 6 filas de valores desde la columna de COMENTARIO, [(fila0, col0, estado)] para colorear)."""
    familias = (("DISPERSADO", "DISPERSAR", "EN ESPERA"), ("EN CORRECCIÓN", "REVISAR"), ("NO SE DISPERSA",))
    bloques = [[x for x in CATALOGO if x[1] in fam] for fam in familias]
    # el primer bloque tiene 7: el 7º pasa al final del segundo (que tiene 5)
    if len(bloques[0]) > 6:
        bloques[1] += bloques[0][6:]
        bloques[0] = bloques[0][:6]
    ancho = 4 * len(bloques)
    filas = [[""] * ancho for _ in range(6)]
    colores = []
    for b, bloque in enumerate(bloques):
        for k, (m, e, d, _) in enumerate(bloque[:6]):
            filas[k][b * 4], filas[k][b * 4 + 1] = m, f"{e} · {d}"
            colores.append((k, i_ab + b * 4, e))
    return filas, colores


def formato_leyenda(sid: int, colores: list[tuple[int, int, str]]) -> list[dict]:
    req = []
    for f, c, e in colores:
        req.append({"repeatCell": {"range": _rango(sid, f, f + 1, c), "cell": {"userEnteredFormat": _fmt(e)},
                                   "fields": "userEnteredFormat(backgroundColor,textFormat)"}})
        req.append({"repeatCell": {"range": _rango(sid, f, f + 1, c + 1), "cell": {"userEnteredFormat": {
            "textFormat": {"bold": False, "foregroundColor": rgb(ESTADOS[e][1])}}},
            "fields": "userEnteredFormat.textFormat"}})
    return req


def formato_catalogo(sid: int) -> list[dict]:
    n = len(CATALOGO)
    req = [{"repeatCell": {"range": _rango(sid, 0, 1, 0, 4), "cell": {"userEnteredFormat": {
                "backgroundColor": rgb("#06263A"), "textFormat": {"bold": True, "foregroundColor": rgb("#FFFFFF")}}},
                "fields": "userEnteredFormat(backgroundColor,textFormat)"}},
           {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 1}},
                                      "fields": "gridProperties.frozenRowCount"}},
           {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": 0, "endIndex": 4},
                                          "properties": {"pixelSize": 260}, "fields": "pixelSize"}}]
    for k, (_, e, *_) in enumerate(CATALOGO, start=1):
        req.append({"repeatCell": {"range": _rango(sid, k, k + 1, 1), "cell": {"userEnteredFormat": _fmt(e)},
                                   "fields": "userEnteredFormat(backgroundColor,textFormat)"}})
    for k, e in enumerate(ESTADOS, start=n + 3):
        req.append({"repeatCell": {"range": _rango(sid, k, k + 1, 0), "cell": {"userEnteredFormat": _fmt(e)},
                                   "fields": "userEnteredFormat(backgroundColor,textFormat)"}})
    return req
