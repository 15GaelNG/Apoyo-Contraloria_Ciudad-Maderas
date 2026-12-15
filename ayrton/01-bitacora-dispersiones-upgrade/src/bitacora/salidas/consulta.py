"""Pestaña AUTO CONSULTA LOTE: vista ejecutiva de un lote.

Principios de diseño (UI/UX para tableros en hojas de cálculo):
- Jerarquía: lo que decide (etiqueta, disponible, fecha de jurídico) arriba, en tarjetas grandes.
- Separar datos de presentación: aquí solo hay fórmulas que leen la pestaña del día y la evidencia.
- Estado con color + ícono + texto (accesible para daltonismo; nunca solo rojo/verde).
- Tablas: texto a la izquierda, números a la derecha con formato de moneda, encabezados en
  negrita sobre gris claro, divisores sutiles, sin cuadrícula, mucho espacio en blanco.
- Divulgación progresiva: solo lo más reciente (últimos N); el detalle completo vive en la evidencia.
- Paleta neutra (gris pizarra) con un solo acento (índigo); colores de estado suaves.
"""

from __future__ import annotations

from . import dia

FUENTE = "Inter"

# ---- paleta ----
def _rgb(h: str) -> dict:
    h = h.lstrip("#")
    return {"red": int(h[0:2], 16) / 255, "green": int(h[2:4], 16) / 255, "blue": int(h[4:6], 16) / 255}

TINTA, SUAVE, BORDE, FONDO_ENC, TARJETA = _rgb("1F2937"), _rgb("6B7280"), _rgb("E5E7EB"), _rgb("F3F4F6"), _rgb("F9FAFB")
ACENTO, ACENTO_FONDO, BLANCO = _rgb("4338CA"), _rgb("EEF2FF"), _rgb("FFFFFF")
ESTADOS = {  # (fondo, texto)
    "ok": (_rgb("DCFCE7"), _rgb("166534")), "alto": (_rgb("FEF3C7"), _rgb("92400E")),
    "nada": (_rgb("E5E7EB"), _rgb("374151")), "revisar": (_rgb("DBEAFE"), _rgb("1E40AF")),
    "aviso": (_rgb("FFEDD5"), _rgb("9A3412")),
}

# ---- rejilla: A y K son márgenes/ayuda; B..J contenido ----
ANCHOS = {"A": 24, "B": 130, "C": 220, "D": 220, "E": 360, "F": 120, "G": 120, "H": 120, "I": 120, "J": 120, "K": 40}
COLS = list(ANCHOS)
CLAVE = "$K$5"           # celda oculta con el código del lote (sin el origen entre paréntesis)
FILAS_REPARTO, FILAS_DEPOSITOS, FILAS_PAGOS, FILAS_HISTORIAL = 6, 8, 12, 12

# filas (1-based)
R_TITULO, R_SUB, R_LOTE = 2, 3, 5
R_ETQ, R_VAL = 7, 8
R_MOTIVO, R_REVISAR, R_BERE = 10, 11, 12
R_SALDOS = 14
R_REPARTO = R_SALDOS + 4
R_DEPOS = R_REPARTO + 2 + FILAS_REPARTO + 1
R_PAGOS = R_DEPOS + 2 + FILAS_DEPOSITOS + 1
R_HIST = R_PAGOS + 2 + FILAS_PAGOS + 1
R_PIE = R_HIST + 2 + FILAS_HISTORIAL + 1
TOTAL_FILAS = R_PIE + 1


def _ev(nombre_pestana: str) -> str:
    return f"'{nombre_pestana}'"


def tabla(hoja_dia: str, ev: dict[str, str]) -> list[list]:
    """Rejilla de valores y fórmulas. `ev` = nombre de tabla de evidencia -> nombre de pestaña."""
    g = [[""] * len(COLS) for _ in range(TOTAL_FILAS)]

    def pon(celda: str, valor) -> None:
        col = "".join(c for c in celda if c.isalpha())
        fila = int("".join(c for c in celda if c.isdigit()))
        g[fila - 1][COLS.index(col)] = valor

    d, F = f"'{hoja_dia}'", dia.FILA_DATOS
    vacio = f'{CLAVE}=""'

    def del_dia(col: str, alterno: str = '"—"') -> str:
        return f'=IF({vacio},"—",IFERROR(INDEX(FILTER({d}!{col}{F}:{col},LEFT({d}!C{F}:C,LEN({CLAVE}))={CLAVE}),1),{alterno}))'

    def de(tabla_ev: str, col: str) -> str:
        t = _ev(ev[tabla_ev])
        return f'=IF({vacio},"",IFERROR(INDEX(FILTER({t}!{col}2:{col},{t}!A2:A={CLAVE}),1),"—"))'

    # encabezado
    pon(f"B{R_TITULO}", "Consulta de lote")
    pon(f"B{R_SUB}", f"Bitácora Upgrade · {hoja_dia.replace('AUTO ', '')} · toda la evidencia de un lote en una sola vista")
    pon(f"B{R_LOTE}", "LOTE")
    pon(f"F{R_LOTE}", f'=IF(C{R_LOTE}="","◂  Elige un lote de la lista","")')
    pon(f"K{R_LOTE}", f'=IFERROR(REGEXEXTRACT(C{R_LOTE},"^\\S+"),"")')

    # tarjetas
    for celda, texto in [("B", "ETIQUETA (MOTOR)"), ("D", "DISPONIBLE (VENTANA CRM)"), ("E", "FECHA DE JURÍDICO"),
                         ("F", "ASIGNADO A"), ("H", "DÍAS EN EL PANEL")]:
        pon(f"{celda}{R_ETQ}", texto)
    etq = (f'=IF({vacio},"—",LET(x,IFERROR(INDEX(FILTER({d}!AB{F}:AB,LEFT({d}!C{F}:C,LEN({CLAVE}))={CLAVE}),1),""),'
           f'IFS(x="","?  REVISAR A MANO",x="YA DISPERSADO","●  YA DISPERSADO",x="REVISADO SIN DISPERSAR","✓  LISTO PARA DISPERSAR",x="SIN SALDO UPGRADE","■  SIN SALDO UPGRADE",'
           f'x="REVISAR","?  REVISAR A MANO",TRUE,"▲  "&x)))')
    pon(f"B{R_VAL}", etq)
    pon(f"D{R_VAL}", de("VENTANA", "B"))
    pon(f"E{R_VAL}", del_dia("Z"))
    pon(f"F{R_VAL}", del_dia(dia.en_auto("AD")))
    pon(f"H{R_VAL}", del_dia(dia.en_auto("AT")))

    # explicación
    pon(f"B{R_MOTIVO}", "OBSERVACIONES MOTOR")
    pon(f"C{R_MOTIVO}", del_dia(dia.L_OBS_MOTOR))
    pon(f"B{R_REVISAR}", "OBSERVACIONES BERE")
    pon(f"C{R_REVISAR}", del_dia(dia.L_OBS_BERE, '""'))
    pon(f"B{R_BERE}", "ALERTA SISTEMAS")
    pon(f"C{R_BERE}", del_dia(dia.L_ALERTA, '""'))

    # saldos (mini tarjetas)
    pon(f"B{R_SALDOS}", "Saldos en Neodata  ·  ventana del CRM")
    for col, texto, c_ev in [("B", "Enganche (traspaso)", "C"), ("C", "Cuenta anterior", "D"), ("D", "Cuenta nueva", "E"),
                             ("E", "Atorado en la cuenta anterior", "F"), ("F", "Mensaje del CRM", "G")]:
        pon(f"{col}{R_SALDOS + 1}", texto)
        pon(f"{col}{R_SALDOS + 2}", de("VENTANA", c_ev))

    def seccion(fila: int, titulo: str, encabezados: list[str], formula: str, nota: str = "") -> None:
        pon(f"B{fila}", titulo)
        if nota:
            pon(f"H{fila}", nota)
        for i, h in enumerate(encabezados):
            pon(f"{COLS[1 + i]}{fila + 1}", h)
        pon(f"B{fila + 2}", formula)

    t = _ev(ev["REPARTO"])
    seccion(R_REPARTO, "Comisionistas", ["Puesto", "Nombre", "%", "Comisión total", "Abonado", "Pendiente"],
            f'=IF({vacio},"",IFERROR(ARRAY_CONSTRAIN(FILTER({t}!B2:G,{t}!A2:A={CLAVE}),{FILAS_REPARTO},6),"Sin comisionistas en la ventana"))')
    t = _ev(ev["DEPOSITOS"])
    seccion(R_DEPOS, "Depósitos en la cuenta nueva", ["Fecha póliza", "Folio", "Cuenta", "¿Folio del traspaso?", "Aplicado (cuenta)"],
            f'=IF({vacio},"",IFERROR(ARRAY_CONSTRAIN(UNIQUE(CHOOSECOLS(FILTER({t}!A2:F,{t}!A2:A={CLAVE},{t}!B2:B="NUEVA"),6,3,2,4,5)),'
            f'{FILAS_DEPOSITOS},5),"Sin depósitos en la cuenta nueva"))',
            nota=f'=IF({vacio},"",COUNTIFS({t}!A2:A,{CLAVE},{t}!B2:B,"ANTERIOR*")&" depósitos en la cuenta del traspaso")')
    t = _ev(ev["PAGOS_GPH"])
    seccion(R_PAGOS, f"Últimos {FILAS_PAGOS} pagos  ·  estado de cuenta", ["Fecha", "Folio", "Plan", "Plan nuevo", "Capital"],
            f'=IF({vacio},"",IFERROR(ARRAY_CONSTRAIN(SORT(CHOOSECOLS(FILTER({t}!A2:F,{t}!A2:A={CLAVE}),2,3,4,6,5),1,FALSE),'
            f'{FILAS_PAGOS},5),"Sin estado de cuenta"))')
    t = _ev(ev["HISTORIAL"])
    seccion(R_HIST, f"Historial reciente  ·  últimos {FILAS_HISTORIAL} movimientos", ["Fecha", "Usuario", "Movimiento", "Comentario", "Fuente"],
            f'=IF({vacio},"",IFERROR(ARRAY_CONSTRAIN(SORT(CHOOSECOLS(FILTER({t}!A2:F,{t}!A2:A={CLAVE}),3,4,5,6,2),1,FALSE),'
            f'{FILAS_HISTORIAL},5),"Sin historial"))')

    pon(f"B{R_PIE}", "Detalle completo en las pestañas  " + "  ·  ".join(ev.values()) + ".   Los datos se reescriben en cada corrida.")
    return g


def formato(sheet_id: int, hoja_dia: str) -> list[dict]:
    """Requests de formato (batchUpdate) para la rejilla de `tabla`."""
    reqs: list[dict] = []

    def rng(a1: str) -> dict:
        def parte(p: str) -> tuple[int, int]:
            col = "".join(c for c in p if c.isalpha()); fila = int("".join(c for c in p if c.isdigit()))
            return COLS.index(col), fila - 1
        ini, fin = (a1.split(":") + [a1])[:2]
        c0, r0 = parte(ini); c1, r1 = parte(fin)
        return {"sheetId": sheet_id, "startRowIndex": r0, "endRowIndex": r1 + 1, "startColumnIndex": c0, "endColumnIndex": c1 + 1}

    def fmt(a1: str, **f) -> None:
        cell, campos = {}, []
        if "fondo" in f: cell["backgroundColor"] = f["fondo"]; campos.append("backgroundColor")
        tf = {}
        for k, api in [("color", "foregroundColor"), ("tam", "fontSize"), ("negrita", "bold"), ("fuente", "fontFamily"), ("cursiva", "italic")]:
            if k in f: tf[api] = f[k]; campos.append(f"textFormat.{api}")
        if tf: cell["textFormat"] = tf
        for k, api in [("h", "horizontalAlignment"), ("v", "verticalAlignment"), ("ajuste", "wrapStrategy")]:
            if k in f: cell[api] = f[k]; campos.append(api)
        if "numero" in f: cell["numberFormat"] = f["numero"]; campos.append("numberFormat")
        if "relleno" in f: cell["padding"] = f["relleno"]; campos.append("padding")
        reqs.append({"repeatCell": {"range": rng(a1), "cell": {"userEnteredFormat": cell},
                                    "fields": ",".join("userEnteredFormat." + c for c in campos)}})

    def unir(a1: str) -> None:
        reqs.append({"mergeCells": {"range": rng(a1), "mergeType": "MERGE_ALL"}})

    def borde(a1: str, lado: str = "bottom", color=BORDE, ancho: int = 1) -> None:
        """lado: 'bottom' (línea inferior) o 'filas' (divisores sutiles entre renglones)."""
        estilo = {"style": "SOLID" if ancho == 1 else "SOLID_MEDIUM", "color": color}
        clave = "innerHorizontal" if lado == "filas" else lado
        reqs.append({"updateBorders": {"range": rng(a1), clave: estilo}})

    def alto(fila: int, px: int, hasta: int | None = None) -> None:
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sheet_id, "dimension": "ROWS", "startIndex": fila - 1, "endIndex": hasta or fila},
                                                   "properties": {"pixelSize": px}, "fields": "pixelSize"}})

    moneda = {"type": "CURRENCY", "pattern": "$#,##0.00"}
    ult = TOTAL_FILAS

    # hoja: sin cuadrícula, encabezado congelado, columna de ayuda oculta, fuente base
    reqs.append({"updateSheetProperties": {"properties": {"sheetId": sheet_id, "gridProperties": {"hideGridlines": True, "frozenRowCount": R_LOTE},
                                                          "tabColorStyle": {"rgbColor": ACENTO}},
                                           "fields": "gridProperties.hideGridlines,gridProperties.frozenRowCount,tabColorStyle"}})
    for i, (col, px) in enumerate(ANCHOS.items()):
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                   "properties": {"pixelSize": px, "hiddenByUser": col == "K"}, "fields": "pixelSize,hiddenByUser"}})
    fmt(f"A1:K{ult}", fuente=FUENTE, tam=10, color=TINTA, v="MIDDLE", fondo=BLANCO)
    alto(1, 12); alto(R_TITULO, 40); alto(R_SUB, 22); alto(4, 12); alto(R_LOTE, 38); alto(6, 14)

    # título y lote
    fmt(f"B{R_TITULO}", tam=20, negrita=True)
    fmt(f"B{R_SUB}", tam=10, color=SUAVE)
    fmt(f"B{R_LOTE}", tam=9, negrita=True, color=SUAVE)
    unir(f"C{R_LOTE}:E{R_LOTE}")
    fmt(f"C{R_LOTE}:E{R_LOTE}", tam=13, negrita=True, color=ACENTO, fondo=ACENTO_FONDO)
    borde(f"C{R_LOTE}:E{R_LOTE}", "bottom", ACENTO, 2)
    fmt(f"F{R_LOTE}", tam=9, color=SUAVE, cursiva=True)
    reqs.append({"setDataValidation": {"range": rng(f"C{R_LOTE}"), "rule": {
        "condition": {"type": "ONE_OF_RANGE", "values": [{"userEnteredValue": f"='{hoja_dia}'!C{dia.FILA_DATOS}:C"}]},
        "showCustomUi": True, "strict": False}}})

    # tarjetas
    tarjetas = [("B", "C"), ("D", "D"), ("E", "E"), ("F", "G"), ("H", "J")]
    for a, b in tarjetas:
        for fila in (R_ETQ, R_VAL):
            if a != b: unir(f"{a}{fila}:{b}{fila}")
        fmt(f"{a}{R_ETQ}:{b}{R_VAL}", fondo=TARJETA)
        fmt(f"{a}{R_ETQ}:{b}{R_ETQ}", tam=8, negrita=True, color=SUAVE, v="BOTTOM", relleno={"left": 10, "top": 6})
        fmt(f"{a}{R_VAL}:{b}{R_VAL}", tam=15, negrita=True, v="MIDDLE", relleno={"left": 10})
        borde(f"{a}{R_VAL}:{b}{R_VAL}", "bottom", BORDE, 2)
    fmt(f"D{R_VAL}", numero=moneda, h="LEFT")
    fmt(f"E{R_VAL}", numero={"type": "DATE_TIME", "pattern": "d mmm yyyy · hh:mm"})
    alto(R_ETQ, 26); alto(R_VAL, 44); alto(9, 14)
    # estado de la etiqueta: color + ícono + texto
    for patron, clave in [("^✓", "ok"), ("^■", "nada"), ("^\\?", "revisar"), ("^▲", "alto")]:
        fondo, texto = ESTADOS[clave]
        reqs.append({"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rng(f"B{R_VAL}:C{R_VAL}")], "booleanRule": {
            "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": f'=REGEXMATCH($B${R_VAL},"{patron}")'}]},
            "format": {"backgroundColor": fondo, "textFormat": {"foregroundColor": texto}}}}}})

    # motivo / revisar / comentario
    for fila in (R_MOTIVO, R_REVISAR, R_BERE):
        unir(f"C{fila}:J{fila}")
        fmt(f"B{fila}", tam=8, negrita=True, color=SUAVE, v="TOP", relleno={"top": 8})
        fmt(f"C{fila}:J{fila}", tam=10, ajuste="WRAP", v="TOP", relleno={"top": 6, "bottom": 6, "left": 8})
        borde(f"B{fila}:J{fila}", "bottom")
        alto(fila, 48)
    fmt(f"C{R_BERE}:J{R_BERE}", color=SUAVE)
    fondo, texto = ESTADOS["aviso"]
    reqs.append({"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rng(f"C{R_REVISAR}:J{R_REVISAR}")], "booleanRule": {
        "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": f'=LEN($C${R_REVISAR})>0'}]},
        "format": {"backgroundColor": fondo, "textFormat": {"foregroundColor": texto, "bold": True}}}}}})

    def titulo_seccion(fila: int) -> None:
        fmt(f"B{fila}", tam=12, negrita=True, color=TINTA, v="BOTTOM")
        fmt(f"H{fila}:J{fila}", tam=9, color=SUAVE, h="RIGHT", v="BOTTOM")
        borde(f"B{fila}:J{fila}", "bottom", ACENTO, 2)
        alto(fila, 34)

    def encabezado_tabla(fila: int, cols: str) -> None:
        fmt(f"{cols[0]}{fila}:{cols[1]}{fila}", tam=9, negrita=True, color=SUAVE, fondo=FONDO_ENC)
        alto(fila, 26)

    # saldos
    titulo_seccion(R_SALDOS)
    encabezado_tabla(R_SALDOS + 1, "BF")
    fmt(f"B{R_SALDOS + 2}:E{R_SALDOS + 2}", tam=12, negrita=True, numero=moneda, h="LEFT")
    fmt(f"F{R_SALDOS + 2}", tam=9, color=SUAVE, ajuste="WRAP")
    unir(f"F{R_SALDOS + 1}:J{R_SALDOS + 1}"); unir(f"F{R_SALDOS + 2}:J{R_SALDOS + 2}")
    alto(R_SALDOS + 2, 40)

    # tablas
    for fila, n, cols, numericas, ancho in [
        (R_REPARTO, FILAS_REPARTO, "BG", [("D", {"type": "PERCENT", "pattern": "0%"}), ("E", moneda), ("F", moneda), ("G", moneda)], None),
        (R_DEPOS, FILAS_DEPOSITOS, "BF", [("F", moneda)], None),
        (R_PAGOS, FILAS_PAGOS, "BF", [("F", moneda)], None),
        (R_HIST, FILAS_HISTORIAL, "BF", [], "E"),
    ]:
        titulo_seccion(fila)
        encabezado_tabla(fila + 1, cols)
        datos = f"{cols[0]}{fila + 2}:{cols[1]}{fila + 1 + n}"
        fmt(datos, tam=10, v="MIDDLE", relleno={"left": 4})
        borde(datos, "filas")
        borde(datos, "bottom")
        for col, nf in numericas:
            fmt(f"{col}{fila + 1}:{col}{fila + 1 + n}", h="RIGHT")
            fmt(f"{col}{fila + 2}:{col}{fila + 1 + n}", numero=nf)
        if ancho:  # comentarios largos: texto ajustado
            fmt(f"{ancho}{fila + 2}:{ancho}{fila + 1 + n}", ajuste="WRAP", v="TOP", tam=9)
            fmt(f"B{fila + 2}:D{fila + 1 + n}", v="TOP")
        alto(fila + 2, 28, fila + 1 + n + 0)
        alto(fila + n + 2, 14)
    # "¿folio del traspaso?" = SÍ resaltado
    fondo, texto = ESTADOS["alto"]
    reqs.append({"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rng(f"E{R_DEPOS + 2}:E{R_DEPOS + 1 + FILAS_DEPOSITOS}")], "booleanRule": {
        "condition": {"type": "TEXT_EQ", "values": [{"userEnteredValue": "SÍ"}]},
        "format": {"backgroundColor": fondo, "textFormat": {"foregroundColor": texto, "bold": True}}}}}})
    # pagos del plan nuevo en verde suave
    fondo, texto = ESTADOS["ok"]
    reqs.append({"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rng(f"E{R_PAGOS + 2}:E{R_PAGOS + 1 + FILAS_PAGOS}")], "booleanRule": {
        "condition": {"type": "TEXT_EQ", "values": [{"userEnteredValue": "SÍ"}]},
        "format": {"backgroundColor": fondo, "textFormat": {"foregroundColor": texto, "bold": True}}}}}})

    fmt(f"B{R_PIE}", tam=8, color=SUAVE, cursiva=True)
    return reqs
