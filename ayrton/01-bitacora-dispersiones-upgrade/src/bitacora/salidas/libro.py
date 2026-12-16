"""Presentación en Google Sheets: nombres de pestañas, LÉEME, CONSULTA LOTE y formatos.

Solo arma datos y "requests" de la API; quien escribe es `bitacora.hojas.Libro`.
"""

from __future__ import annotations

from datetime import date

from ..hojas import PREFIJO
from ..modelo import Etiqueta
from . import dia

MESES = ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]

# Evidencia: nombre de la tabla (salidas.evidencia) -> pestaña
EVIDENCIA = {"VENTANA": "VENTANA", "DEPOSITOS": "DEPOSITOS", "PAGOS_GPH": "PAGOS GPH",
             "HISTORIAL": "HISTORIAL", "REPARTO": "REPARTO"}

VERDE, AMARILLO, GRIS, NARANJA = ({"red": .80, "green": .94, "blue": .80}, {"red": 1, "green": .95, "blue": .70},
                                  {"red": .90, "green": .90, "blue": .90}, {"red": .99, "green": .85, "blue": .70})


# Nota de cada encabezado de la pestaña del día (se ve al pasar el mouse por la fila 8). Lenguaje sencillo:
# de dónde sale el dato y cómo se calcula. Clave = columna de la bitácora de Bere (A–AT) o título de una insertada.
LISTA_CRM = ("De dónde sale: la lista de lotes del CRM\n"
             "(Comisiones › Dispersión), descargada hoy.")
VENTANITA = ("la ventanita que abre el CRM al darle clic a un lote en Comisiones › Dispersión "
             "(la que trae los saldos, la lista de comisionistas y el botón Dispersar)")
COPIA_BERE = ("De dónde sale: copiado tal cual de la bitácora de Bere.\n\n"
              "El motor NO lo calcula, así que puede estar viejo.")
MOTOR = "LO LLENA EL MOTOR.\n\n"
NOTAS_DIA = {
    **{c: LISTA_CRM for c in "A B D E F G H I J K L M N P Q R X Y".split()},
    "C": LISTA_CRM + "\n\nSe lee así: LOTE (LOTE DE DONDE VIENE).\nSi los dos son iguales, el lote se reestructuró "
                     "en el mismo lugar; si no, es una reubicación.",
    "O": LISTA_CRM + "\n\nJunta: estatus de contratación + tipo de proceso + tipo de contrato.",
    "S": LISTA_CRM + "\n\nOjo: este % lo pone el CRM y NO sirve para saber si es terreno o Upgrade "
                     "(trae 0.6%, 1.2%, 7.2%, 8%, 9%… o 'SIN ESPECIFICAR').",
    "T": LISTA_CRM + "\n\nComisión total según el CRM.\nSi dice $0, el CRM perdió el registro de la comisión.",
    "U": LISTA_CRM + "\n\nComisión ya pagada según el CRM.",
    "V": LISTA_CRM + "\n\nComisión que falta según el CRM.",
    "W": ("De dónde sale: la bitácora de Bere (la descarga del CRM no lo trae).\n\n"
          "DISPERSIÓN EEC = Upgrade.\nDISPERSIÓN VENTAS = primera venta de terrenos.\n\n"
          "Si el lote es nuevo para Bere, el motor pone EEC."),
    "Z": ("Fecha de jurídico (cuando se elaboró el contrato).\n\n"
          "De dónde sale: el 'Historial proceso' del lote en el CRM.\nSi no hay historial, se usa la que tenía Bere."),
    "AA": "De dónde sale: la bitácora de Bere.\n\n#N/D = el lote no está en Maderas Flex.",
    "AB": (MOTOR + "Qué es: la etiqueta que propone el motor, como chip de la lista de Bere.\n\n"
           "REVISAR = el motor no pudo decidir; hay que revisarlo a mano.\n"
           "YA DISPERSADO = el lote ya no aparece en Comisiones › Dispersión (alguien ya lo dispersó).\n\n"
           "Qué significa cada etiqueta: pestaña CATÁLOGO ETIQUETAS."),
    "ESTADO": ("Sale solo de la etiqueta de COMENTARIO (pestaña CATÁLOGO ETIQUETAS). No se escribe a mano.\n\n"
               "DISPERSAR = listo para dispersar.\nEN ESPERA = falta algo que llega solo (dinero, mensualidad).\n"
               "EN CORRECCIÓN = falta que otra área corrija algo.\nNO SE DISPERSA = no entra en la dispersión normal.\n"
               "DISPERSADO = ya se pagó.\nREVISAR = nadie ha decidido todavía."),
    "ALERTA SISTEMAS": (MOTOR + "Qué es: errores de los sistemas (CRM, Neodata), no del lote.\n\n"
                        "No cambian la etiqueta. Sirven para revisar y para reportarlos a TI.\n\n"
                        "Ejemplos:\n• TRASPASO ABSORBIÓ $X: pagos del cliente que se quedaron dentro del traspaso.\n"
                        "• CRM INFLADO: el CRM ofrece repartir más dinero del que hay.\n"
                        "• PANEL SIN COMISIÓN REGISTRADA: el CRM perdió el registro de la comisión."),
    "AC": (MOTOR + "Qué es: una nota corta, como las que escribe Bere, con la razón y los montos.\n\n"
           "Siempre termina con 'REVISADO EL dd-mm-aaaa (MOTOR)'."),
    "OBSERVACIONES BERE": ("Qué es: la nota que tenía Bere, sin cambios.\n\n"
                           "Aquí quedan sus decisiones especiales (bono de tierra, indicaciones de Dirección, etc.)."),
    **{c: COPIA_BERE for c in "AD AE AF AG AH AI AJ AK AL AS".split()},
    "AM": (MOTOR + "Pregunta que responde: ¿a los vendedores de la primera venta todavía se les debe comisión?\n\n"
           "• SI = todavía se les debe.\n• NO = ya se les pagó todo.\n"
           "• UPGRADE = el lote es Upgrade; las columnas de al lado muestran la comisión de Upgrade."),
    "AN": (MOTOR + "Terrenos (VENTAS): precio del lote ORIGINAL, del Reporte de ventas del CRM.\n\n"
           "Upgrade: precio del lote NUEVO."),
    "AO": (MOTOR + "Terrenos (VENTAS): precio original × % del plan de venta.\n"
           "El % lo dice el CRM (8%, 9%, 13%…); no siempre es 8%.\n\n"
           "Upgrade: la comisión de Upgrade que muestra " + VENTANITA + ".\n"
           "Puede ser 0.6%, 1%, 1.2%, 5.5% o 6%, según el plan."),
    "AP": (MOTOR + "Terrenos (VENTAS): la que tenía Bere.\n"
           "Si estaba vacía: total menos lo que el CRM dice que falta pagar a los vendedores.\n\n"
           "Upgrade: lo ya pagado ('abonado') en " + VENTANITA + "."),
    "AQ": MOTOR + "Lo que falta pagar.\n\nTerrenos: total − pagada.\nUpgrade: el 'pendiente' de " + VENTANITA + ".",
    "AR": (MOTOR + "Todo lo que el cliente ha pagado, según Neodata, al día de hoy.\n\n"
           "Sale de " + VENTANITA + ". No cuenta las 'cuentas de orden' (movimientos que no son dinero real)."),
    "AT": "Fórmula de Bere: días hábiles desde que el lote apareció en Comisiones › Dispersión.",
}

def nombre_dia(d: date) -> str:
    return f"{PREFIJO}{d.day:02d} {MESES[d.month - 1]} {d.year}"


def nombre(tabla: str) -> str:
    return PREFIJO + EVIDENCIA.get(tabla, tabla)


LEEME_NOMBRE, CONSULTA_NOMBRE, LOG_NOMBRE = PREFIJO + "LÉEME", PREFIJO + "CONSULTA LOTE", PREFIJO + "LOG"
# Copia manual de la pestaña del día de Bere: da el formato exacto (leyenda, colores, fórmulas).
PLANTILLA_NOMBRE = PREFIJO + "PLANTILLA"

# índices (base 0) de la pestaña del día (con la columna AD insertada)
COL_ID = dia.COLUMNAS.index(dia.COL_ID_LOTE)


def leeme(resumen: dict, hoja_dia: str) -> list[list]:
    et = resumen.get("etiquetas", {})
    filas = [
        ["BITÁCORA UPGRADE AUTOMÁTICA — cómo usar este libro"],
        [""],
        ["Última corrida", resumen.get("generado", "")],
        ["Pestaña de Bere usada (asignación y comentarios)", resumen.get("hoja_bere", "")],
        ["Pestaña del día", hoja_dia],
        [""],
        ["PESTAÑAS"],
        [hoja_dia, "Tus lotes del día con el formato de la bitácora de Bere. AB (COMENTARIO, chip) lo llena el motor; "
                   "AC (ALERTA SISTEMAS) marca problemas del CRM/Neodata/panel para cotejar y reportar a TI/Admon; "
                   "AD (OBSERVACIONES MOTOR) es la nota del motor y AE (OBSERVACIONES BERE) la nota que tenía Bere, sin tocar. "
                   "Por las dos columnas insertadas, lo demás de Bere va recorrido dos (su AD está en AF … su AT en AV)."],
        [CONSULTA_NOMBRE, "Elige un lote en la celda B1 y verás junta toda su evidencia."],
        *[[nombre(t), d] for t, d in [("VENTANA", "Saldos de la ventana del CRM (disponible, cuenta nueva/anterior, atorado)."),
                                      ("DEPOSITOS", "Depósitos de Neodata por folio; 'SÍ' = el folio también está en la cuenta del traspaso."),
                                      ("PAGOS_GPH", "Pagos del estado de cuenta por folio y plan (de Neodata o del GPH: columna ORIGEN)."),
                                      ("HISTORIAL", "Historial de proceso (fecha de jurídico) y de contratación (leyenda 2ª/3ª)."),
                                      ("REPARTO", "Comisionistas de la ventana con su %, total, abonado y pendiente.")]],
        [LOG_NOMBRE, "Una fila por corrida: hora, datos usados y avisos."],
        [""],
        ["CONTEO DE HOY"],
        *[[k, v] for k, v in sorted(et.items(), key=lambda x: -x[1])],
        ["Para revisar (REVISAR)", resumen.get("para_revisar", resumen.get("con_revision_manual", 0))],
        ["Con advertencia (VERIFICAR en la observación)", resumen.get("con_advertencia", 0)],
        [""],
        ["AVISOS"],
        *([[a] for a in resumen.get("avisos", [])] or [["(ninguno)"]]),
        [""],
        ["Reglas en orden: indicaciones → Flex → 1ª comisión → comisionistas → esquema 5% → 2ª/3ª mensualidad → saldo (folio, atorado)."],
        ["Este libro es de PRUEBA. Las pestañas sin 'AUTO' son la copia de la bitácora de Bere: el motor no las toca."],
    ]
    return filas


def formato_dia(sheet_id: int, n_lotes: int) -> list[dict]:
    """Sobre la copia de la plantilla de Bere solo se pone el filtro; todo lo demás queda como la plantilla."""
    from openpyxl.utils import column_index_from_string
    insertadas = {t: dia.indice_insertada(t) for _, t, _ in dia.INSERCIONES}   # su índice base 0
    notas = []
    for clave, texto in NOTAS_DIA.items():
        i = insertadas[clave] if clave in insertadas else column_index_from_string(dia.en_auto(clave)) - 1
        notas.append({"updateCells": {"range": {"sheetId": sheet_id, "startRowIndex": dia.FILA_ENCABEZADO - 1,
                                                "endRowIndex": dia.FILA_ENCABEZADO, "startColumnIndex": i, "endColumnIndex": i + 1},
                                      "rows": [{"values": [{"note": texto}]}], "fields": "note"}})
    return notas + [{"setBasicFilter": {"filter": {"range": {"sheetId": sheet_id, "startRowIndex": dia.FILA_ENCABEZADO - 1,
                                                     "endRowIndex": dia.FILA_DATOS - 1 + n_lotes,
                                                     "startColumnIndex": 0, "endColumnIndex": dia.N_COLUMNAS}}}}]


def formato_foto(sheet_id: int, proteger: bool = True) -> list[dict]:
    """ETIQUETA MOTOR (la foto de lo que el motor escribió en COMENTARIO): oculta y, si se pide, con aviso al editarla
    (protección de solo advertencia: no bloquea a nadie, pero avisa)."""
    c = dia.N_TOTAL - 1
    rango = {"sheetId": sheet_id, "startColumnIndex": c, "endColumnIndex": c + 1}
    out = [{"updateDimensionProperties": {"range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": c, "endIndex": c + 1},
                                          "properties": {"hiddenByUser": True}, "fields": "hiddenByUser"}}]
    if proteger:
        out.append({"addProtectedRange": {"protectedRange": {
            "range": rango, "warningOnly": True,
            "description": "ETIQUETA MOTOR: lo que escribió el motor en COMENTARIO. Con esto sabe qué cambió Bere. No editar."}}})
    return out


# Lote ADMINISTRADO POR BERE (25-nov): su etiqueta manda. Se ve al instante, con formato condicional contra la foto
# oculta: COMENTARIO distinto de lo que escribió el motor, o ya fijado de días anteriores.
# Turquesa fuerte (#46BDC6) + negritas: Bere no usa ese color (sus marcas son rojos, amarillo, naranja y dorado).
COLOR_BERE = {"red": 0x46 / 255, "green": 0xBD / 255, "blue": 0xC6 / 255}
MARCA_BERE = "LOTE ADMINISTRADO POR BERE"


FIRMA_REGLA = '"FIJADO BERE: "'   # aparece en toda versión de la fórmula: así se encuentra la regla del motor
FIRMA_VERIFICAR = "// VERIFICAR:"  # 26-nov: lote etiquetado con algo por confirmar (dia.advertencia) → celda en amarillo
FIRMAS_DEL_MOTOR = (FIRMA_REGLA, FIRMA_VERIFICAR)   # reglas condicionales que el motor reemplaza en cada publicación


def formula_administrado() -> str:
    from openpyxl.utils import get_column_letter
    ab, foto, f = dia.COL_COMENTARIO, get_column_letter(dia.N_TOTAL), dia.FILA_DATOS
    return f'=AND(${ab}{f}<>"",OR(LEFT(${foto}{f},13)="FIJADO BERE: ",${ab}{f}<>${foto}{f}))'


def formato_administrado(sheet_id: int, n_lotes: int) -> list[dict]:
    """Fondo turquesa y negritas en el LOTE (C) y el COMENTARIO (AB) de los lotes que administra Bere, más una nota en el encabezado."""
    r0, r1 = dia.FILA_DATOS - 1, dia.FILA_DATOS - 1 + max(n_lotes, 1) + 200   # +200: filas que Bere agregue abajo
    rangos = [{"sheetId": sheet_id, "startRowIndex": r0, "endRowIndex": r1, "startColumnIndex": c, "endColumnIndex": c + 1}
              for c in (dia.COLUMNAS.index("C"), dia.COLUMNAS.index(dia.COL_COMENTARIO))]
    ab = dia.COLUMNAS.index(dia.COL_COMENTARIO)
    return [{"addConditionalFormatRule": {"index": 0, "rule": {
                "ranges": rangos,
                "booleanRule": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": formula_administrado()}]},
                                "format": {"backgroundColor": COLOR_BERE, "textFormat": {"bold": True}}}}}},
            *formato_verificar(sheet_id, n_lotes),
            {"updateCells": {"range": {"sheetId": sheet_id, "startRowIndex": dia.FILA_ENCABEZADO - 1, "endRowIndex": dia.FILA_ENCABEZADO,
                                       "startColumnIndex": ab, "endColumnIndex": ab + 1},
                             "rows": [{"values": [{"note": f"Fondo turquesa (en LOTE y COMENTARIO) = {MARCA_BERE}: Bere cambió la "
                                                            "etiqueta del motor. Se respeta en los días siguientes hasta que "
                                                            "ella la borre o la cambie."}]}], "fields": "note"}}]


def formato_verificar(sheet_id: int, n_lotes: int) -> list[dict]:
    """OBSERVACIONES MOTOR en amarillo cuando trae «// VERIFICAR: …»: la etiqueta está decidida pero hay algo que
    confirmar antes de actuar (segundo proceso, sin estado de cuenta, sin fecha de jurídico…)."""
    from .catalogo import rgb
    from openpyxl.utils import column_index_from_string
    c = column_index_from_string(dia.L_OBS_MOTOR) - 1   # AE: la AC de Bere recorrida por las columnas insertadas
    r0, r1 = dia.FILA_DATOS - 1, dia.FILA_DATOS - 1 + max(n_lotes, 1) + 200
    return [{"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": [{"sheetId": sheet_id, "startRowIndex": r0, "endRowIndex": r1, "startColumnIndex": c, "endColumnIndex": c + 1}],
        "booleanRule": {"condition": {"type": "TEXT_CONTAINS", "values": [{"userEnteredValue": FIRMA_VERIFICAR}]},
                        "format": {"backgroundColor": rgb("#FFEB9C"), "textFormat": {"foregroundColor": rgb("#5C4300")}}}}}}]


def formato_numeros_dia(sheet_id: int, n_lotes: int) -> list[dict]:
    """Formatos de número como los usa Bere (la plantilla los tiene por renglón, no por columna).
    Se aplican AL FINAL de la publicación: si se aplican junto a la escritura de datos, el
    autoformato de Sheets los reemplaza unos segundos después (comprobado el 20-nov)."""
    r0, r1 = dia.FILA_DATOS - 1, dia.FILA_DATOS - 1 + n_lotes

    def numero(col: str, tipo: str, patron: str) -> dict:
        c = dia.COLUMNAS.index(col)
        return {"repeatCell": {"range": {"sheetId": sheet_id, "startRowIndex": r0, "endRowIndex": r1, "startColumnIndex": c, "endColumnIndex": c + 1},
                               "cell": {"userEnteredFormat": {"numberFormat": {"type": tipo, "pattern": patron}}},
                               "fields": "userEnteredFormat.numberFormat"}}

    return [numero("S", "PERCENT", "[<0.01]0.00%;0%"), numero("X", "DATE", "d mmm yy"), numero("Z", "DATE_TIME", "yyyy-mm-dd h:mm:ss")]


def _formato_fecha(rango: dict) -> dict:
    return {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": {"numberFormat": {"type": "DATE_TIME", "pattern": "yyyy-mm-dd hh:mm"}}},
                           "fields": "userEnteredFormat.numberFormat"}}
