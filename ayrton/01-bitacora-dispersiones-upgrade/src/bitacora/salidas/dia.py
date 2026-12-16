"""Presentador de la pestaña del día: la hoja de Bere tal cual, con TRES columnas insertadas.

Se arma en las coordenadas de Bere (A–AT) y al final se insertan:
- AB (COMENTARIO) = etiqueta del motor, como chip de la lista de Bere (catálogo: salidas.catalogo).
- AC (ESTADO) = insertada: sale sola de la etiqueta (fórmula contra la pestaña CATÁLOGO ETIQUETAS, 26-nov).
- AD (ALERTA SISTEMAS) = insertada: problemas del CRM / Neodata / panel (reglas.alertas).
- AE (OBSERVACIONES MOTOR) = la AC de Bere: nota corta del motor al estilo de Bere.
- AF (OBSERVACIONES BERE) = insertada: la nota que tenía Bere, sin tocar (bono de tierra, DG…).
Todo lo demás de Bere se recorre tres columnas: su AD queda en AG … su AT en AW.
"""

from __future__ import annotations

import re
import unicodedata
from datetime import date

from openpyxl.utils import get_column_letter

from ..fuentes.base import a_fecha, formula_fecha
from ..fuentes.bitacora_bere import TITULO_FOTO, texto_foto
from ..modelo import Etiqueta, Expediente, Resultado
from ..reglas.alertas import alertas
from . import catalogo

COLUMNAS = [get_column_letter(i) for i in range(1, 47)]  # A..AT, coordenadas de la bitácora de Bere
COL_ID_LOTE = "E"
# COMENTARIO (AB) lleva la etiqueta como chip de la lista desplegable (catálogo de 17 etiquetas, con REVISAR).
COL_COMENTARIO = "AB"
COL_OBSERVACIONES = "AC"
TITULO_AC = "OBSERVACIONES MOTOR"
# Columnas insertadas: (columna de Bere ANTES de la cual se inserta, título, ¿hereda formato de la izquierda?)
# Varias en la misma columna quedan en el orden de esta lista (ESTADO y luego ALERTA SISTEMAS).
INSERCIONES = [("AC", "ESTADO", False),                # no hereda de AB: AB trae la lista desplegable (chip)
               ("AC", "ALERTA SISTEMAS", False),
               ("AD", "OBSERVACIONES BERE", True)]      # hereda de AC (texto largo)
N_COLUMNAS = len(COLUMNAS) + len(INSERCIONES)          # A..AW en la pestaña del día
N_TOTAL = N_COLUMNAS + 1                               # + ETIQUETA MOTOR (AX, oculta): la foto de lo escrito en AB


def en_auto(col_bere: str) -> str:
    """Letra que tiene en la pestaña del día una columna de Bere (se recorre una por cada inserción antes de ella)."""
    i = COLUMNAS.index(col_bere)
    return get_column_letter(i + 1 + sum(1 for c, _, _ in INSERCIONES if COLUMNAS.index(c) <= i))


def orden_de_insercion(inserciones=INSERCIONES) -> list[tuple[str, str, bool]]:
    """Orden para insertar una por una (de derecha a izquierda; en la misma columna, la última de la lista primero)
    y que al final queden como dice la lista."""
    return [x for _, x in sorted(enumerate(inserciones), key=lambda kx: (-COLUMNAS.index(kx[1][0]), -kx[0]))]


def indice_insertada(titulo: str) -> int:
    """Índice (base 0) de una columna insertada en la pestaña del día."""
    k = next(n for n, (_, t, _) in enumerate(INSERCIONES) if t == titulo)
    col = INSERCIONES[k][0]
    antes = sum(1 for n, (c, _, _) in enumerate(INSERCIONES)
                if COLUMNAS.index(c) < COLUMNAS.index(col) or (c == col and n < k))
    return COLUMNAS.index(col) + antes


def letra_insertada(titulo: str) -> str:
    return get_column_letter(indice_insertada(titulo) + 1)


def insertar(fila: list, valores: list) -> list:
    """Fila en coordenadas de Bere -> fila de la pestaña del día (con las columnas insertadas)."""
    fila = list(fila) + [""] * max(0, len(COLUMNAS) - len(fila))
    valor_de = {t: v for (_, t, _), v in zip(INSERCIONES, valores)}
    for col, t, _ in orden_de_insercion():
        i = COLUMNAS.index(col)
        fila = fila[:i] + [valor_de[t]] + fila[i:]
    return fila


L_ESTADO, L_ALERTA, L_OBS_MOTOR, L_OBS_BERE = (letra_insertada(catalogo.TITULO), letra_insertada("ALERTA SISTEMAS"),
                                               en_auto("AC"), letra_insertada("OBSERVACIONES BERE"))


def etiqueta_bere(etiqueta) -> str:
    return str(etiqueta)


def _mayus(t: str) -> str:
    """Como escribe Bere: mayúsculas sin acentos."""
    t = unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", t).strip().upper()


def nota_bere(r: Resultado, hoy: date | None = None) -> str:
    """OBSERVACIONES MOTOR (AC) al estilo de Bere: corta, con la razón y la fecha de revisión."""
    if r.calculo:   # se respetó una decisión manual de Bere: se dice, junto con lo que calculó el motor
        t = f"DECISION MANUAL DE BERE ({r.etiqueta}), SE RESPETA/ EL MOTOR DIRIA: {_nota(r.calculo)}"
    else:
        t = _nota(r)
        aviso = advertencia(r)
        if aviso:   # 26-nov: la etiqueta está decidida pero hay algo que confirmar; antes no se veía en la hoja
            t += f" // VERIFICAR: {aviso}"
    return f"{_mayus(t)} // REVISADO EL {(hoy or date.today()):%d-%m-%Y} (MOTOR)"


def advertencia(r: Resultado) -> str:
    """Lo que el motor no pudo confirmar en un lote que SÍ etiquetó (segundo proceso, sin estado de cuenta, etc.).
    En REVISAR ya va en la nota; si se respetó la decisión de Bere, manda la suya."""
    if r.etiqueta == Etiqueta.REVISAR or r.calculo:
        return ""
    return r.revisar


def _nota(r: Resultado) -> str:
    from ..reglas.base import pesos
    e, et = r.expediente, r.etiqueta
    ventas = e.tipo_dispersion == "VENTAS"
    decide = next((h for h in r.hallazgos if h.etiqueta == et), None)
    motivo = decide.motivo if decide else ""
    if et == Etiqueta.YA_DISPERSADO:
        t = "YA NO APARECE EN EL PANEL DE DISPERSION (YA SE DISPERSO)"
    elif et == Etiqueta.REVISADO_SIN_DISPERSAR:
        t = (("1ER COMISION EN PROCESO DE PAGO/ HAY DISPONIBLE PARA DISPERSAR " if ventas else "TODO OK PARA DISPERSAR ")
             + pesos(e.por_dispersar))
    elif et == Etiqueta.SIN_SALDO and ventas:
        t = "1ER COMISION EN PROCESO DE PAGO/ SIN SALDO PARA DISPERSAR"
        if "EL CRM OFRECE" in motivo:   # reubicadas (26-nov): el CRM no resta lo pagado en el lote viejo
            t += "/ " + motivo[motivo.index("EL CRM OFRECE"):]
    elif et == Etiqueta.SIN_SALDO:
        t = "SIN SALDO UPGRADE PARA DISPERSAR"
        m = re.search(r"no alcanza a cubrir el (.+?): .*faltan (\$[\d,.]+)", motivo)
        if m:
            t += f"/ NO CUBRE EL {m.group(1)}, FALTAN {m.group(2)}"
        elif "DESCUADRE" in motivo:   # EVEH-035: lo dispersado supera lo aportado (TI, ticket 159332)
            t += "/ " + motivo.split(": ", 1)[1]
        elif "folio" in motivo:
            t += "/ EL DINERO DE LA CUENTA NUEVA SALE DEL FOLIO DEL TRASPASO"
        if e.en_espera and any("UPGRADE RECIENTE" in (h.motivo or "") for h in r.hallazgos):
            t += (f"/ UPGRADE RECIENTE (ESTATUS {e.estatus_contratacion}): AUN NO PASA A JURIDICO NI ESTA EN EL "
                  "REPORTE DE VENTAS, COMISIONISTAS Y 1ER COMISION SE VALIDAN CUANDO AVANCE")
        a = e.absorbido_traspaso
        if a and a[2] > 1:
            from ..reglas.saldo import fechas_traspaso
            t += f"/ {pesos(a[2])} ABSORBIDOS POR EL TRASPASO INTERNO{fechas_traspaso(e).replace(';', '')}"
    elif et in (Etiqueta.SEGUNDA_MENSUALIDAD, Etiqueta.TERCERA_MENSUALIDAD):
        n = "2DA" if et == Etiqueta.SEGUNDA_MENSUALIDAD else "3RA"
        m = re.search(r"faltan (\$[\d,.]+)", motivo)
        t = (f"{n} MENSUALIDAD INCOMPLETA, FALTAN {m.group(1)}" if m else
             f"PAGO DE COMISION HASTA {n} MENSUALIDAD DEL CLIENTE/ NINGUN PAGO APLICADO AL PLAN NUEVO")
    elif et == Etiqueta.REVISAR:
        # La razón que DECIDIÓ el REVISAR (no el primer aviso de la lista, LAMH-098).
        razon = decide.revisar if decide and decide.revisar else (r.revisar.split(";")[0] if r.revisar else "")
        # Hasta ~3 renglones completos: la explicación es lo que le ahorra a Bere ir a buscar (LAMH-098: contratos -C1/-C2).
        t = "REVISAR: " + (razon.split(":")[0] if len(razon) > 320 else razon or "el motor no pudo decidir")
    elif motivo.startswith("PANEL SIN COMISION REGISTRADA"):
        t = motivo   # VENTAS "liquidada" sin estarlo: la nota lleva cuánto falta y cuánto hay
    else:
        t = motivo.split(";")[0] if motivo else str(et)
        if et == Etiqueta.MODIFICACION_CONTRALORIA:
            # Bere escribe todo lo que tiene el lote, no solo lo que decide la etiqueta (ALMH-029, 24-nov:
            # «SUB CORRECTO: … / NO SE ALCANZA A LIQUIDAR LA COMISIÓN, SE DEBE SUBIR TICKET…»).
            otros = ["SIN SALDO UPGRADE PARA DISPERSAR" if h.etiqueta == Etiqueta.SIN_SALDO else h.motivo.split(" (")[0]
                     for h in r.hallazgos if h.etiqueta and h.etiqueta != et and h.motivo]
            otros = list(dict.fromkeys(otros))
            t += "".join(f"/ {o}" for o in otros)
    return t


_FECHAS = {"X", "AE", "AF", "AJ", "AL", "AS"}


def esqueleto(e: Expediente) -> dict[str, object]:
    """Columnas A–AA desde el panel del CRM (mismo formato que la bitácora de Bere)."""
    p = e.panel or {}
    if not p:
        return {}
    reub = str(p.get("nombreLoteReub") or p.get("nombreLote") or "")
    destino = reub.split("<")[0].strip()
    origen = reub.split("(")[-1].split(")")[0] if "(" in reub else ""
    estatus = "Contratado" if str(p.get("idStatusContratacion")) == "15" else str(p.get("idStatusContratacion") or "")
    pct = p.get("tblPorcentajeComision")
    return {
        "A": p.get("nombreResidencial"), "B": p.get("nombreCondominio"),
        "C": f"{destino} ({origen})" if origen else destino,
        "D": f"{p.get('idLote')}-{p.get('id_cliente')}", "E": p.get("idLote"), "F": p.get("nombreCliente"),
        "G": p.get("id_cliente"), "H": p.get("tipo_venta"), "I": "Compartida" if p.get("compartida") else "Individual",
        "J": p.get("asesor"), "K": p.get("coordinador"), "L": p.get("gerente"), "M": p.get("subdirector"), "N": p.get("regional"),
        "O": f"{estatus}{p.get('tipoProceso')} ( {p.get('tipoContrato')} )", "P": p.get("tipoContrato"),
        # Q: el panel agrega la etiqueta «Casa sin liquidar» cuando el lote tiene esquema de crédito de casas (2)
        # (comprobado 24-nov: 13 de 14 en la pestaña de Bere).
        "Q": (p.get("plan_descripcion") or "") + ("Casa sin liquidar" if str(p.get("esquemaCreditoCasas")) == "2" else "")
             if p.get("plan_descripcion") is not None else None,
        "R": p.get("totalNeto2"),
        # Redondeo como lo muestra el panel: sin ruido de punto flotante (0.07200000000000001, -9e-13).
        "S": round(pct / 100, 6) if isinstance(pct, (int, float)) and pct else "SIN ESPECIFICAR",
        "T": _pesos(p.get("tblComisionTotal")), "U": _pesos(p.get("tblComisionAbonada")),
        "V": _pesos(p.get("tblComisionPendiente")),
        # W: el panel lo calcula con datos que la descarga no trae (EEC / VENTAS / Recisión Nueva Venta).
        # Se hereda de la bitácora de Bere; solo para lotes nuevos se pone el valor más común.
        "W": e.bere.get("W") or ("DISPERSIÓN EEC" + ("CRM MADERAS FLEX" if p.get("enMaderasFlex") else "")),
        "X": formula_fecha(a_fecha(p.get("fecha_sistema"))) or p.get("fecha_sistema"), "Y": p.get("nombreMensualidad"),
        # AA: en la bitácora es un BUSCARV contra el listado Flex (#N/D = no está). Se hereda; si es nuevo, se deduce.
        "AA": e.bere.get("AA") or ("FLEX" if p.get("enMaderasFlex") else "#N/D"),
    }


def _pesos(v):
    """Montos del panel a 2 decimales (el panel los suma en flotante: 5504.549999… → 5504.55; -9e-13 → 0)."""
    if isinstance(v, (int, float)):
        r = round(float(v), 2)
        return 0.0 if r == 0 else r
    return v


def _celda(col: str, valor) -> object:
    if valor is None:
        return ""
    if col in _FECHAS and isinstance(valor, (int, float)):
        f = a_fecha(valor)
        return f.strftime("%Y-%m-%d") if f else valor
    return valor


FILA_ENCABEZADO = 8   # como en la bitácora de Bere: filas 1–7 indicaciones/leyenda, 8 encabezados
FILA_DATOS = 9


def primera_comision(e: Expediente) -> dict:
    """Columnas de 1ª comisión de terrenos (AM–AR de Bere), solo en dispersiones VENTAS (23-nov):
    AM pendiente SI/NO · AN precio origen · AO total = % del plan × precio origen · AP pagada · AQ pendiente ·
    AR aportado en Neodata (hoy). Pagada = la que tenía Bere; si no tiene, total − lo que el CRM dice que falta a
    los comisionistas (solo si el panel tiene la comisión registrada).
    En Upgrade (EEC): "UPGRADE" y la comisión Upgrade de la ventana (ver abajo)."""
    from ..fuentes.base import num
    v = e.ventana
    if e.tipo_dispersion == "EEC" and v and e.comisionistas:
        # Upgrade: Bere pone "UPGRADE" y la comisión Upgrade que muestra la ventana (plan 0.6%, 1%, 1.2%, 5.5% o 6%),
        # con el precio del lote nuevo (ALMH-029 y EVEH-035 cuadran). Sin comisión registrada, se queda lo de Bere.
        tot = round(sum(c.total for c in e.comisionistas), 2)
        if tot <= 1:
            return {}
        return {"AM": "UPGRADE", "AN": num((e.panel or {}).get("totalNeto2")) or None, "AO": tot,
                "AP": round(sum(c.abonado for c in e.comisionistas), 2), "AQ": round(sum(c.pendiente for c in e.comisionistas), 2),
                "AR": v.aportado}
    if e.tipo_dispersion != "VENTAS" or not v or not v.con_totales or not e.precio_origen or not v.plan_pct:
        return {}
    total = round(e.precio_origen * v.plan_pct / 100, 2)
    # PAGADA: la de Bere si ya la tiene (el "falta" del CRM no se calcula igual que su pendiente: en 15 de 40 lotes
    # no cuadra y a veces es MAYOR). Si no la tiene, total − lo que el CRM dice que falta (solo con comisión registrada).
    pagada = num(e.bere.get("AP"))
    if not pagada:
        if e.primera_comision_liquidada:      # panel sin comisión registrada: no hay "falta" confiable
            return {"AN": e.precio_origen, "AO": total, "AR": v.aportado}
        pagada = round(total - sum(c.pendiente for c in e.comisionistas), 2)
    pendiente = round(total - pagada, 2)
    return {"AM": "SI" if pendiente > 1 else "NO", "AN": e.precio_origen, "AO": total, "AP": pagada,
            "AQ": pendiente, "AR": v.aportado}


def _valores(r: Resultado, i: int, col_as: str) -> dict:
    """Columnas A–AT (coordenadas de Bere) de un lote. `col_as` = letra donde quedó AS (para la fórmula de AT)."""
    e = r.expediente
    fila = {**{k: v for k, v in e.bere.items() if not k.startswith("_")}, **esqueleto(e)}
    fila["Z"] = formula_fecha(e.fecha_juridico, con_hora=True) or "SIN FECHA"
    fila["AT"] = f"=NETWORKDAYS({col_as}{FILA_DATOS + i},TODAY())"
    fila.update(primera_comision(e))
    fila[COL_COMENTARIO] = etiqueta_bere(r.etiqueta)
    return fila


def tabla(resultados: list[Resultado], encabezado_bere: dict[str, str]) -> list[list]:
    """Libro de PRUEBA. Primera fila = encabezados; después, un renglón por lote (va desde FILA_DATOS en el Sheet).
    Ya viene con las columnas insertadas (ESTADO, ALERTA SISTEMAS y OBSERVACIONES BERE)."""
    titulos = [TITULO_AC if c == COL_OBSERVACIONES else encabezado_bere.get(c, c) for c in COLUMNAS]
    filas = [insertar(titulos, [t for _, t, _ in INSERCIONES]) + [TITULO_FOTO]]
    for i, r in enumerate(resultados):
        fila = _valores(r, i, en_auto("AS"))
        fila[COL_OBSERVACIONES] = nota_bere(r)
        filas.append(insertar([_celda(c, fila.get(c)) for c in COLUMNAS],
                              [catalogo.formula_estado(FILA_DATOS + i, COL_COMENTARIO), " · ".join(alertas(r)),
                               str(r.expediente.bere.get(COL_OBSERVACIONES) or "")])
                     + [texto_foto(etiqueta_bere(r.etiqueta), r.calculo is not None)])
    return filas


def a_renglon(fila: list, n: int) -> list:
    """Una fila de `tabla` puesta en el renglón `n` del Sheet: sus fórmulas (ESTADO y DÍAS EN EL PANEL) apuntan a su
    propio renglón. Para los lotes nuevos que se agregan al final al ACTUALIZAR la hoja del día (3-dic)."""
    from openpyxl.utils import column_index_from_string
    f = list(fila)
    f[indice_insertada(catalogo.TITULO)] = catalogo.formula_estado(n, COL_COMENTARIO)
    f[column_index_from_string(en_auto("AT")) - 1] = f"=NETWORKDAYS({en_auto('AS')}{n},TODAY())"
    return f


def escritos(resultados: list[Resultado]) -> dict[str, dict]:
    """Lo que el motor escribe en COMENTARIO de cada lote. Al día siguiente, si Bere lo cambió, es decisión suya y se
    respeta (motor.evaluar); `fijado` = ya era decisión suya (se sigue respetando mientras no la cambie)."""
    return {r.expediente.id_lote: {"etiqueta": etiqueta_bere(r.etiqueta), "motor": str((r.calculo or r).etiqueta),
                                   "fijado": r.calculo is not None} for r in resultados}
