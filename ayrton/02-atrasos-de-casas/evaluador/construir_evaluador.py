"""Construye el Evaluador rediseñado en el Sheet de justificaciones (OM-02).

Crea dos pestañas nuevas y NO borra nada:
  - «Evaluador (nuevo)»: tabla acumulada, una fila por lote y área. Columnas en el orden del trabajo, Estado y
    Siguiente paso, KPI arriba, grupos plegables, vistas filtradas. Cada columna calculada es UNA fórmula en el
    encabezado (VSTACK + MAP), así los renglones que agregue la micro página funcionan sin copiar fórmulas.
  - «Ficha del lote»: un lote a la vez, en bloques, con el dictamen explicado. Solo lectura.
Migra los lotes de «Evaluador por lote».

Uso (Python del motor de Upgrade):
  python -I construir_evaluador.py            # construye
  python -I construir_evaluador.py --limpiar  # (después de validarlo) borra lo viejo y renombra
"""
from __future__ import annotations

import argparse
import sys

import gspread
from google.oauth2.credentials import Credentials

# Por defecto todo apunta al de PRUEBAS (copia del 01/12/2026). El REAL es el original OM-02 del compañero.
HOJA_ID = "1RcXHN-IVZdDN_N-lpIEEMmPGmLKeFp3HEhU7JtfE_B4"
REAL_ID = "1Cbyi92HjkVEB6rnvnrKXr-hU9PzY5CdYM6cnwVOV9sA"
TOKEN = r"C:\Users\Ciudad Maderas\.gcp\token_escritura_bitacora.json"
# La pestaña de trabajo se llama «Seguimiento de atrasos» desde el 07/12/2026 (antes «Evaluador (nuevo)»).
EV, FICHA, VIEJA = "Seguimiento de atrasos", "Ficha del lote", "Evaluador por lote"
F1, FN = 7, 1000                       # datos: renglones 7 a 1000
NCOL = 62                              # A..BJ
VERSION = "2026-12-07"                 # en la última celda del renglón 1; reconstruir.py la compara

# ── colores ────────────────────────────────────────────────────────────────────────────────────────
def rgb(h):
    h = h.lstrip("#")
    return {"red": int(h[0:2], 16) / 255, "green": int(h[2:4], 16) / 255, "blue": int(h[4:6], 16) / 255}
NAVY, ORO, PIZARRA, BLANCO = rgb("011E36"), rgb("AD9E6E"), rgb("3A4A5A"), rgb("FFFFFF")
GRIS_CALC, TEXTO, GRIS_TXT, APAGADO = rgb("ECEEF0"), rgb("1F2A33"), rgb("62676A"), rgb("D5D8DB")
CREMA = rgb("F4F2EC")

def col(i):  # 0 → A
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s

# ── columnas (orden del trabajo) ───────────────────────────────────────────────────────────────────
# (encabezado, ancho, tipo) tipo: c = captura, m = micro página (o a mano en incidencias), f = fórmula, s = script
COLS = [
    ("Semana", 85, "m"), ("Área", 110, "m"), ("Lote", 150, "m"), ("Estado", 140, "f"), ("Siguiente paso", 250, "f"),
    ("Sub-etapa", 140, "f"), ("Resolución", 190, "f"), ("Alerta", 110, "f"),
    ("Tipo", 80, "m"), ("Estatus CRM", 170, "m"), ("Días de atraso", 70, "m"), ("Entrada al estatus", 85, "m"),
    ("Topográfico", 80, "m"), ("Contrato", 95, "m"), ("Rebotes", 150, "m"), ("Último movimiento", 220, "m"),
    ("Ejecutivo del lote (CRM)", 190, "m"), ("Línea de negocio", 120, "m"), ("ID lote", 70, "m"), ("ID proceso", 75, "m"),
    ("Fecha de notificación", 95, "c"), ("Fecha límite (48 h)", 95, "f"),
    ("¿Respondió con justificación?", 105, "c"), ("Fecha de respuesta", 95, "c"), ("Código de motivo", 75, "c"),
    ("Motivo", 190, "f"), ("¿Adjuntó la evidencia mínima?", 85, "c"), ("Liga a la evidencia", 140, "c"),
    ("Días cubiertos por la evidencia", 85, "c"),
    ("Resultado del catálogo", 105, "f"), ("Dictamen sugerido", 190, "f"),
    ("Decisión de la analista", 150, "c"), ("Razón de la decisión", 240, "c"), ("Autorizó", 150, "c"), ("Dictamen", 190, "f"),
    ("Cobrado antes del Evaluador (días)", 95, "c"),
    ("Días de semanas anteriores", 100, "f"), ("Días nuevos", 80, "f"), ("Días a multar", 80, "f"),
    ("Personas multadas", 80, "f"), ("Multa total", 95, "f"),
    ("Director", 180, "f"), ("Multa director", 85, "f"), ("Subdirector", 180, "f"), ("Multa subdirector", 85, "f"),
    ("Gerente", 180, "f"), ("Multa gerente", 85, "f"), ("Coordinador", 180, "f"), ("Multa coordinador", 85, "f"),
    ("Ejecutivo", 180, "f"), ("Multa ejecutivo", 85, "f"),
    ("Director corregido", 170, "c"), ("Subdirector corregido", 170, "c"), ("Gerente corregido", 170, "c"),
    ("Coordinador corregido", 170, "c"), ("Ejecutivo corregido", 170, "c"), ("Razón de la corrección", 240, "c"),
    ("Enviar a CH", 70, "c"), ("Estatus CH", 120, "s"), ("Observaciones", 320, "c"),
    ("Movimientos del lote (detalle)", 300, "m"), ("Comentario completo del último movimiento", 300, "m"),
]
assert len(COLS) == NCOL
C = {n: col(i) for i, (n, _, _) in enumerate(COLS)}          # nombre → letra
I = {n: i for i, (n, _, _) in enumerate(COLS)}               # nombre → índice
# Bandas del renglón 5: (título, primera columna, color). Cada banda llega hasta la siguiente.
_BANDAS = [("LOTE", "Semana", NAVY), ("SEGUIMIENTO", "Sub-etapa", ORO), ("QUÉ PASÓ  (lo llena la micro página)", "Tipo", PIZARRA),
           ("NOTIFICACIÓN", "Fecha de notificación", NAVY), ("RESPUESTA DEL ÁREA", "¿Respondió con justificación?", ORO),
           ("SUGERENCIA Y DECISIÓN DE LA ANALISTA", "Resultado del catálogo", PIZARRA),
           ("MULTA", "Personas multadas", NAVY), ("CORRECCIÓN DE RESPONSABLES", "Director corregido", PIZARRA),
           ("CAPITAL HUMANO", "Enviar a CH", ORO),
           ("DETALLE PARA LA FICHA", "Movimientos del lote (detalle)", PIZARRA)]
SECCIONES = [(t, I[c], I[_BANDAS[k + 1][1]] if k + 1 < len(_BANDAS) else NCOL, color)
             for k, (t, c, color) in enumerate(_BANDAS)]

def r(n):                                   # rango abierto de una columna: "C7:C"
    return f"{C[n]}{F1}:{C[n]}"

INH = "'Inhábiles'!$A$4:$A$120"
LIN = "'Línea por área'"
TAR = "Tarifas!$C$7:$C$16;Tarifas!$A$7:$A$16;{lin};Tarifas!$B$7:$B$16;\"{p}\""

def vs(titulo, cuerpo):
    return f'=VSTACK("{titulo}";{cuerpo})'

PUESTOS = ["Director", "Subdirector", "Gerente", "Coordinador", "Ejecutivo"]
DEPTOS = "Deptos CH"
# Quién puede escribir en las columnas con fórmula (protección estricta): la cuenta de la micro página. El dueño del
# Sheet y quien corre el script siempre pueden.
EDITORES = ["auxiliar6datos.ci@ciudadmaderas.com"]
F = {}
F["Fecha límite (48 h)"] = vs("Fecha límite (48 h)", f'MAP({r("Fecha de notificación")};LAMBDA(notif;IF(notif="";"";WORKDAY(notif;2;{INH}))))')
J = r("¿Respondió con justificación?")
F["Motivo"] = vs("Motivo", f'MAP({J};{r("Código de motivo")};LAMBDA(j;c;IF(OR(j<>"Sí";c="");"";'
                            f'IFERROR(VLOOKUP(c;\'Catálogo\'!$A$7:$I$17;2;FALSE);"Código no válido"))))')
F["Resultado del catálogo"] = vs("Resultado del catálogo", f'MAP({J};{r("Código de motivo")};LAMBDA(j;c;IF(OR(j<>"Sí";c="");"";'
                                                         f'IFERROR(VLOOKUP(c;\'Catálogo\'!$A$7:$I$17;5;FALSE);""))))')
F["Dictamen sugerido"] = vs("Dictamen sugerido", (
    f'MAP({r("Fecha de notificación")};{J};{r("Fecha de respuesta")};{r("Código de motivo")};'
    f'{r("¿Adjuntó la evidencia mínima?")};{r("Resultado del catálogo")};{r("Fecha límite (48 h)")};'
    'LAMBDA(notif;j;f;c;e;res;lim;IF(notif="";"";LET(plazo;IF(f="";IF(TODAY()<=lim;"En espera";"Sin respuesta");'
    'IF(f<=lim;"En plazo";"Fuera de plazo"));'
    'IF(AND(j="Sí";c="J-05";e="Sí");"Condonada por DG";IF(j="No";"Aplica multa (sin justificación)";'
    'IF(j="";IF(plazo="En espera";"Esperar respuesta";"Aplica multa (sin respuesta)");'
    'IF(f="";"Revisar: capturar fecha de respuesta";IF(plazo="Fuera de plazo";"Aplica multa (fuera de plazo)";'
    'IF(c="";"Revisar: falta código de motivo";IF(e<>"Sí";"Aplica multa (sin evidencia)";'
    'IF(res="Procede";"Se condona";IF(res="Procede parcial";"Aplica parcial";'
    'IF(res="Escalar";"Escalar a Subdirección";"Aplica multa (motivo no válido)"))))))))))))))'))
DETENER = "Detener: lo reviso"
DECISIONES = ["Se multa todo", "Se multa una parte", "Se justifica, no se multa", "Lo decide la Subdirección", DETENER]
# El MOTOR decide (04/12/2026, como la Bitácora Upgrade): sin decisión de la analista, el dictamen = la sugerencia,
# salvo lo que el motor no puede resolver (falta un dato, parcial sin días cubiertos) → «Por decidir». Si la analista
# escribe una decisión, manda la suya (y pide razón). «Detener: lo reviso» frena el lote en «En respuesta».
F["Dictamen"] = vs("Dictamen", (
    f'MAP({r("Fecha de notificación")};{r("Dictamen sugerido")};{r("Decisión de la analista")};'
    f'{r("Días cubiertos por la evidencia")};'
    'LAMBDA(notif;sg;x;cub;IF(notif="";"";IF(x="";'
    'IFS(sg="Esperar respuesta";sg;LEFT(sg;12)="Aplica multa";sg;ISNUMBER(SEARCH("ondona";sg));sg;'
    'sg="Aplica parcial";IF(cub="";"Por decidir";sg);sg="Escalar a Subdirección";sg;TRUE;"Por decidir");'
    f'IF(x="{DETENER}";"Por decidir";'
    'IFS(x="Se multa todo";IF(LEFT(sg;12)="Aplica multa";sg;"Aplica multa (decisión de la analista)");'
    'x="Se multa una parte";"Aplica parcial";'
    'x="Se justifica, no se multa";IF(ISNUMBER(SEARCH("ondona";sg));sg;"Se condona (decisión de la analista)");'
    'x="Lo decide la Subdirección";"Escalar a Subdirección";TRUE;"Por decidir"))))))'))
# Días de semanas anteriores: el máximo de «Días de atraso» de semanas anteriores del MISMO tramo (lote + estatus +
# entrada al estatus), sin importar su decisión, y lo cobrado antes del Evaluador. Así solo se decide lo nuevo.
# También cuenta lo que Silvia reportó antes del sistema (pestaña «Histórico previo», ver cargar_historico.py).
HISTORICO = "Histórico previo"
HIST_ENC = ["Semana", "Área", "Lote", "Estatus CRM", "Entrada al estatus", "Días reportados", "Monto reportado",
            "Cobrado en CH", "Fuente"]
_H = lambda letra: f"'{HISTORICO}'!${letra}$4:${letra}"
F["Días de semanas anteriores"] = vs("Días de semanas anteriores", (
    f'MAP({r("Lote")};{r("Estatus CRM")};{r("Entrada al estatus")};{r("Semana")};{r("Tipo")};'
    f'{r("Cobrado antes del Evaluador (días)")};'
    'LAMBDA(l;g;i;s;tp;ant;IF(l="";"";IF(OR(tp="Incidencia";s="");N(ant);'
    f'MAX(N(ant);IFERROR(MAXIFS({r("Días de atraso")};{r("Lote")};l;{r("Estatus CRM")};g;{r("Entrada al estatus")};i;'
    f'{r("Semana")};"<"&s);0);'
    f'IF(i="";0;IFERROR(MAXIFS({_H("F")};{_H("C")};l;{_H("D")};g;{_H("E")};i;{_H("A")};"<"&s);0)))))))'))
F["Días nuevos"] = vs("Días nuevos", (
    f'MAP({r("Lote")};{r("Días de atraso")};{r("Días de semanas anteriores")};'
    'LAMBDA(l;h;ya;IF(l="";"";MAX(0;N(h)-N(ya)))))'))
F["Días a multar"] = vs("Días a multar", (
    f'MAP({r("Dictamen")};{r("Días nuevos")};{r("Días cubiertos por la evidencia")};'
    'LAMBDA(d;dn;cub;IF(OR(d="";d="Esperar respuesta";d="Por decidir";d="Escalar a Subdirección";LEFT(d;7)="Revisar");"";'
    'IF(ISNUMBER(SEARCH("ondona";d));0;IF(d="Aplica parcial";MAX(0;N(dn)-N(cub));N(dn))))))'))
# Responsables: el «corregido» (lo captura la analista, lote por lote, con su razón) manda sobre el del CRM o el de
# «Línea por área». Así la corrección llega sola al correo, a las multas y a DESCUENTOS CH (03/12/2026).
CORREGIDO = {p: p + " corregido" for p in PUESTOS}
for p in PUESTOS:
    busca = (f'IFERROR(INDEX(FILTER({LIN}!$C$4:$C$60;{LIN}!$A$4:$A$60=a;{LIN}!$B$4:$B$60="{p}");1);"")')
    if p == "Ejecutivo":
        F[p] = vs(p, f'MAP({r("Lote")};{r("Área")};{r("Ejecutivo del lote (CRM)")};{r(CORREGIDO[p])};'
                     f'LAMBDA(l;a;ej;cx;IF(l="";"";IF(cx<>"";cx;IF(ej<>"";ej;{busca})))))')
    else:
        F[p] = vs(p, f'MAP({r("Lote")};{r("Área")};{r(CORREGIDO[p])};LAMBDA(l;a;cx;IF(l="";"";IF(cx<>"";cx;{busca}))))')
    solo_da = 'LEFT(k;4)="Obra"' if p != "Director" else 'FALSE'
    t = "SUMIFS(" + TAR.format(lin="lin", p=p) + ")"
    F["Multa " + p.lower()] = vs("Multa " + p.lower(), (
        f'MAP({r(p)};{r("Días a multar")};{r("Línea de negocio")};{r("Contrato")};'
        f'LAMBDA(nm;d;lin;k;IF(OR(nm="";d="";{solo_da});"";LET(t;{t};IF(t=0;"Sin tarifa";d*t)))))'))
mult = ";".join(r("Multa " + p.lower()) for p in PUESTOS)
F["Personas multadas"] = vs("Personas multadas", (
    f'MAP({mult};LAMBDA(a;b;c;d;e;IF(AND(a="";b="";c="";d="";e="");"";'
    '(N(a)>0)+(N(b)>0)+(N(c)>0)+(N(d)>0)+(N(e)>0))))'))
F["Multa total"] = vs("Multa total", (
    f'MAP({mult};LAMBDA(a;b;c;d;e;IF(AND(a="";b="";c="";d="";e="");"";'
    'IF(OR(a="Sin tarifa";b="Sin tarifa";c="Sin tarifa";d="Sin tarifa";e="Sin tarifa");"Sin tarifa";'
    'N(a)+N(b)+N(c)+N(d)+N(e)))))'))
# Estado = la ETAPA (4 valores). Cómo terminó va en «Resolución»; el detalle de la etapa en «Sub-etapa».
F["Estado"] = vs("Estado", (
    f'MAP({r("Lote")};{r("Días nuevos")};{r("Fecha de notificación")};{r("Dictamen")};{r("Multa total")};{r("Estatus CH")};'
    'LAMBDA(l;dn;notif;d;m;ch;IF(l="";"";IF(N(dn)=0;"Cerrado";IF(notif="";"Por notificar";'
    'IF(OR(d="Esperar respuesta";d="Por decidir";d="Escalar a Subdirección";LEFT(d;7)="Revisar");"En respuesta";'
    'IF(m="Sin tarifa";"Por registrar en CH";IF(OR(ISNUMBER(SEARCH("ondona";d));N(m)=0);"Cerrado";'
    'IF(ch<>"";"Cerrado";"Por registrar en CH")))))))))'))
F["Sub-etapa"] = vs("Sub-etapa", (
    f'MAP({r("Estado")};{r("Dictamen")};{r("Dictamen sugerido")};{r("Fecha límite (48 h)")};'
    f'{r("Decisión de la analista")};{r("Días cubiertos por la evidencia")};'
    f'LAMBDA(e;d;sg;lim;x;cub;IF(e="En respuesta";IF(x="{DETENER}";"Detenido por ti";IF(d="Escalar a Subdirección";"Con Subdirección";'
    'IF(LEFT(sg;7)="Revisar";"Faltan datos";IF(d="Esperar respuesta";IF(lim<=TODAY();"Vence hoy";"En plazo");'
    'IF(AND(sg="Aplica parcial";cub="");"Faltan días cubiertos";'
    'IF(sg="Aplica multa (sin respuesta)";"Venció sin respuesta";"Respondió"))))));'
    'IF(e="Por registrar en CH";"Lista";""))))'))
F["Resolución"] = vs("Resolución", (
    f'MAP({r("Estado")};{r("Días nuevos")};{r("Dictamen")};{r("Estatus CH")};'
    'LAMBDA(e;dn;d;ch;IF(e<>"Cerrado";"";IF(N(dn)=0;"Sin días nuevos";IF(ch<>"";"Multa registrada · "&ch;'
    'IF(d="Condonada por DG";"Condonado por DG";IF(ISNUMBER(SEARCH("ondona";d));"Justificado";"Sin multa")))))))'))
_DIFIERE = ('NOT(OR(AND(x="Se multa todo";LEFT(sg;12)="Aplica multa");AND(x="Se multa una parte";sg="Aplica parcial");'
            'AND(x="Se justifica, no se multa";ISNUMBER(SEARCH("ondona";sg)));AND(x="Lo decide la Subdirección";sg="Escalar a Subdirección")))')
F["Alerta"] = vs("Alerta", (
    f'MAP({r("Lote")};{r("Multa total")};{r("Decisión de la analista")};{r("Dictamen sugerido")};{r("Razón de la decisión")};'
    f'{r(CORREGIDO["Director"])};{r(CORREGIDO["Subdirector"])};{r(CORREGIDO["Gerente"])};{r(CORREGIDO["Coordinador"])};{r(CORREGIDO["Ejecutivo"])};{r("Razón de la corrección")};'
    'LAMBDA(l;m;x;sg;rz;ka;kb;kc;kd;ke;rzc;IF(l="";"";IF(m="Sin tarifa";"Falta tarifa";IF(AND(x<>"";rz="");"Falta la razón";'
    'IF(AND(ka&kb&kc&kd&ke<>"";rzc="");"Falta la razón de la corrección";""))))))'))
F["Siguiente paso"] = vs("Siguiente paso", (
    f'MAP({r("Estado")};{r("Sub-etapa")};{r("Fecha límite (48 h)")};{r("Alerta")};'
    'LAMBDA(e;se;lim;al;IF(e="";"";IFS(e="Por notificar";"Mandar el correo al área y marcar «Ya lo envié»";'
    'e="En respuesta";IFS(se="En plazo";"Esperar hasta el "&TEXT(lim;"dd/mm")&" o capturar su respuesta";'
    'se="Vence hoy";"Vence hoy: revisar si respondió";se="Faltan datos";"Completar la respuesta del área y decidir";'
    'se="Con Subdirección";"Capturar la decisión de la Subdirección";se="Faltan días cubiertos";"Capturar los días que cubre la evidencia";'
    'se="Detenido por ti";"Decidir (lo detuviste)";TRUE;"Decidir: se multa o se justifica");'
    'e="Por registrar en CH";IFS(al="Falta tarifa";"Agregar la tarifa en la pestaña Tarifas";al="Falta la razón";"Anotar la razón de la decisión";'
    'al="Falta la razón de la corrección";"Anotar la razón de la corrección";TRUE;"Mandar a CH (menú Atrasos)");'
    'TRUE;"—"))))'))
for n, _, t in COLS:
    assert (t == "f") == (n in F), n

ESTADOS = [  # (texto, fondo, color de texto)
    ("Por notificar", "E3E5E8", "3A4A5A"), ("En respuesta", "DCE8F7", "1B4F8A"),
    ("Por registrar en CH", "D4EDDA", "1E5E2E"), ("Cerrado", "F1F2F3", "8A8F93"),
]
SUBETAPAS = [("En plazo", "E4EEF5", "3E6A8C"), ("Vence hoy", "F8D7DA", "8A1C24"), ("Respondió", "FFF1CC", "7A5600"),
             ("Venció sin respuesta", "F8D7DA", "8A1C24"), ("Faltan datos", "FFF1CC", "7A5600"),
             ("Con Subdirección", "EADFF5", "5B3A87"), ("Lista", "D4EDDA", "1E5E2E"),
             ("Faltan días cubiertos", "FFF1CC", "7A5600"), ("Detenido por ti", "D7F0EE", "1E6B64")]

def reglas_dictamen(cf):
    """Colores del dictamen sugerido y del final (mismas reglas)."""
    reqs = []
    for n in ("Dictamen sugerido", "Dictamen"):
        D = f"${C[n]}{F1}"
        reqs += [cf(n, n, f'=LEFT({D};12)="Aplica multa"', "F8D7DA", "8A1C24"),
                 cf(n, n, f'={D}="Aplica parcial"', "FFF1CC", "7A5600"),
                 cf(n, n, f'=ISNUMBER(SEARCH("ondona";{D}))', "D4EDDA", "1E5E2E"),
                 cf(n, n, f'={D}="Escalar a Subdirección"', "EADFF5", "5B3A87"),
                 cf(n, n, f'=OR(LEFT({D};7)="Revisar";{D}="Por decidir")', "FFF1CC", "7A5600")]
    return reqs


def indicadores(sem):
    """Los 5 indicadores de arriba (renglones 2 y 3). sem = criterio de semana para COUNTIFS."""
    return [("Por notificar", f'=COUNTIFS({r("Estado")};"Por notificar";{r("Semana")};{sem})'),
            ("En respuesta", f'=COUNTIFS({r("Estado")};"En respuesta";{r("Semana")};{sem})'),
            ("Para decidir", f'=COUNTIFS({r("Estado")};"En respuesta";{r("Sub-etapa")};"<>En plazo";'
                             f'{r("Sub-etapa")};"<>Vence hoy";{r("Semana")};{sem})'),
            ("Por registrar en CH", f'=COUNTIFS({r("Estado")};"Por registrar en CH";{r("Semana")};{sem})'),
            ("Cambiados por ti", f'=COUNTIFS({r("Decisión de la analista")};"<>";{r("Semana")};{sem})'),
            ("Multa", f'=SUMIFS({r("Multa total")};{r("Semana")};{sem})')]


def conectar(hoja_id=HOJA_ID):
    """El Sheet del Evaluador (por defecto, el de PRUEBAS; el real, REAL_ID, se pasa con --hoja en los scripts)."""
    gc = gspread.authorize(Credentials.from_authorized_user_file(TOKEN), http_client=gspread.http_client.BackOffHTTPClient)
    return gc.open_by_key(hoja_id)


def construir(ss):
    titulos = [w.title for w in ss.worksheets()]
    if EV in titulos or FICHA in titulos:
        sys.exit(f"Ya existe «{EV}» o «{FICHA}»: no hago nada.")
    pos = titulos.index(VIEJA) if VIEJA in titulos else len(titulos)
    ws = ss.add_worksheet(EV, rows=FN, cols=NCOL, index=pos + 1)
    sid = ws.id
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2,
                                 "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f},
                                                    "fields": "userEnteredFormat(" + campos + ")"}}
    reqs = []

    # ── encabezado: título, selector de semana y KPI ────────────────────────────────────────────────
    ws.update(values=[["EVALUADOR DE ATRASOS · CASAS PREMIUM", "", "", "Semana ▸", ""]], range_name="A1:E1",
              value_input_option="USER_ENTERED")
    sem = f'IF($E$1="";"<>";$E$1)'
    kpi = indicadores(sem)
    ws.update(values=[[k for k, _ in kpi], [v for _, v in kpi]], range_name="A2:F3", value_input_option="USER_ENTERED")
    ws.update(values=[[VERSION]], range_name=f"{col(NCOL - 1)}1", value_input_option="RAW")
    ws.update(values=[["Vacío = todas las semanas. Blanco = se captura · gris = se calcula · "
                       "los renglones nuevos los agrega la micro página cada lunes. El sistema decide: escribe una decisión solo si no estás "
                       "de acuerdo (queda en turquesa). No ordenes la hoja: usa las vistas filtradas "
                       "(Datos ▸ Vistas). Las acciones están en el menú «Atrasos»."]], range_name="G2",
              value_input_option="USER_ENTERED")
    reqs += [
        {"mergeCells": {"range": rg(0, 3, 0, 1), "mergeType": "MERGE_ALL"}},
        fmt(rg(0, 3, 0, 1), {"textFormat": {"bold": True, "fontSize": 15, "fontFamily": "Arial", "foregroundColor": NAVY},
                             "verticalAlignment": "MIDDLE"}, "textFormat,verticalAlignment"),
        fmt(rg(3, 4, 0, 1), {"textFormat": {"bold": True, "fontFamily": "Arial", "foregroundColor": GRIS_TXT},
                             "horizontalAlignment": "RIGHT", "verticalAlignment": "MIDDLE"},
            "textFormat,horizontalAlignment,verticalAlignment"),
        fmt(rg(4, 5, 0, 1), {"backgroundColor": BLANCO, "numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"},
                             "borders": {s: {"style": "SOLID_MEDIUM", "color": ORO} for s in ("top", "bottom", "left", "right")},
                             "textFormat": {"bold": True, "fontFamily": "Arial"}, "horizontalAlignment": "CENTER"},
            "backgroundColor,numberFormat,borders,textFormat,horizontalAlignment"),
        {"setDataValidation": {"range": rg(4, 5, 0, 1), "rule": {"condition": {"type": "ONE_OF_RANGE",
            "values": [{"userEnteredValue": f"={C['Semana']}{F1}:{C['Semana']}{FN}"}]}, "strict": False, "showCustomUi": True,
            "inputMessage": "Elige la semana (lunes) para los indicadores. Vacío = todas."}}},
        fmt(rg(0, 6, 1, 2), {"backgroundColor": CREMA, "textFormat": {"fontSize": 8, "fontFamily": "Arial", "foregroundColor": GRIS_TXT},
                             "horizontalAlignment": "CENTER", "verticalAlignment": "BOTTOM", "wrapStrategy": "WRAP"},
            "backgroundColor,textFormat,horizontalAlignment,verticalAlignment,wrapStrategy"),
        fmt(rg(0, 6, 2, 3), {"backgroundColor": CREMA, "textFormat": {"bold": True, "fontSize": 16, "fontFamily": "Arial", "foregroundColor": NAVY},
                             "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE"},
            "backgroundColor,textFormat,horizontalAlignment,verticalAlignment"),
        fmt(rg(5, 6, 2, 3), {"numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0'}}, "numberFormat"),
        {"mergeCells": {"range": rg(6, 16, 1, 2), "mergeType": "MERGE_ALL"}},
        fmt(rg(6, 16, 1, 2), {"textFormat": {"italic": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": GRIS_TXT},
                              "verticalAlignment": "BOTTOM"}, "textFormat,verticalAlignment"),
    ]
    for c in range(6):
        reqs.append({"updateBorders": {"range": rg(c, c + 1, 1, 3), "left": {"style": "SOLID", "color": BLANCO},
                                       "right": {"style": "SOLID", "color": BLANCO}}})

    # ── bandas de sección (renglón 5) y encabezados (renglón 6) ─────────────────────────────────────
    for nombre, a, b, color in SECCIONES:
        reqs.append({"mergeCells": {"range": rg(a, b, 4, 5), "mergeType": "MERGE_ALL"}})
        reqs.append(fmt(rg(a, b, 4, 5), {"backgroundColor": color, "horizontalAlignment": "LEFT",
                                         "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": BLANCO}},
                        "backgroundColor,horizontalAlignment,textFormat"))
    banda = [""] * NCOL
    for nombre, a, _, _ in SECCIONES:
        banda[a] = nombre
    enc = [F[n] if n in F else n for n, _, _ in COLS]
    ws.update(values=[banda, enc], range_name=f"A5:{col(NCOL - 1)}6", value_input_option="USER_ENTERED")
    for i, (n, ancho, t) in enumerate(COLS):
        color = {"c": NAVY, "m": PIZARRA, "f": rgb("5B6B7B"), "s": rgb("5B6B7B")}[t]
        reqs.append(fmt(rg(i, i + 1, 5, 6), {"backgroundColor": color, "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE",
                                             "wrapStrategy": "WRAP",
                                             "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": BLANCO}},
                        "backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat"))
        cuerpo = {"textFormat": {"fontSize": 9, "fontFamily": "Arial", "foregroundColor": TEXTO}, "verticalAlignment": "MIDDLE",
                  "wrapStrategy": "CLIP", "backgroundColor": BLANCO if t == "c" else (GRIS_CALC if t in ("f", "s") else rgb("F7F8F9"))}
        reqs.append(fmt(rg(i, i + 1, 6, FN), cuerpo, "textFormat,verticalAlignment,wrapStrategy,backgroundColor"))
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                   "properties": {"pixelSize": ancho}, "fields": "pixelSize"}})
        if t == "c":
            reqs.append({"updateBorders": {"range": rg(i, i + 1, 6, FN), "left": {"style": "SOLID", "color": APAGADO},
                                           "right": {"style": "SOLID", "color": APAGADO},
                                           "innerHorizontal": {"style": "SOLID", "color": APAGADO}}})
    fechas = ["Semana", "Entrada al estatus", "Fecha de notificación", "Fecha límite (48 h)", "Fecha de respuesta"]
    for n in fechas:
        reqs.append(fmt(rg(I[n], I[n] + 1, 6, FN), {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"},
                                                    "horizontalAlignment": "CENTER"}, "numberFormat,horizontalAlignment"))
    for n in ["Multa total"] + ["Multa " + p.lower() for p in PUESTOS]:
        reqs.append(fmt(rg(I[n], I[n] + 1, 6, FN), {"numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0'}}, "numberFormat"))
    centrados = ["Área", "Tipo", "Días de atraso", "Topográfico", "Contrato", "¿Respondió con justificación?", "Código de motivo",
                 "¿Adjuntó la evidencia mínima?", "Días cubiertos por la evidencia", "Resultado del catálogo",
                 "Cobrado antes del Evaluador (días)", "Días de semanas anteriores", "Días nuevos", "Días a multar",
                 "Personas multadas", "Enviar a CH", "ID lote", "ID proceso"]
    for n in centrados:
        reqs.append(fmt(rg(I[n], I[n] + 1, 6, FN), {"horizontalAlignment": "CENTER"}, "horizontalAlignment"))
    for n in ("Estado", "Sub-etapa", "Alerta"):
        reqs.append(fmt(rg(I[n], I[n] + 1, 6, FN), {"textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial"},
                                                    "horizontalAlignment": "CENTER"}, "textFormat,horizontalAlignment"))
    reqs.append(fmt(rg(I["Lote"], I["Lote"] + 1, 6, FN), {"textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": NAVY}},
                    "textFormat"))
    reqs += [
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 0, "endIndex": 1},
                                       "properties": {"pixelSize": 34}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 2, "endIndex": 3},
                                       "properties": {"pixelSize": 34}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 3, "endIndex": 4},
                                       "properties": {"pixelSize": 8}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 5, "endIndex": 6},
                                       "properties": {"pixelSize": 54}, "fields": "pixelSize"}},
        {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 6, "frozenColumnCount": 5,
                                                                                     "hideGridlines": True}},
                                   "fields": "gridProperties(frozenRowCount,frozenColumnCount,hideGridlines)"}},
        {"updateSheetProperties": {"properties": {"sheetId": sid, "tabColorStyle": {"rgbColor": ORO}}, "fields": "tabColorStyle"}},
    ]

    # ── validaciones (columna completa) ─────────────────────────────────────────────────────────────
    def lista(n, valores=None, rango=None, msg=None):
        cond = ({"type": "ONE_OF_LIST", "values": [{"userEnteredValue": v} for v in valores]} if valores
                else {"type": "ONE_OF_RANGE", "values": [{"userEnteredValue": rango}]})
        regla = {"condition": cond, "strict": True, "showCustomUi": True}
        if msg:
            regla["inputMessage"] = msg
        return {"setDataValidation": {"range": rg(I[n], I[n] + 1, 6, FN), "rule": regla}}
    def regla(n, cond, msg=None):
        x = {"condition": cond, "strict": True}
        if msg:
            x["inputMessage"] = msg
        return {"setDataValidation": {"range": rg(I[n], I[n] + 1, 6, FN), "rule": x}}
    reqs += [
        lista("Área", ["CONTRALORÍA", "JURÍDICO", "ADMINISTRACIÓN", "PROYECTOS"], msg="De aquí salen los responsables («Línea por área»)."),
        lista("Tipo", ["Atraso", "Incidencia"]),
        lista("Línea de negocio", rango="=Tarifas!$A$7:$A$16"),
        lista("¿Respondió con justificación?", ["Sí", "No"],
              msg="Sí = el área mandó una justificación. No = respondió sin justificar. Vacío = aún no responde."),
        lista("Código de motivo", rango="=L_Codigos", msg="Solo cuenta si «¿Respondió con justificación?» es Sí."),
        lista("¿Adjuntó la evidencia mínima?", ["Sí", "No"], msg="La evidencia mínima de cada código está en «Catálogo»."),
        lista("Decisión de la analista", DECISIONES,
              msg="Vacío = decide el sistema (Dictamen sugerido). Escribe aquí solo si no estás de acuerdo y anota la razón. "
                  "«Detener: lo reviso» frena el lote."),
        regla("Semana", {"type": "DATE_IS_VALID"}, "Lunes de la semana reportada."),
        regla("Fecha de notificación", {"type": "DATE_IS_VALID"}),
        regla("Fecha de respuesta", {"type": "DATE_IS_VALID"}),
        regla("Días de atraso", {"type": "NUMBER_GREATER_THAN_EQ", "values": [{"userEnteredValue": "0"}]}),
        regla("Días cubiertos por la evidencia", {"type": "NUMBER_GREATER_THAN_EQ", "values": [{"userEnteredValue": "0"}]},
              "Días que se justifican (decisión «Se multa una parte» o código «Procede parcial»)."),
        regla("Cobrado antes del Evaluador (días)", {"type": "NUMBER_GREATER_THAN_EQ", "values": [{"userEnteredValue": "0"}]},
              "Días de este mismo atraso que ya se cobraron antes de usar el Evaluador (DESCUENTOS CH). Lo nuevo se calcula solo."),
    ] + [
        {"setDataValidation": {"range": rg(I[CORREGIDO[p]], I[CORREGIDO[p]] + 1, 6, FN), "rule": {
            "condition": {"type": "ONE_OF_RANGE", "values": [{"userEnteredValue": f"='{DEPTOS}'!$H$4:$H$400"}]},
            "strict": False, "showCustomUi": True,
            "inputMessage": f"Solo si el {p.lower()} que trae el sistema es incorrecto para ESTE lote. Anota la razón."}}}
        for p in PUESTOS
    ] + [
        regla("Enviar a CH", {"type": "BOOLEAN"},
              "Márcalo cuando el dictamen sea definitivo. Solo esos renglones se registran en DESCUENTOS CH."),
    ]

    # ── formato condicional ─────────────────────────────────────────────────────────────────────────
    def cf(n1, n2, formula, fondo=None, texto=None, negrita=None, italica=None):
        f = {}
        if fondo:
            f["backgroundColor"] = rgb(fondo)
        tf = {}
        if texto:
            tf["foregroundColor"] = rgb(texto)
        if negrita is not None:
            tf["bold"] = negrita
        if italica is not None:
            tf["italic"] = italica
        if tf:
            f["textFormat"] = tf
        return {"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rg(I[n1], I[n2] + 1, 6, FN)],
                "booleanRule": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": formula}]}, "format": f}}}}
    E = f"${C['Estado']}{F1}"
    for texto, fondo, tx in ESTADOS:
        reqs.append(cf("Estado", "Estado", f'={E}="{texto}"', fondo, tx, True))
    SE = f"${C['Sub-etapa']}{F1}"
    for texto, fondo, tx in SUBETAPAS:
        reqs.append(cf("Sub-etapa", "Sub-etapa", f'={SE}="{texto}"', fondo, tx, True))
    RS = f"${C['Resolución']}{F1}"
    reqs += [cf("Resolución", "Resolución", f'=LEFT({RS};16)="Multa registrada"', "D4EDDA", "1E5E2E"),
             cf("Resolución", "Resolución", f'=OR({RS}="Justificado";{RS}="Condonado por DG")', "D7F0EE", "1E6B64"),
             cf("Resolución", "Resolución", f'=OR({RS}="Sin días nuevos";{RS}="Sin multa")', None, "8A8F93", None, True),
             cf("Alerta", "Alerta", f'=${C["Alerta"]}{F1}<>""', "F8D7DA", "8A1C24", True)]
    reqs.append(cf("Siguiente paso", "Siguiente paso", f'=LEFT(${C["Siguiente paso"]}{F1};9)="Vence hoy"', "F8D7DA", "8A1C24", True))
    reqs += reglas_dictamen(cf)
    JJ = f"${C['¿Respondió con justificación?']}{F1}"
    for n in ["Código de motivo", "¿Adjuntó la evidencia mínima?", "Liga a la evidencia", "Días cubiertos por la evidencia"]:
        reqs.append(cf(n, n, f'=AND(${C["Lote"]}{F1}<>"";{JJ}<>"Sí")', "E3E5E8", "9AA0A6"))
    reqs.append(cf("Días cubiertos por la evidencia", "Días cubiertos por la evidencia",
                   f'=AND({JJ}="Sí";${C["Resultado del catálogo"]}{F1}<>"Procede parcial")', "E3E5E8", "9AA0A6"))
    reqs.append(cf("¿Respondió con justificación?", "¿Respondió con justificación?", f'={JJ}="Sí"', "D9EAD3"))
    reqs.append(cf("¿Respondió con justificación?", "¿Respondió con justificación?", f'={JJ}="No"', "F8D7DA"))
    reqs.append(cf("Topográfico", "Topográfico", f'=${C["Topográfico"]}{F1}="Sí"', "FFF1CC", "7A5600", True))
    reqs.append(cf("Contrato", "Contrato", f'=LEFT(${C["Contrato"]}{F1};4)="Obra"', "FFF1CC", "7A5600", True))
    reqs.append(cf("Rebotes", "Rebotes", f'=${C["Rebotes"]}{F1}="Sin historial"', None, "9AA0A6", None, True))
    reqs.append(cf("Rebotes", "Rebotes", f'=AND(${C["Rebotes"]}{F1}<>"";${C["Rebotes"]}{F1}<>"—";${C["Rebotes"]}{F1}<>"Sin historial")',
                   "FFF1CC", "7A5600", True))
    reqs.append(cf("Tipo", "Tipo", f'=${C["Tipo"]}{F1}="Incidencia"', "EDE7F6", "5B3A87"))
    X = f"${C['Decisión de la analista']}{F1}"
    for n in ("Decisión de la analista", "Dictamen"):
        reqs.append(cf(n, n, f'={X}<>""', "D7F0EE", "1E6B64", True))

    # ── grupos, columnas ocultas, filtro, vistas y protecciones ────────────────────────────────────
    gdim = lambda a, b: {"sheetId": sid, "dimension": "COLUMNS", "startIndex": a, "endIndex": b}
    reqs += [
        {"addDimensionGroup": {"range": gdim(I["Tipo"], I["ID proceso"] + 1)}},
        {"addDimensionGroup": {"range": gdim(I["Director"], I["Multa ejecutivo"] + 1)}},   # la corrección queda visible
        {"updateDimensionProperties": {"range": gdim(I["Movimientos del lote (detalle)"], NCOL),
                                       "properties": {"hiddenByUser": True}, "fields": "hiddenByUser"}},
        {"setBasicFilter": {"filter": {"range": rg(0, NCOL, 5, FN)}}},
    ]
    def vista(titulo, c, formula):
        return {"addFilterView": {"filter": {"title": titulo, "range": rg(0, NCOL, 5, FN), "filterSpecs": [
            {"columnIndex": c, "filterCriteria": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": formula}]}}}]}}}
    reqs += [
        vista("Pendientes", I["Estado"], f'=AND({E}<>"";{E}<>"Cerrado")'),
        vista("Semana más reciente", I["Semana"], f'=${C["Semana"]}{F1}=MAX(${C["Semana"]}${F1}:${C["Semana"]})'),
        vista("Vencen hoy o mañana", I["Estado"], f'=AND({E}="En respuesta";${C["Fecha límite (48 h)"]}{F1}<=WORKDAY(TODAY();1))'),
        vista("Por decidir", I["Estado"], f'=AND({E}="En respuesta";${C["Sub-etapa"]}{F1}<>"En plazo";${C["Sub-etapa"]}{F1}<>"Vence hoy")'),
        vista("Por registrar en CH", I["Estado"], f'={E}="Por registrar en CH"'),
    ] + [vista("Área: " + a.title(), I["Área"], f'=${C["Área"]}{F1}="{a}"')
         for a in ["CONTRALORÍA", "JURÍDICO", "ADMINISTRACIÓN", "PROYECTOS"]]
    prot = [("Estado", "Alerta", "Estado, siguiente paso, sub-etapa, resolución y alerta se calculan"),
            ("Fecha límite (48 h)", "Fecha límite (48 h)", "Fórmula: fecha límite (48 h hábiles, sin inhábiles)"),
            ("Motivo", "Motivo", "Fórmula: motivo del catálogo"),
            ("Resultado del catálogo", "Dictamen sugerido", "Fórmulas: resultado y dictamen sugerido"),
            ("Dictamen", "Dictamen", "Fórmula: el dictamen final sale de la decisión de la analista"),
            ("Días de semanas anteriores", "Multa ejecutivo", "Fórmulas: días, responsables y multas"),
            ("Estatus CH", "Estatus CH", "Estatus CH: lo llena el script")]
    for a, b, d in prot:
        estricta = a != "Estatus CH"          # «Estatus CH» lo escribe el menú con la cuenta de la analista
        pr = {"range": rg(I[a], I[b] + 1, 5, FN), "description": d}
        pr.update({"editors": {"users": EDITORES}} if estricta else {"warningOnly": True})
        reqs.append({"addProtectedRange": {"protectedRange": pr}})
    reqs.append({"addProtectedRange": {"protectedRange": {"range": rg(0, NCOL, 4, 6), "description": "Encabezados con fórmulas: no editar",
                                                          "editors": {"users": EDITORES}}}})
    m_cols = [i for i, (_, _, t) in enumerate(COLS) if t == "m"]
    for i in m_cols:
        reqs.append({"addProtectedRange": {"protectedRange": {"range": rg(i, i + 1, 6, FN), "warningOnly": True,
                                                              "description": "Lo llena el sistema: para corregir a alguien usa «… corregido»"}}})
    ss.batch_update({"requests": reqs})
    # los grupos empiezan plegados: el contexto del CRM (Tipo…ID proceso) y los puestos. Así, después de «Siguiente paso»
    # vienen directo las columnas que captura la analista (04/12/2026, revisión de uso).
    ss.batch_update({"requests": [{"updateDimensionGroup": {"dimensionGroup": {"range": gdim(a, b), "depth": 1, "collapsed": True},
                                                            "fields": "collapsed"}}
                                  for a, b in ((I["Tipo"], I["ID proceso"] + 1), (I["Director"], I["Multa ejecutivo"] + 1))]})
    return ws


def migrar(ss, ws):
    """Los lotes de «Evaluador por lote» (caso real del 09 al 13 nov) al Evaluador nuevo."""
    if VIEJA not in [w.title for w in ss.worksheets()]:
        return 0
    v = ss.worksheet(VIEJA).get_all_values()
    enc = v[5]
    x = {h: i for i, h in enumerate(enc)}
    filas = [f for f in v[6:] if len(f) > x["Lote"] and f[x["Lote"]]]
    for k, f in enumerate(filas):
        n = F1 + k
        g = lambda h: f[x[h]] if h in x and x[h] < len(f) else ""
        bloques = {
            f"A{n}:C{n}": [["09/11/2026", g("Área"), g("Lote")]],
            f"{C['Tipo']}{n}:{C['Fecha de notificación']}{n}": [[
                g("Tipo de descuento"), g("Proceso"), g("Días de atraso / incidencias"), "", "", "", "", "",
                g("Ejecutivo del lote (CRM)"), g("Línea de negocio"), g("ID lote"), "", g("Fecha de notificación")]],
            f"{C['¿Respondió con justificación?']}{n}:{C['Código de motivo']}{n}": [[
                g("¿Cuenta con justificación?"), g("Fecha de respuesta"), g("Código de motivo")]],
            f"{C['¿Adjuntó la evidencia mínima?']}{n}:{C['Días cubiertos por la evidencia']}{n}": [[
                g("¿Adjuntó la evidencia mínima?"), "", g("Días cubiertos por la evidencia")]],
            f"{C['Cobrado antes del Evaluador (días)']}{n}": [[g("Días ya cobrados (semanas anteriores)")]],
            f"{C['Enviar a CH']}{n}": [[g("Enviar a CH") == "TRUE"]],
            f"{C['Observaciones']}{n}": [[g("Observaciones")]],
        }
        ws.batch_update([{"range": k2, "values": v2} for k2, v2 in bloques.items()], value_input_option="USER_ENTERED")
    if filas:
        ws.update(values=[["09/11/2026"]], range_name="E1", value_input_option="USER_ENTERED")
    return len(filas)


def ficha(ss, ws):
    fi = ss.add_worksheet(FICHA, rows=120, cols=26, index=[w.title for w in ss.worksheets()].index(ws.title) + 1)
    fid, gid = fi.id, ws.id
    EVR = f"'{ws.title}'"
    R = "$X$3"
    def v(n):
        return f'IF({R}="";"";INDEX({EVR}!{C[n]}:{C[n]};{R})&"")'
    def vd(n):  # fecha
        return f'IF({R}="";"";IF(INDEX({EVR}!{C[n]}:{C[n]};{R})="";"—";TEXT(INDEX({EVR}!{C[n]}:{C[n]};{R});"dd/mm/yyyy")))'
    filas = {
        1: ["", "FICHA DEL LOTE"],
        2: ["", "Elige un lote: aquí se ve todo su detalle. Se captura en la pestaña del Evaluador."],
        3: ["", "Lote", "", ""],
        5: ["", "RESUMEN"],
        6: ["", "Estado", f'=IF({R}="";"";{v("Estado")}&IF({v("Sub-etapa")}<>"";"  ·  "&{v("Sub-etapa")};"")&IF({v("Resolución")}<>"";"  ·  "&{v("Resolución")};""))'],
        7: ["", "Siguiente paso", f'={v("Siguiente paso")}'],
        8: ["", "Área · Estatus CRM", f'=IF({R}="";"";{v("Área")}&"  ·  "&{v("Estatus CRM")})'],
        9: ["", "Semana · Días de atraso", f'=IF({R}="";"";{vd("Semana")}&"  ·  "&{v("Días de atraso")}&" día(s) ("&{v("Tipo")}&")")'],
        11: ["", "CONTEXTO DEL LOTE"],
        12: ["", "Estudio topográfico", f'=IF({R}="";"";IF({v("Topográfico")}="";"—";{v("Topográfico")})&IF({v("Topográfico")}="Sí";"   ·  Proyectos tiene 10 días en el estatus 2";""))'],
        13: ["", "Contrato", f'=IF({R}="";"";IF({v("Contrato")}="";"—";{v("Contrato")})&IF(LEFT({v("Contrato")};4)="Obra";"   ·  Contrato de inicio de obra: 3 días y solo se multa a la DA";""))'],
        14: ["", "Entrada al estatus", f'={vd("Entrada al estatus")}'],
        15: ["", "Último movimiento", f'=IF({R}="";"";IF({v("Último movimiento")}="";"—";{v("Último movimiento")}))'],
        16: ["", "Comentario completo", f'=IF({R}="";"";IF({v("Comentario completo del último movimiento")}="";"—";{v("Comentario completo del último movimiento")}))'],
        17: ["", "Ejecutivo del lote · Línea", f'=IF({R}="";"";IF({v("Ejecutivo del lote (CRM)")}="";"(de «Línea por área»)";{v("Ejecutivo del lote (CRM)")})&"  ·  "&{v("Línea de negocio")})'],
        19: ["", "REBOTES"],
        20: ["", "Resumen", f'=IF({R}="";"";IF({v("Rebotes")}="";"—";{v("Rebotes")}))'],
        21: ["", "Movimientos", f'=IF({R}="";"";IF({v("Movimientos del lote (detalle)")}="";"—";{v("Movimientos del lote (detalle)")}))'],
        23: ["", "NOTIFICACIÓN Y RESPUESTA"],
        24: ["", "Notificación · Límite para responder", f'=IF({R}="";"";{vd("Fecha de notificación")}&"  ·  "&{vd("Fecha límite (48 h)")})'],
        25: ["", "¿Respondió con justificación?", f'=IF({R}="";"";IF({v("¿Respondió con justificación?")}="";"Aún no responde";{v("¿Respondió con justificación?")}))'],
        26: ["", "Fecha de respuesta", f'={vd("Fecha de respuesta")}'],
        27: ["", "Motivo", f'=IF({R}="";"";IF({v("Código de motivo")}="";"—";{v("Código de motivo")}&" · "&{v("Motivo")}))'],
        28: ["", "Evidencia", f'=IF({R}="";"";IF({v("¿Adjuntó la evidencia mínima?")}="";"—";{v("¿Adjuntó la evidencia mínima?")})&IF({v("Días cubiertos por la evidencia")}="";"";"  ·  cubre "&{v("Días cubiertos por la evidencia")}&" día(s)"))'],
        29: ["", "Liga a la evidencia", f'=IF({R}="";"";IF({v("Liga a la evidencia")}="";"—";HYPERLINK({v("Liga a la evidencia")};"Abrir evidencia ↗")))'],
        31: ["", "DICTAMEN"],
        32: ["", "Dictamen", f'={v("Dictamen")}'],
        33: ["", "Por qué", None],
        34: ["", "Días de semanas anteriores · Días nuevos · Días a multar", f'=IF({R}="";"";N(INDEX({EVR}!{C["Días de semanas anteriores"]}:{C["Días de semanas anteriores"]};{R}))&"  ·  "&{v("Días nuevos")}&"  ·  "&IF({v("Días a multar")}="";"—";{v("Días a multar")}))'],
        35: ["", "Observaciones", f'=IF({R}="";"";{v("Observaciones")})'],
        36: ["", "Corrección de responsables", f'=IF({R}="";"";IF({v("Razón de la corrección")}="";"—";'
                                                f'TEXTJOIN(" · ";TRUE;{";".join(f'IF({v(p + " corregido")}="";"";"{p}: "&{v(p + " corregido")})' for p in PUESTOS)})'
                                                f'&"  ·  Razón: "&{v("Razón de la corrección")}))'],
        37: ["", "MULTA POR PERSONA"],
        38: ["", "Puesto", "Nombre", "Tarifa por día", "Días", "Multa"],
        44: ["", "Total", "", "", "", f'=IF({R}="";"";INDEX({EVR}!{C["Multa total"]}:{C["Multa total"]};{R}))'],
        46: ["", "HISTORIAL DEL LOTE (todas las semanas en que salió)"],
        47: ["", "Semana", "Área", "Estatus CRM", "Días", "Dictamen", "Días a multar", "Multa"],
    }
    lim, f_, cod = (f'INDEX({EVR}!{C[n]}:{C[n]};{R})' for n in ("Fecha límite (48 h)", "Fecha de respuesta", "Código de motivo"))
    filas[33][2] = (
        f'=IF({R}="";"";LET(d;INDEX({EVR}!{C["Dictamen"]}:{C["Dictamen"]};{R});lim;{lim};f;{f_};cod;{cod};'
        f'cub;N(INDEX({EVR}!{C["Días cubiertos por la evidencia"]}:{C["Días cubiertos por la evidencia"]};{R}));'
        f'dm;INDEX({EVR}!{C["Días a multar"]}:{C["Días a multar"]};{R});'
        f'ya;N(INDEX({EVR}!{C["Días de semanas anteriores"]}:{C["Días de semanas anteriores"]};{R}));'
        'fd;LAMBDA(x;IF(x="";"—";TEXT(x;"dd/mm/yyyy")));'
        'IFS(d="";"Aún no se notifica al área.";d="Esperar respuesta";"El área tiene hasta el "&fd(lim)&" para responder.";'
        'd="Condonada por DG";"DG autorizó por escrito no aplicar la multa (J-05) y se adjuntó la evidencia.";'
        'd="Aplica multa (sin justificación)";"El área respondió sin justificar el atraso.";'
        'd="Aplica multa (sin respuesta)";"No hubo respuesta antes del límite ("&fd(lim)&").";'
        'd="Aplica multa (fuera de plazo)";"Respondió el "&fd(f)&", después del límite del "&fd(lim)&".";'
        'd="Aplica multa (sin evidencia)";"El motivo "&cod&" pide evidencia mínima y no se adjuntó.";'
        'd="Se condona";"El motivo "&cod&" procede con su evidencia: no se cobra.";'
        'd="Aplica parcial";"La evidencia cubre "&cub&" día(s); se cobran "&dm&".";'
        'd="Escalar a Subdirección";"El motivo "&cod&" lo decide la Subdirección.";'
        'd="Aplica multa (motivo no válido)";"El motivo "&cod&" no procede según el catálogo.";'
        'LEFT(d;7)="Revisar";"Falta un dato: "&MID(d;10;99)&".";TRUE;d)'
        '&IF(ya>0;" "&ya&" día(s) ya salieron en semanas anteriores: solo cuentan los nuevos.";"")))')
    for k, p in enumerate(PUESTOS):
        n = 39 + k
        nom = f'IF({R}="";"";INDEX({EVR}!{C[p]}:{C[p]};{R})&"")'
        filas[n] = ["", p, f"={nom}",
                    f'=IF(C{n}="";"";SUMIFS(Tarifas!$C$7:$C$16;Tarifas!$A$7:$A$16;INDEX({EVR}!{C["Línea de negocio"]}:{C["Línea de negocio"]};{R});Tarifas!$B$7:$B$16;B{n}))',
                    f'=IF(OR(C{n}="";F{n}="");"";INDEX({EVR}!{C["Días a multar"]}:{C["Días a multar"]};{R}))',
                    f'=IF(C{n}="";"";INDEX({EVR}!{C["Multa " + p.lower()]}:{C["Multa " + p.lower()]};{R}))']
    filas[48] = ["", f'=IF({R}="";"";IFERROR(FILTER(CHOOSECOLS({EVR}!A{F1}:{col(NCOL - 1)};{I["Semana"] + 1};{I["Área"] + 1};'
                     f'{I["Estatus CRM"] + 1};{I["Días de atraso"] + 1};{I["Dictamen"] + 1};{I["Días a multar"] + 1};{I["Multa total"] + 1});'
                     f'{EVR}!C{F1}:C=INDEX({EVR}!C:C;{R}));"Sin registros"))']
    datos = []
    for n in range(1, 49):
        fila = filas.get(n, [])
        datos.append((fila + [""] * 8)[:8])
    fi.update(values=datos, range_name="A1:H48", value_input_option="USER_ENTERED")
    fi.update(values=[[f'=IFERROR(FILTER(TEXT({EVR}!A{F1}:A;"dd/mm")&" · "&{EVR}!C{F1}:C&" · "&{EVR}!B{F1}:B;{EVR}!C{F1}:C<>"");"")'],
                      ], range_name="Y2", value_input_option="USER_ENTERED")
    fi.update(values=[[f'=IFERROR(FILTER(ROW({EVR}!C{F1}:C);{EVR}!C{F1}:C<>"");"")']], range_name="Z2", value_input_option="USER_ENTERED")
    fi.update(values=[['=IFERROR(INDEX(Z2:Z;MATCH(C3;Y2:Y;0));"")']], range_name="X3", value_input_option="USER_ENTERED")
    fi.update(values=[[f'=IF({R}="";"";HYPERLINK("#gid={gid}&range=A"&{R};"Ir al renglón "&{R}&" ↗"))']], range_name="D3",
              value_input_option="USER_ENTERED")
    primero = fi.acell("Y2").value
    if primero:
        fi.update(values=[[primero]], range_name="C3", value_input_option="RAW")

    rg = lambda c1, c2, r1, r2: {"sheetId": fid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    reqs = [
        fmt(rg(0, 26, 0, 120), {"textFormat": {"fontFamily": "Arial", "fontSize": 10, "foregroundColor": TEXTO}, "verticalAlignment": "MIDDLE"},
            "textFormat,verticalAlignment"),
        fmt(rg(1, 2, 0, 1), {"textFormat": {"bold": True, "fontSize": 15, "fontFamily": "Arial", "foregroundColor": NAVY}}, "textFormat"),
        fmt(rg(1, 2, 1, 2), {"textFormat": {"italic": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": GRIS_TXT}}, "textFormat"),
        fmt(rg(1, 2, 2, 3), {"textFormat": {"bold": True, "fontFamily": "Arial", "foregroundColor": NAVY}, "horizontalAlignment": "RIGHT"},
            "textFormat,horizontalAlignment"),
        fmt(rg(2, 3, 2, 3), {"backgroundColor": BLANCO, "textFormat": {"bold": True, "fontSize": 11, "fontFamily": "Arial"},
                             "borders": {s: {"style": "SOLID_MEDIUM", "color": ORO} for s in ("top", "bottom", "left", "right")}},
            "backgroundColor,textFormat,borders"),
        {"setDataValidation": {"range": rg(2, 3, 2, 3), "rule": {"condition": {"type": "ONE_OF_RANGE", "values": [{"userEnteredValue": "=$Y$2:$Y"}]},
                                                                 "strict": True, "showCustomUi": True}}},
        {"updateDimensionProperties": {"range": {"sheetId": fid, "dimension": "COLUMNS", "startIndex": 0, "endIndex": 1},
                                       "properties": {"pixelSize": 18}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {"range": {"sheetId": fid, "dimension": "COLUMNS", "startIndex": 1, "endIndex": 2},
                                       "properties": {"pixelSize": 230}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {"range": {"sheetId": fid, "dimension": "COLUMNS", "startIndex": 2, "endIndex": 3},
                                       "properties": {"pixelSize": 300}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {"range": {"sheetId": fid, "dimension": "COLUMNS", "startIndex": 3, "endIndex": 8},
                                       "properties": {"pixelSize": 120}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {"range": {"sheetId": fid, "dimension": "COLUMNS", "startIndex": 5, "endIndex": 6},
                                       "properties": {"pixelSize": 210}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {"range": {"sheetId": fid, "dimension": "COLUMNS", "startIndex": 23, "endIndex": 26},
                                       "properties": {"hiddenByUser": True}, "fields": "hiddenByUser"}},
        {"updateSheetProperties": {"properties": {"sheetId": fid, "gridProperties": {"hideGridlines": True, "frozenRowCount": 3}},
                                   "fields": "gridProperties(hideGridlines,frozenRowCount)"}},
        {"updateSheetProperties": {"properties": {"sheetId": fid, "tabColorStyle": {"rgbColor": NAVY}}, "fields": "tabColorStyle"}},
        {"updateDimensionProperties": {"range": {"sheetId": fid, "dimension": "ROWS", "startIndex": 2, "endIndex": 3},
                                       "properties": {"pixelSize": 32}, "fields": "pixelSize"}},
    ]
    bandas = [5, 11, 19, 23, 31, 37, 46]
    for b in bandas:
        reqs.append({"mergeCells": {"range": rg(1, 8, b - 1, b), "mergeType": "MERGE_ALL"}})
        reqs.append(fmt(rg(1, 8, b - 1, b), {"backgroundColor": NAVY, "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial",
                                                                                      "foregroundColor": BLANCO}},
                        "backgroundColor,textFormat"))
    valores = [6, 7, 8, 9, 12, 13, 14, 15, 16, 17, 20, 21, 24, 25, 26, 27, 28, 29, 32, 33, 34, 35, 36]
    for n in valores:
        reqs.append({"mergeCells": {"range": rg(2, 8, n - 1, n), "mergeType": "MERGE_ALL"}})
        reqs.append(fmt(rg(1, 2, n - 1, n), {"textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": GRIS_TXT}},
                        "textFormat"))
        reqs.append(fmt(rg(2, 8, n - 1, n), {"wrapStrategy": "WRAP", "verticalAlignment": "TOP"}, "wrapStrategy,verticalAlignment"))
        reqs.append({"updateBorders": {"range": rg(1, 8, n - 1, n), "bottom": {"style": "SOLID", "color": APAGADO}}})
    reqs.append(fmt(rg(2, 8, 5, 6), {"textFormat": {"bold": True, "fontSize": 12, "fontFamily": "Arial", "foregroundColor": NAVY}}, "textFormat"))
    reqs.append(fmt(rg(2, 8, 31, 33), {"textFormat": {"bold": True, "fontSize": 10, "fontFamily": "Arial", "foregroundColor": NAVY}}, "textFormat"))
    for hdr in (38, 47):
        reqs.append(fmt(rg(1, 8, hdr - 1, hdr), {"backgroundColor": CREMA, "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial",
                                                                                           "foregroundColor": NAVY}},
                        "backgroundColor,textFormat"))
    reqs.append(fmt(rg(3, 4, 38, 44), {"numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0'}, "horizontalAlignment": "CENTER"},
                    "numberFormat,horizontalAlignment"))
    reqs.append(fmt(rg(4, 5, 38, 44), {"horizontalAlignment": "CENTER"}, "horizontalAlignment"))
    reqs.append(fmt(rg(5, 6, 38, 44), {"numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0'}, "horizontalAlignment": "CENTER"},
                    "numberFormat,horizontalAlignment"))
    reqs.append(fmt(rg(1, 8, 43, 44), {"textFormat": {"bold": True, "fontFamily": "Arial", "foregroundColor": NAVY}}, "textFormat"))
    reqs.append(fmt(rg(1, 2, 47, 110), {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"}}, "numberFormat"))
    reqs.append(fmt(rg(7, 8, 47, 110), {"numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0'}}, "numberFormat"))
    for texto, fondo, tx in ESTADOS:
        reqs.append({"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rg(2, 8, 5, 6)], "booleanRule": {
            "condition": {"type": "TEXT_STARTS_WITH", "values": [{"userEnteredValue": texto}]},
            "format": {"backgroundColor": rgb(fondo), "textFormat": {"foregroundColor": rgb(tx), "bold": True}}}}}})
    reqs.append({"addProtectedRange": {"protectedRange": {"range": {"sheetId": fid}, "warningOnly": True,
                                                          "description": "Ficha de solo lectura: se captura en el Evaluador",
                                                          "unprotectedRanges": [rg(2, 3, 2, 3)]}}})
    ss.batch_update({"requests": reqs})
    return fi


DEPTOS_ENC = ["Nombre (como en DESCUENTOS CH)", "Depto CH", "Nota"]


def deptos(ss):
    """Crea «Deptos CH» (si falta): el DEPTO de CH de personas que no están en «Línea por área» (p. ej. un ejecutivo
    corregido). «Mandar a CH» lo busca así: Línea por área → Deptos CH → lo último registrado en DESCUENTOS CH.
    La columna H (oculta) es la lista del desplegable de «… corregido»: nombres de Línea por área + los de aquí."""
    if DEPTOS in [w.title for w in ss.worksheets()]:
        return ss.worksheet(DEPTOS)
    ws = ss.add_worksheet(DEPTOS, rows=400, cols=8)
    ws.update(values=[["DEPTOS CH"], ["Personas que no están en «Línea por área» y a las que se puede multar (por ejemplo, un "
                                      "responsable corregido). Escribe el nombre igual que en DESCUENTOS CH."], DEPTOS_ENC],
              range_name="A1:C3", value_input_option="USER_ENTERED")
    ws.update(values=[["Lista del desplegable"], [f"=SORT(UNIQUE(FILTER(VSTACK('Línea por área'!C4:C60;A4:A400);"
                                                  f"VSTACK('Línea por área'!C4:C60;A4:A400)<>\"\")))"]],
              range_name="H3:H4", value_input_option="USER_ENTERED")
    sid = ws.id
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    reqs = [fmt(rg(0, 3, 0, 400), {"textFormat": {"fontFamily": "Arial", "fontSize": 10, "foregroundColor": TEXTO}}, "textFormat"),
            fmt(rg(0, 1, 0, 1), {"textFormat": {"bold": True, "fontSize": 15, "fontFamily": "Arial", "foregroundColor": NAVY}}, "textFormat"),
            fmt(rg(0, 1, 1, 2), {"textFormat": {"italic": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": GRIS_TXT}}, "textFormat"),
            fmt(rg(0, 3, 2, 3), {"backgroundColor": NAVY, "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": BLANCO}},
                "backgroundColor,textFormat"),
            {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 3}},
                                       "fields": "gridProperties(frozenRowCount)"}},
            {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": 3, "endIndex": 8},
                                           "properties": {"hiddenByUser": True}, "fields": "hiddenByUser"}}]
    for i, a in enumerate([300, 200, 380]):
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                   "properties": {"pixelSize": a}, "fields": "pixelSize"}})
    ss.batch_update({"requests": reqs})
    return ws


EXCLUIDOS = "Lotes excluidos"
EXCLUIDOS_ENC = ["Lote", "Estatus (vacío = todos)", "Motivo", "Autorizó", "Desde", "Hasta (vacío = sin fin)"]


def excluidos(ss):
    """Crea «Lotes excluidos» (si falta): lotes que salen del Excel a las áreas y del seguimiento, con su motivo."""
    if EXCLUIDOS in [w.title for w in ss.worksheets()]:
        return ss.worksheet(EXCLUIDOS)
    ws = ss.add_worksheet(EXCLUIDOS, rows=200, cols=len(EXCLUIDOS_ENC))
    ws.update(values=[["LOTES EXCLUIDOS"],
                      ["Lotes que ya no se persiguen: no salen en el Excel a las áreas ni en el seguimiento. "
                       "Anota siempre el motivo y quién lo autorizó."], EXCLUIDOS_ENC], range_name="A1:F3",
              value_input_option="USER_ENTERED")
    sid = ws.id
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    anchos = [170, 200, 380, 200, 100, 120]
    reqs = [fmt(rg(0, 6, 0, 200), {"textFormat": {"fontFamily": "Arial", "fontSize": 10, "foregroundColor": TEXTO}}, "textFormat"),
            fmt(rg(0, 1, 0, 1), {"textFormat": {"bold": True, "fontSize": 15, "fontFamily": "Arial", "foregroundColor": NAVY}}, "textFormat"),
            fmt(rg(0, 1, 1, 2), {"textFormat": {"italic": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": GRIS_TXT}}, "textFormat"),
            fmt(rg(0, 6, 2, 3), {"backgroundColor": NAVY, "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": BLANCO}},
                "backgroundColor,textFormat"),
            fmt(rg(4, 6, 3, 200), {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"}}, "numberFormat"),
            {"setDataValidation": {"range": rg(4, 6, 3, 200), "rule": {"condition": {"type": "DATE_IS_VALID"}, "strict": True}}},
            {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 3}},
                                       "fields": "gridProperties(frozenRowCount)"}}]
    for i, a in enumerate(anchos):
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                   "properties": {"pixelSize": a}, "fields": "pixelSize"}})
    ss.batch_update({"requests": reqs})
    return ws


def historico(ss):
    """Crea «Histórico previo» (si falta): lo que Silvia reportó a las áreas antes del sistema. Solo lo usa la fórmula
    «Días de semanas anteriores»; estos renglones no entran al seguimiento. Lo llena cargar_historico.py."""
    if HISTORICO in [w.title for w in ss.worksheets()]:
        return ss.worksheet(HISTORICO)
    n = len(HIST_ENC)
    ws = ss.add_worksheet(HISTORICO, rows=1000, cols=n)
    ws.update(values=[["HISTÓRICO PREVIO AL SISTEMA"],
                      ["Lo que Silvia reportó a cada área antes del Evaluador (sus Excel semanales del servidor). Sirve para "
                       "que «Días nuevos» no vuelva a contar días ya reportados. No se edita a mano: lo carga cargar_historico.py."],
                      HIST_ENC], range_name=f"A1:{col(n - 1)}3", value_input_option="USER_ENTERED")
    sid = ws.id
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    anchos = [90, 120, 160, 260, 100, 90, 110, 110, 380]
    reqs = [fmt(rg(0, n, 0, 1000), {"textFormat": {"fontFamily": "Arial", "fontSize": 10, "foregroundColor": TEXTO}}, "textFormat"),
            fmt(rg(0, 1, 0, 1), {"textFormat": {"bold": True, "fontSize": 15, "fontFamily": "Arial", "foregroundColor": NAVY}}, "textFormat"),
            fmt(rg(0, 1, 1, 2), {"textFormat": {"italic": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": GRIS_TXT}}, "textFormat"),
            fmt(rg(0, n, 2, 3), {"backgroundColor": NAVY, "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": BLANCO}},
                "backgroundColor,textFormat"),
            fmt(rg(0, 1, 3, 1000), {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"}}, "numberFormat"),
            fmt(rg(4, 5, 3, 1000), {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"}}, "numberFormat"),
            fmt(rg(6, 8, 3, 1000), {"numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0'}}, "numberFormat"),
            {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 3}},
                                       "fields": "gridProperties(frozenRowCount)"}},
            {"addProtectedRange": {"protectedRange": {"range": rg(0, n, 0, 1000), "warningOnly": True,
                                                      "description": "Lo carga cargar_historico.py"}}}]
    for i, a in enumerate(anchos):
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                   "properties": {"pixelSize": a}, "fields": "pixelSize"}})
    ss.batch_update({"requests": reqs})
    return ws


def limpiar(ss):
    """Después de validar: borra lo viejo, renombra y quita las listas por renglón que ya no se usan."""
    t = [w.title for w in ss.worksheets()]
    if EV not in t:
        sys.exit(f"No existe «{EV}».")
    for vieja in ("Evaluador", VIEJA):
        if vieja in t:
            ss.del_worksheet(ss.worksheet(vieja))
            print("  borrada:", vieja)
    ss.worksheet(EV).update_title("Evaluador")
    lw = ss.worksheet("Listas")
    lw.batch_clear(["D3:P1000", "AA6:AM1000"])
    print("  «Evaluador (nuevo)» → «Evaluador»; Listas sin las fórmulas por renglón.")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--limpiar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = conectar()
    if a.limpiar:
        limpiar(ss)
        return
    historico(ss)                 # antes que las fórmulas: «Días de semanas anteriores» la lee
    deptos(ss)                    # antes que la validación de «… corregido»
    ws = construir(ss)
    n = migrar(ss, ws)
    ficha(ss, ws)
    print(f"Listo: «{EV}» con {n} lote(s) migrado(s) y «{FICHA}».")


if __name__ == "__main__":
    main()
