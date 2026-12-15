"""La hoja de Silvia, versión definitiva y simple (07/12/2026), al estilo de la Bitácora de Bere en Upgrade.

El sistema (micro página) descarga el CRM y cada lunes agrega los lotes de la semana a la pestaña «Seguimiento» y hace
el Excel de cada área. Silvia manda los Excel desde su correo, como siempre, y en esta hoja llena 2–3 celdas por lote:
  Avisé el · ¿Contestaron? · ¿Se multa? (Sí / No / Una parte) · [Días que perdono] · [Ejecutivo correcto] · Comentario
Sin respuesta pasadas las 48 h hábiles → cuenta como «Sí» solo (su regla de siempre).
La pestaña «Para CH» arma, con fórmulas, los renglones con el formato exacto de « DESC. ATRASOS CASAS» (16 columnas):
se copian, se pegan al final de DESCUENTOS CH y se marca «Registrado en CH».

Vive en el mismo Sheet OM-02 (Real y Pruebas): ahí ya están Tarifas, Línea por área, Inhábiles, Histórico previo y los
permisos de la micro página. Las demás pestañas se ocultan (no se borran).

Uso (Python del motor de Upgrade):
  python -I hoja_simple.py [--hoja <id>] [--probar]     (por defecto, PRUEBAS)
Si ya existe «Seguimiento», no hace nada. En Pruebas pasa los lotes que ya había en el Evaluador detallado.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))   # con -I no se agrega solo
import construir_evaluador as ce  # noqa: E402
import dias_a_cobrar as dc  # noqa: E402
import eliminar as el  # noqa: E402
import evidencia as evi  # noqa: E402
import cancelacion as cn  # noqa: E402
import historico as hi  # noqa: E402
import relevos as rv  # noqa: E402

HOJA, PARA_CH = "Seguimiento", "Para CH"
F1, FN = 7, 5000                      # renglones con formato: ~5 años a ~1,000 lotes por año
SI_NO = ["Sí", "No"]
MULTA = ["Sí", "No", "Una parte"]
JUST = "Justificaciones"
VISIBLES = {HOJA, JUST, "Histórico", "Línea por área", "Tarifas", "Deptos CH", "Inhábiles", "Eliminados"}   # «Para CH» se oculta: la usa el botón
# Aviso arriba de «Para CH»: renglones sin depto (personas que no están en «Línea por área» ni en «Deptos CH»)
AVISO_DEPTO = ('=LET(fa;COUNTIFS(A7:A;"CASAS PREMIUM";F7:F;"");IF(fa=0;"✓ Todos los renglones traen depto";'
               '"⚠ "&fa&" renglón(es) sin departamento: escribe a esas personas y su departamento en la pestaña ""Deptos CH"""))')
CH_ENC = ["PROYECTO", "ANALISTA QUE REPORTA", "# DESCUENTO", "NUM EMPLEADO", "NOMBRE", "DEPTO", "MONTO", "CAPTURISTA",
          "FECHA DE CAPTURA", "Mes de captura", "ESTATUS CONTRALORIA", "ESTATUS CH", "DESCUENTO LEYENDA", "OBSERVACIONES",
          "LINK CORREO", "MOTIVO DE CANCELACIÓN"]

# (encabezado, ancho, tipo, oculta) · tipo: c = Silvia, m = el sistema, f = fórmula · oculta = 1: informativa (se ve, en azul)
COLS = [
    ("Semana", 95, "m", 0), ("Área", 125, "m", 0), ("Lote", 150, "m", 0), ("Núm. estatus", 70, "m", 0), ("Estatus CRM", 320, "m", 0),
    ("Días de atraso", 90, "m", 0), ("Días a cobrar", 110, "f", 0), ("¿Por qué?", 400, "f", 0), ("Hoy en el CRM", 340, "m", 0), ("Responsable (ejecutivo)", 270, "f", 0), ("Multa ejecutivo", 100, "f", 0), ("Multa en total", 100, "f", 0),
    ("Avisé el", 95, "c", 0), ("Vence", 95, "f", 0), ("¿Contestaron?", 95, "c", 0), ("¿Se multa?", 95, "c", 0),
    ("Justificación", 290, "c", 0), ("Días que perdono", 80, "c", 0), ("Evidencia", 150, "f", 0), ("Ejecutivo correcto", 270, "c", 0), ("Comentario", 340, "c", 0),
    ("Estado", 200, "f", 0), ("Multa", 95, "f", 0), ("Mandar a CH", 85, "c", 0), ("En CH", 105, "f", 0), ("Registrado en CH", 90, "c", 1),
    # lo que escribe el sistema (Evaluador.volcar) y no hace falta ver
    ("Tipo", 80, "m", 1), ("Entrada al estatus", 85, "m", 1), ("Topográfico", 80, "m", 1),
    ("Contrato", 95, "m", 1), ("Rebotes", 150, "m", 1), ("Último movimiento", 220, "m", 1),
    ("Ejecutivo del lote (CRM)", 190, "m", 1), ("Línea de negocio", 120, "m", 1), ("ID lote", 70, "m", 1),
    ("ID proceso", 75, "m", 1), ("Movimientos del lote (detalle)", 300, "m", 1),
    ("Comentario completo del último movimiento", 300, "m", 1), ("Detalle del atraso", 300, "m", 1),
    # cálculos de apoyo
    ("Días de semanas anteriores", 90, "f", 1), ("Qué no cuadra", 220, "f", 1), ("Decisión", 90, "f", 1), ("Días a multar", 80, "f", 1),
    # 08/12/2026 (agregar_recorrido.py): el número del estatus (a la vista) y el recorrido (lo dibuja «Ver historial»)
    ("Archivos de evidencia", 80, "m", 1), ("Recorrido por estatus", 420, "m", 1),
    ("Director", 170, "f", 1), ("Subdirector", 170, "f", 1), ("Gerente", 170, "f", 1), ("Coordinador", 170, "f", 1),
    ("Cobro director", 85, "f", 1), ("Cobro subdirector", 85, "f", 1), ("Cobro gerente", 85, "f", 1),
    ("Cobro coordinador", 85, "f", 1), ("Cobro ejecutivo", 85, "f", 1),
]
NCOL = len(COLS)
C = {n: ce.col(i) for i, (n, _, _, _) in enumerate(COLS)}
I = {n: i for i, (n, _, _, _) in enumerate(COLS)}
r = lambda n: f"{C[n]}{F1}:{C[n]}"
INH = "'Inhábiles'!$A$4:$A$120"
LIN = "'Línea por área'"
_H = lambda letra: f"'Histórico previo'!${letra}$4:${letra}"
PUESTOS = ["Director", "Subdirector", "Gerente", "Coordinador"]
tarifa = lambda p: f'SUMIFS(Tarifas!$C$7:$C$16;Tarifas!$A$7:$A$16;lin;Tarifas!$B$7:$B$16;"{p}")'
vs = lambda titulo, cuerpo: f'=VSTACK("{titulo}";{cuerpo})'

# Nota en cada celda amarilla de «Días a cobrar» (la escribe el sistema al volcar la semana: Evaluador.notasRebotes; y
# agregar_rebotes.py para lo que ya está). Mismo texto en los dos lados.
def nota_rebotes(rebotes: str) -> str:
    import re
    m = re.match(r"^(\d+) · CRM (\d+) d / tramos (\d+) d", str(rebotes or ""))
    if not m or int(m.group(1)) < UMBRAL_REBOTES:
        return ""
    return (f"Rebotó: {m.group(1)} rechazos o correcciones en este estatus (salió y regresó). El CRM cuenta {m.group(2)} "
            f"día(s) porque reinicia el conteo en cada regreso; sumando cada vuelta van {m.group(3)}. Revisa los días "
            "antes de multar.")


# Rebotes (07/12/2026): «Rebotes» lo escribe el sistema como «3 · CRM 4 d / tramos 7 d» (vueltas · días que cuenta el
# CRM / días sumando cada vuelta). Con UMBRAL_REBOTES vueltas o más, «Días a cobrar» se pinta de amarillo y «¿Por qué?»
# explica que el CRM reinició el conteo y hay que revisar los días a mano.
UMBRAL_REBOTES = 3
VUELTAS = lambda celda: f'IFERROR(VALUE(REGEXEXTRACT({celda};"^\\d+"));0)'
AVISO_REBOTES = (f'IF({VUELTAS("rb")}>={UMBRAL_REBOTES};" ⚠ Rebotó: "&{VUELTAS("rb")}&" rechazos o correcciones en este '
                 'estatus (sale y regresa): el CRM reinicia el conteo en cada regreso y cuenta "&IFERROR(REGEXEXTRACT(rb;"CRM (\\d+) d");"?")'
                 '&" día(s); sumando cada vuelta van "&IFERROR(REGEXEXTRACT(rb;"tramos (\\d+) d");"?")'
                 '&". Revisa los días antes de multar.";"")')

F = {}
F["Días de semanas anteriores"] = vs("Días de semanas anteriores", (
    f'MAP({r("Lote")};{r("Estatus CRM")};{r("Entrada al estatus")};{r("Semana")};{r("Tipo")};'
    'LAMBDA(l;g;ent;s;tp;IF(l="";"";IF(OR(tp="Incidencia";s="");0;MAX('
    f'IFERROR(MAXIFS({r("Días de atraso")};{r("Lote")};l;{r("Estatus CRM")};g;{r("Entrada al estatus")};ent;{r("Semana")};"<"&s);0);'
    f'IF(ent="";0;IFERROR(MAXIFS({_H("F")};{_H("C")};l;{_H("D")};g;{_H("E")};ent;{_H("A")};"<"&s);0)))))))'))
# Lo que ya pasó a «Histórico» (08/12/2026, historico.py) también cuenta como ya reportado
F["Días de semanas anteriores"] = hi.con_historico(F["Días de semanas anteriores"])
F["Días a cobrar"] = vs("Días a cobrar", (
    f'MAP({r("Lote")};{r("Días de atraso")};{r("Días de semanas anteriores")};LAMBDA(l;h;ya;IF(l="";"";MAX(0;N(h)-N(ya)))))'))
# «¿Por qué?»: lo que dice el CRM (lo escribe el sistema en «Detalle del atraso»; si falta, se arma con lo que hay)
# más lo que ya se reportó antes de este mismo atraso.
F["¿Por qué?"] = vs("¿Por qué?", (
    f'MAP({r("Lote")};{r("Detalle del atraso")};{r("Estatus CRM")};{r("Entrada al estatus")};{r("Días de atraso")};'
    f'{r("Días de semanas anteriores")};{r("Días a cobrar")};{r("Tipo")};{r("Rebotes")};'
    'LAMBDA(l;det;es;ent;da;ya;dn;tp;rb;IF(l="";"";IF(tp="Incidencia";"Incidencia reportada por correo: cuenta como 1 día.";'
    'IF(det<>"";det;"Lleva en "&es&IF(ent="";"";" desde el "&TEXT(ent;"dd/mm"))&": "&da&" día(s) de atraso.")'
    '&IF(N(ya)>0;" De esos, "&ya&" ya se cobraron en semanas anteriores; quedan "&dn&" nuevo(s).";"")'
    f'&{AVISO_REBOTES}))))'))
F["Vence"] = vs("Vence", f'MAP({r("Avisé el")};LAMBDA(av;IF(av="";"";WORKDAY(av;2;{INH}))))')
# Candados (07/12/2026): lo primero que no cuadra en lo que capturó Silvia. Mientras haya algo, el lote no tiene decisión
# (no hay multa ni puede ir a CH) y «Estado» dice «Revisa: …» con lo que hay que corregir.
F["Qué no cuadra"] = vs("Qué no cuadra", (
    f'MAP({r("Lote")};{r("Avisé el")};{r("¿Contestaron?")};{r("¿Se multa?")};{r("Justificación")};{r("Días que perdono")};'
    f'{r("Días a cobrar")};{r("Comentario")};{r("Área")};'
    'LAMBDA(l;av;co;x;ju;pe;dn;cm;ar;IF(l="";"";IF(ar="";"elige el área en la celda marcada de ""Área"" (flechita ▾).";LET(sp;OR(x="No";x="Una parte");'
    'IF(AND(av="";OR(co<>"";x<>"";ju<>"";pe<>""));"primero pon la fecha en ""Avisé el"".";'
    'IF(AND(sp;co<>"Sí");"para perdonar, el área tuvo que contestar: pon ""Sí"" en ""¿Contestaron?"".";'
    'IF(AND(x="Una parte";N(dn)<2);"con 1 solo día no se puede perdonar una parte: elige ""Sí"" o ""No"" en ""¿Se multa?"".";'
    'IF(AND(sp;ju="");"elige en ""Justificación"" por qué se perdona.";'
    'IF(AND(ju<>"";NOT(sp));"borra la ""Justificación"": solo va si perdonas (""No"" o ""Una parte"").";'
    'IF(AND(x="Una parte";OR(NOT(ISNUMBER(pe));N(pe)<1;N(pe)>=N(dn)));"en ""Días que perdono"" pon un número del 1 al "&(N(dn)-1)&".";'
    'IF(AND(pe<>"";x<>"Una parte");"borra ""Días que perdono"": solo va con ""Una parte"".";'
    'IF(AND(LEFT(ju;4)="Otra";TRIM(cm)="");"escribe en ""Comentario"" cuál fue la justificación.";"")))))))))))))'))
# «Cancelación a medias» (08/12/2026): Revisa hasta que Silvia confirme (ver cancelacion.py)
F["Qué no cuadra"] = cn.con_cancelacion(F["Qué no cuadra"], r("Último movimiento"), r("Comentario completo del último movimiento"))
# Evidencia obligatoria para perdonar (08/12/2026, evidencia.py): sin VSTACK, porque le quita la liga a HYPERLINK
F["Qué no cuadra"] = evi.con_evidencia(F["Qué no cuadra"], r("Archivos de evidencia"))
F["Evidencia"] = evi.formula_evidencia(lambda n: f"{C[n]}6:{C[n]}")
# Lo que manda: lo que escribió Silvia; si no escribió nada y ya venció sin respuesta, «Sí» (su regla).
F["Decisión"] = vs("Decisión", (
    f'MAP({r("Avisé el")};{r("¿Contestaron?")};{r("¿Se multa?")};{r("Vence")};{r("Qué no cuadra")};'
    'LAMBDA(av;co;x;ve;qn;IF(OR(av="";qn<>"");"";IF(x<>"";x;IF(AND(co<>"Sí";TODAY()>ve);"Sí";"")))))'))
F["Días a multar"] = vs("Días a multar", (
    f'MAP({r("Decisión")};{r("Días a cobrar")};{r("Días que perdono")};'
    'LAMBDA(d;dn;pe;IF(OR(d="";d="No");0;IF(d="Una parte";MAX(0;N(dn)-N(pe));N(dn)))))'))
busca = lambda p: f'IFERROR(INDEX(FILTER({LIN}!$C$4:$C$60;{LIN}!$A$4:$A$60=ar;{LIN}!$B$4:$B$60="{p}");1);"")'
for p in PUESTOS:
    F[p] = vs(p, f'MAP({r("Lote")};{r("Área")};LAMBDA(l;ar;IF(l="";"";{busca(p)})))')
F["Responsable (ejecutivo)"] = vs("Responsable (ejecutivo)", (
    f'MAP({r("Lote")};{r("Área")};{r("Ejecutivo del lote (CRM)")};{r("Ejecutivo correcto")};'
    f'LAMBDA(l;ar;ej;cx;IF(l="";"";IF(cx<>"";cx;IF(ej<>"";ej;{busca("Ejecutivo")})))))'))
for p, nombre in [(x, x) for x in PUESTOS] + [("Ejecutivo", "Responsable (ejecutivo)")]:
    solo_da = 'LEFT(k;4)="Obra"' if p != "Director" else 'FALSE'
    F["Cobro " + p.lower()] = vs("Cobro " + p.lower(), (
        f'MAP({r(nombre)};{r("Días a multar")};{r("Línea de negocio")};{r("Contrato")};'
        f'LAMBDA(nm;dm;lin;k;IF(OR(nm="";N(dm)=0;{solo_da});0;dm*{tarifa(p)})))'))
# Relevos (09/12/2026, relevos.py): por puesto, quien estaba en la semana del renglón («Desde» en «Línea por área»)
for _t in rv.COLUMNAS:
    F[_t] = rv.con_relevo(F[_t], r("Semana"))
mult = ";".join(r("Cobro " + p.lower()) for p in PUESTOS + ["Ejecutivo"])
F["Multa"] = vs("Multa", f'MAP({r("Lote")};{mult};LAMBDA(l;ma;mb;mc;md;me;IF(l="";"";ma+mb+mc+md+me)))')
# «Multa ejecutivo» y «Multa en total» (07/12/2026; antes «Monto si se multa»): lo que se cobraría si se multan todos los
# días nuevos. Lo ya decidido está en «Multa» y, por puesto, en las ocultas «Cobro …».
F["Multa ejecutivo"] = vs("Multa ejecutivo", (
    f'MAP({r("Lote")};{r("Días a cobrar")};{r("Línea de negocio")};{r("Contrato")};{r("Responsable (ejecutivo)")};'
    f'LAMBDA(l;dn;lin;k;pe;IF(l="";"";IF(OR(pe="";LEFT(k;4)="Obra");0;N(dn)*{tarifa("Ejecutivo")}))))'))
F["Multa en total"] = vs("Multa en total", (
    f'MAP({r("Lote")};{r("Días a cobrar")};{r("Línea de negocio")};{r("Contrato")};'
    + ";".join(r(x) for x in PUESTOS + ["Responsable (ejecutivo)"]) + ';'
    'LAMBDA(l;dn;lin;k;pa;pb;pc;pd;pe;IF(l="";"";LET(ob;LEFT(k;4)="Obra";N(dn)*('
    f'IF(pa="";0;{tarifa("Director")})+IF(OR(pb="";ob);0;{tarifa("Subdirector")})+IF(OR(pc="";ob);0;{tarifa("Gerente")})+'
    f'IF(OR(pd="";ob);0;{tarifa("Coordinador")})+IF(OR(pe="";ob);0;{tarifa("Ejecutivo")}))))))'))
# ENVIADO / NO ENVIADO a la vista de Silvia (la marca la deja el botón en «Registrado en CH», oculta).
F["En CH"] = vs("En CH", (
    f'MAP({r("Lote")};{r("Decisión")};{r("Registrado en CH")};'
    'LAMBDA(l;d;rg;IF(l="";"";IF(rg=TRUE;"ENVIADO";IF(OR(d="Sí";d="Una parte");"NO ENVIADO";"")))))'))
# Estado. Candados de coherencia (07/12/2026): lo incoherente queda en «Revisa: …» y NO puede ir a CH.
F["Estado"] = vs("Estado", (
    f'MAP({r("Lote")};{r("Días a cobrar")};{r("Avisé el")};{r("¿Contestaron?")};{r("Decisión")};{r("Vence")};{r("Registrado en CH")};'
    f'{r("Qué no cuadra")};'
    'LAMBDA(l;dn;av;co;d;ve;rg;qn;IF(l="";"";IF(N(dn)=0;"Cerrado · sin días nuevos";IF(rg=TRUE;"Cerrado · en CH";'
    'IF(qn<>"";"Revisa: "&qn;IF(av="";"Por avisar";'
    'IF(d="No";"Cerrado · justificado";IF(d<>"";"Listo para CH";'
    'IF(co="Sí";"Contestaron: decide";"Esperando · vence "&TEXT(ve;"dd/mm")))))))))))'))
for n, _, t, _ in COLS:
    assert (t == "f") == (n in F), n

# Lo que explica cada encabezado (nota al pasar el mouse)
NOTAS = {
    "Días de atraso": dc.NOTA_TOTAL,
    "Días a cobrar": dc.NOTA_COBRAR,
    "Evidencia": evi.NOTA_EV,
    "Archivos de evidencia": evi.NOTA_NEV,
    "Núm. estatus": "Número del estatus del CRM en el que se atrasó el lote (1 a 10). Lo llena el sistema.",
    "Recorrido por estatus": ("Cómo fue avanzando el lote por los estatus del CRM: un renglón por cambio, con los días hábiles "
                              "que se quedó en cada uno. Lo llena el sistema; se ve mejor en Atrasos ▸ 🔎 Ver historial del lote."),
    "¿Por qué?": "Por qué salió el lote: en qué estatus está atorado, desde cuándo, cuántos días lleva y cuál es el máximo "
                 "permitido. Lo dice el CRM.",
    "Hoy en el CRM": "Cómo está el lote hoy en el CRM: si sigue igual, si ya avanzó o si ya terminó. Se actualiza sola cada mañana.",
    "Responsable (ejecutivo)": "A quién se le cobra. Sale solo del CRM. Si está mal, escribe el nombre bueno en \"Ejecutivo correcto\".",
    "Multa ejecutivo": "Cuánto se le cobraría solo al ejecutivo si se multa todo: días nuevos × su tarifa (pestaña "
                       "\"Tarifas\"). Si el contrato es de obra, al ejecutivo no se le cobra.",
    "Multa en total": "Cuánto se cobraría si se multa todo: días nuevos × la tarifa de cada puesto (pestaña \"Tarifas\"). "
                         "Si el contrato es de obra, solo se cobra al Director.",
    "Avisé el": "El día que le mandaste el correo al área. Desde ese día el área tiene 2 días hábiles para contestar.",
    "Vence": "Último día que tiene el área para contestar: \"Avisé el\" + 2 días hábiles (sin sábados, domingos ni los días "
             "de la pestaña \"Inhábiles\"). Ejemplo: si avisaste el viernes, vence el martes.",
    "¿Contestaron?": "\"Sí\" si el área te contestó. Si no contesta antes de \"Vence\", se multa solo: no tienes que hacer nada.",
    "¿Se multa?": "\"Sí\" = se cobra todo. \"No\" = se perdona todo. \"Una parte\" = se perdonan algunos días. Para "
                  "\"No\" o \"Una parte\", el área tuvo que contestar y hay que elegir la justificación. Si lo dejas vacío y "
                  "se vence sin respuesta, cuenta como \"Sí\".",
    "Justificación": "Por qué se perdona. Solo se llena con \"No\" o \"Una parte\". La lista está en la pestaña "
                     "\"Justificaciones\". Si eliges \"Otra\", explica cuál en \"Comentario\".",
    "Días que perdono": "Solo con \"Una parte\": cuántos días se perdonan. Los demás se cobran.",
    "Ejecutivo correcto": "Solo si el responsable que puso el CRM está mal: escribe el nombre bueno, igual que en DESCUENTOS CH. "
                          "Si esa persona no tiene departamento en la pestaña \"Deptos CH\", al mandar a CH te lo va a pedir.",
    "Estado": "Qué sigue con el lote. Si dice \"Revisa\" en rojo, algo no cuadra y te dice qué corregir; mientras tanto no "
              "hay multa ni se puede mandar a CH. Colores al llenar: gris = todavía no se llena · amarillo = falta esto · "
              "rojo = esto sobra.",
    "Multa": "Lo que se va a cobrar: días que se multan × la tarifa de cada puesto.",
    "Mandar a CH": "Palomea los lotes que dicen \"Listo para CH\" y luego usa el menú Atrasos ▸ Mandar a CH.",
    "En CH": "\"ENVIADO\" = ya está en DESCUENTOS CH. \"NO ENVIADO\" = se va a cobrar, pero falta mandarlo.",
}

ESTADOS = [("Por avisar", "E3E5E8", "3A4A5A"), ("Esperando", "DCE8F7", "1B4F8A"), ("Contestaron: decide", "FFF1CC", "7A5600"),
           ("Listo para CH", "D4EDDA", "1E5E2E"), ("Cerrado", "F1F2F3", "8A8F93"), ("Revisa", "F8D7DA", "8A1C24")]

# Validaciones que rechazan lo incoherente (fórmula relativa al renglón 7)
def reglas_coherencia():
    H, A, K, E, L = (f"{C[n]}{F1}" for n in ("Avisé el", "Semana", "¿Se multa?", "Días a cobrar", "Días que perdono"))
    return {
        "Avisé el": (f'=AND(ISNUMBER({H});{H}>=${A};{H}<=TODAY())',
                     "Pon el día que mandaste el correo al área. No puede ser una fecha futura ni de antes de la semana del lote."),
        "Días que perdono": (f'=AND(${K}="Una parte";ISNUMBER({L});{L}>=1;{L}<${E})',
                             "Solo con \"Una parte\" en \"¿Se multa?\": cuántos días se perdonan (un número menor a los días nuevos)."),
    }


def kpis():
    e = r("Estado")
    return [("Por avisar", f'=COUNTIF({e};"Por avisar")'), ("Esperando respuesta", f'=COUNTIF({e};"Esperando*")'),
            ("Contestaron: decide", f'=COUNTIF({e};"Contestaron: decide")'), ("Listos para CH", f'=COUNTIF({e};"Listo para CH")'),
            ("Multa lista para CH", f'=SUMIFS({r("Multa")};{e};"Listo para CH")'), ("Por corregir (en rojo)", f'=COUNTIF({e};"Revisa*")')]


# Catálogo de justificaciones (borrador OM-02 del 30/11/2026, por validar con Silvia y Subdirección). Solo las que SÍ
# justifican van en la lista de «Justificación»; las que no (J-09, J-10) quedan a la vista como referencia: se multa.
CATALOGO = [
    ("J-01 · Falla del sistema (CRM, plantillas, portal)", "Folio del ticket a TI con fecha de apertura y de solución.",
     "Días hábiles entre la apertura y la solución del ticket."),
    ("J-02 · Cambio pedido por otra área o por el cliente", "Correo de quien pidió el cambio, con fecha, y evidencia de lo que se rehízo.",
     "Días hábiles desde la solicitud del cambio hasta que quedó atendido."),
    ("J-03 · Esperando insumo o validación de otra área", "Correo de solicitud dentro del plazo y respuesta de la otra área, con fecha.",
     "Lo decide la Subdirección (condonar o pasar el atraso al área que retuvo)."),
    ("J-04 · Causa del cliente", "Al menos 2 intentos de contacto dentro del plazo (correo, bitácora del CRM o mensaje), con fecha.",
     "Días hábiles desde el primer intento sin respuesta hasta que el cliente cumplió."),
    ("J-05 · Autorización de DG", "Correo de DG que mencione el lote o el ID de lote.", "Todos los días del lote."),
    ("J-06 · Error en el reporte de atrasos", "Historial del CRM con fecha y hora del movimiento, o calendario oficial de inhábiles.",
     "Los días mal calculados."),
    ("J-07 · Contingencia general", "Comunicado oficial o ticket general de TI con fecha.", "Lo decide la Subdirección."),
    ("J-08 · Incapacidad médica del responsable", "Constancia de incapacidad con fechas.", "Lo decide la Subdirección."),
    ("Otra (explícala en \"Comentario\")", "La que aplique.", "Los que decidas. Explica por qué en \"Comentario\"."),
]
NO_JUSTIFICAN = [("J-09 · Carga de trabajo, vacaciones o falta de personal", "Se multa."),
                 ("J-10 · Aclaración sin evidencia o genérica", "Se multa.")]
LISTA_JUST = f"='{JUST}'!$A$5:$A$40"
GRIS_BLOQ = "C9D1DB"                  # celda que todavía no se puede llenar (gris pizarra suave)


TEXTO_JUST = ("Estas son las razones por las que se puede perdonar un atraso. Cada una necesita su evidencia: sin "
                       "evidencia, no se perdona. Si agregas una razón en la columna A, aparece en la lista de \"Justificación\". "
                       "(Catálogo OM-02, borrador del 30/11/2026, por validar con Subdirección.)")
AYUDA = ("Blanco = lo llenas tú · gris claro = lo calcula la hoja. Si el área no contesta antes de \"Vence\", se "
                       "multa solo. Para cobrar: palomea \"Mandar a CH\" y usa el menú Atrasos ▸ Mandar a CH.")
TEXTO_PARA_CH = ("Pestaña de apoyo (oculta): arma los renglones de los lotes palomeados en \"Mandar a CH\". "
                       "Los manda el menú Atrasos ▸ Mandar a CH.")


ALTO = 40                             # todos los renglones de lotes iguales: caben 2 líneas; el resto se ve al dar clic


def alto_renglones(sid):
    return {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": F1 - 1, "endIndex": FN},
                                          "properties": {"pixelSize": ALTO}, "fields": "pixelSize"}}


def validaciones(rg):
    """Las validaciones de lo que llena Silvia (renglón 7 en adelante)."""
    def regla(n, cond, msg, estricta=True):
        return {"setDataValidation": {"range": rg(I[n], I[n] + 1, 6, FN),
                                      "rule": {"condition": cond, "strict": estricta, "showCustomUi": True, "inputMessage": msg}}}
    lista = lambda vals: {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": v} for v in vals]}
    rc = reglas_coherencia()
    return [
        {"setDataValidation": {"range": rg(I["Ejecutivo correcto"], I["Ejecutivo correcto"] + 1, 6, FN)}},   # texto libre
        el.regla_area(rg(I["Área"], I["Área"] + 1, 6, FN)),   # áreas + «ELIMINAR» (eliminar.py)
        regla("Avisé el", {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": rc["Avisé el"][0]}]}, rc["Avisé el"][1]),
        regla("¿Contestaron?", lista(SI_NO), "\"Sí\" si el área te contestó. Si no contesta antes de \"Vence\", se multa solo."),
        regla("¿Se multa?", lista(MULTA), "\"Sí\" = se cobra todo · \"No\" = se perdona todo · \"Una parte\" = se perdonan "
                                          "algunos días. Para perdonar, el área tuvo que contestar."),
        regla("Justificación", {"type": "ONE_OF_RANGE", "values": [{"userEnteredValue": LISTA_JUST}]},
              "Por qué se perdona. Solo se llena si en \"¿Se multa?\" pusiste \"No\" o \"Una parte\"."),
        regla("Días que perdono", {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": rc["Días que perdono"][0]}]},
              rc["Días que perdono"][1]),
        regla("Mandar a CH", {"type": "BOOLEAN"}, "Palomea si el lote dice \"Listo para CH\". Luego usa el menú Atrasos ▸ Mandar a CH."),
        regla("Registrado en CH", {"type": "BOOLEAN"}, "Lo marca solo el botón \"Mandar a CH\"."),
    ]


def candados(rg):
    """Colores que guían: gris oscuro = todavía no se llena · ámbar = te falta esto · rojo = esto sobra."""
    def cf(n, formula, fondo, texto):
        return {"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rg(I[n], I[n] + 1, 6, FN)], "booleanRule": {
            "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": formula}]},
            "format": {"backgroundColor": ce.rgb(fondo), "textFormat": {"foregroundColor": ce.rgb(texto), "bold": True}}}}}}
    v = lambda n: f"${C[n]}{F1}"
    L, AV, CO, X, JU, PE, MC, ES = (v(n) for n in ("Lote", "Avisé el", "¿Contestaron?", "¿Se multa?", "Justificación",
                                                    "Días que perdono", "Mandar a CH", "Estado"))
    sp = f'OR({X}="No";{X}="Una parte")'
    gris = lambda n, cond: cf(n, f'=AND({L}<>"";{v(n)}="";{cond})', GRIS_BLOQ, GRIS_BLOQ)
    ambar = lambda n, cond: cf(n, f'=AND({L}<>"";{cond})', "FFE08A", "7A5600")
    return [
        gris("¿Contestaron?", f'{AV}=""'), gris("¿Se multa?", f'{AV}=""'),
        gris("Justificación", f'NOT({sp})'), gris("Días que perdono", f'{X}<>"Una parte"'),
        cf("Mandar a CH", f'=AND({L}<>"";{MC}<>TRUE;{ES}<>"Listo para CH")', GRIS_BLOQ, GRIS_BLOQ),
        ambar("Avisé el", f'{AV}="";OR({CO}<>"";{X}<>"";{JU}<>"";{PE}<>"")'),
        ambar("¿Contestaron?", f'{sp};{CO}<>"Sí"'),
        ambar("Justificación", f'{sp};{JU}=""'),
        ambar("Días que perdono", f'{X}="Una parte";{PE}=""'),
        cf("Justificación", f'=AND({L}<>"";{JU}<>"";NOT({sp}))', "F8D7DA", "8A1C24"),
        regla_rebotes(rg),
        cn.regla(rg(0, 1, 0, 1)["sheetId"], I["Días de atraso"], C["Comentario completo del último movimiento"], F1, FN),
    ]


def regla_rebotes(rg):
    """«Días a cobrar» en amarillo si el lote rebotó UMBRAL_REBOTES veces o más (el porqué va en «¿Por qué?»)."""
    return {"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rg(I["Días a cobrar"], I["Días a cobrar"] + 1, 6, FN)],
            "booleanRule": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue":
                f'=AND(${C["Lote"]}{F1}<>"";{VUELTAS("$" + C["Rebotes"] + str(F1))}>={UMBRAL_REBOTES})'}]},
                "format": {"backgroundColor": ce.rgb("FFE08A"), "textFormat": {"foregroundColor": ce.rgb("7A5600"), "bold": True}}}}}}


def justificaciones(ss):
    """La pestaña «Justificaciones»: la lista del desplegable (columna A, se puede ampliar) y su evidencia mínima."""
    ws = ss.add_worksheet(JUST, rows=60, cols=7, index=1)
    ws.update(values=[["JUSTIFICACIONES QUE SÍ PERDONAN DÍAS"],
                      [TEXTO_JUST], [],
                      ["Justificación", "Evidencia mínima", "Días que se perdonan", "", "NO JUSTIFICAN (se multa)", "Qué pasa"]]
              + [list(x) + ["", *(NO_JUSTIFICAN[i] if i < len(NO_JUSTIFICAN) else ("", ""))] for i, x in enumerate(CATALOGO)],
              range_name="A1:F13", value_input_option="RAW")
    sid = ws.id
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    reqs = [fmt(rg(0, 6, 0, 60), {"wrapStrategy": "WRAP", "verticalAlignment": "MIDDLE",
                                  "textFormat": {"fontFamily": "Arial", "fontSize": 10, "foregroundColor": ce.TEXTO}}, "wrapStrategy,verticalAlignment,textFormat"),
            fmt(rg(0, 1, 0, 1), {"textFormat": {"bold": True, "fontSize": 15, "fontFamily": "Arial", "foregroundColor": ce.NAVY}}, "textFormat"),
            {"mergeCells": {"range": rg(0, 3, 1, 2), "mergeType": "MERGE_ALL"}},
            fmt(rg(0, 3, 1, 2), {"textFormat": {"italic": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.GRIS_TXT}}, "textFormat"),
            fmt(rg(0, 3, 3, 4), {"backgroundColor": ce.NAVY, "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.BLANCO}},
                "backgroundColor,textFormat"),
            fmt(rg(4, 6, 3, 4), {"backgroundColor": ce.rgb("8A1C24"), "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial",
                                                                                   "foregroundColor": ce.BLANCO}}, "backgroundColor,textFormat"),
            fmt(rg(0, 1, 4, 40), {"textFormat": {"bold": True, "fontFamily": "Arial", "fontSize": 10, "foregroundColor": ce.NAVY}}, "textFormat"),
            {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 1, "endIndex": 2},
                                           "properties": {"pixelSize": 40}, "fields": "pixelSize"}},
            {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 4, "hideGridlines": True},
                                                      "tabColorStyle": {"rgbColor": ce.ORO}},
                                       "fields": "gridProperties(frozenRowCount,hideGridlines),tabColorStyle"}}]
    for i, a in enumerate([330, 380, 300, 20, 330, 120]):
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                   "properties": {"pixelSize": a}, "fields": "pixelSize"}})
    ss.batch_update({"requests": reqs})
    return ws


def construir(ss):
    ws = ss.add_worksheet(HOJA, rows=FN, cols=NCOL, index=0)
    sid = ws.id
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    k = kpis()
    ws.update(values=[["ATRASOS CASAS · SEGUIMIENTO"], [x for x, _ in k], [v for _, v in k],
                      [AYUDA]],
              range_name="A1:F4", value_input_option="USER_ENTERED")
    ws.update(values=[[F[n] if n in F else n for n, _, _, _ in COLS]], range_name=f"A6:{ce.col(NCOL - 1)}6",
              value_input_option="USER_ENTERED")
    reqs = [
        fmt(rg(0, NCOL, 0, FN), {"textFormat": {"fontFamily": "Arial", "fontSize": 10, "foregroundColor": ce.TEXTO},
                                 "verticalAlignment": "MIDDLE"}, "textFormat,verticalAlignment"),
        fmt(rg(0, 1, 0, 1), {"textFormat": {"bold": True, "fontSize": 15, "fontFamily": "Arial", "foregroundColor": ce.NAVY}}, "textFormat"),
        fmt(rg(0, 6, 1, 2), {"backgroundColor": ce.CREMA, "horizontalAlignment": "CENTER", "verticalAlignment": "BOTTOM", "wrapStrategy": "WRAP",
                             "textFormat": {"fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.GRIS_TXT}},
            "backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat"),
        fmt(rg(0, 6, 2, 3), {"backgroundColor": ce.CREMA, "horizontalAlignment": "CENTER",
                             "textFormat": {"bold": True, "fontSize": 16, "fontFamily": "Arial", "foregroundColor": ce.NAVY}},
            "backgroundColor,horizontalAlignment,textFormat"),
        fmt(rg(4, 5, 2, 3), {"numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0'}}, "numberFormat"),
        # el texto de ayuda: dentro de las columnas fijas (A–C), en varias líneas (si se desborda, se corta en la orilla fija)
        {"mergeCells": {"range": rg(0, 3, 3, 4), "mergeType": "MERGE_ALL"}},
        fmt(rg(0, 3, 3, 4), {"wrapStrategy": "WRAP", "verticalAlignment": "TOP",
                             "textFormat": {"italic": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.GRIS_TXT}},
            "wrapStrategy,verticalAlignment,textFormat"),
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 3, "endIndex": 4},
                                       "properties": {"pixelSize": 64}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 1, "endIndex": 2},
                                       "properties": {"pixelSize": 30}, "fields": "pixelSize"}},
        {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 6, "frozenColumnCount": 4,
                                                                                     "hideGridlines": True},
                                                  "tabColorStyle": {"rgbColor": ce.ORO}},
                                   "fields": "gridProperties(frozenRowCount,frozenColumnCount,hideGridlines),tabColorStyle"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 5, "endIndex": 6},
                                       "properties": {"pixelSize": 44}, "fields": "pixelSize"}},
        alto_renglones(sid),
    ]
    for i, (n, ancho, t, oculta) in enumerate(COLS):
        import mostrar_informativas as mi  # aquí adentro: ese módulo importa a este
        # «oculta» = informativa (07/12/2026): se ve, pero con encabezado azul claro (ver mostrar_informativas.py)
        color = ce.NAVY if t == "c" else (ce.PIZARRA if t == "m" else ce.rgb("5B6B7B"))
        if oculta:
            color = mi.AZUL_FONDO
        reqs.append(fmt(rg(i, i + 1, 5, 6), {"backgroundColor": color, "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE",
                                             "wrapStrategy": "WRAP",
                                             "textFormat": {"bold": not oculta, "fontSize": 8 if oculta else 9, "fontFamily": "Arial",
                                                            "foregroundColor": mi.AZUL_TEXTO if oculta else ce.BLANCO}},
                        "backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat"))
        reqs.append(fmt(rg(i, i + 1, 6, FN), {"backgroundColor": ce.BLANCO if t == "c" else ce.GRIS_CALC}, "backgroundColor"))
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                   "properties": {"pixelSize": ancho, "hiddenByUser": bool(oculta) and n not in mi.A_LA_VISTA},
                                                   "fields": "pixelSize,hiddenByUser"}})
    for n in ("Semana", "Avisé el", "Vence", "Entrada al estatus"):
        reqs.append(fmt(rg(I[n], I[n] + 1, 6, FN), {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"}, "horizontalAlignment": "CENTER"},
                        "numberFormat,horizontalAlignment"))
    for n in ["Multa ejecutivo", "Multa en total", "Multa"] + ["Cobro " + p.lower() for p in PUESTOS + ["Ejecutivo"]]:
        reqs.append(fmt(rg(I[n], I[n] + 1, 6, FN), {"numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0'}}, "numberFormat"))
    for n in ("Días a cobrar", "¿Contestaron?", "¿Se multa?", "Días que perdono", "Mandar a CH", "En CH", "Registrado en CH"):
        reqs.append(fmt(rg(I[n], I[n] + 1, 6, FN), {"horizontalAlignment": "CENTER"}, "horizontalAlignment"))
    reqs.append(fmt(rg(I["Lote"], I["Lote"] + 1, 6, FN), {"textFormat": {"bold": True, "fontFamily": "Arial", "fontSize": 10,
                                                                          "foregroundColor": ce.NAVY}}, "textFormat"))
    reqs.append(fmt(rg(I["Estado"], I["Estado"] + 1, 6, FN), {"textFormat": {"bold": True, "fontFamily": "Arial", "fontSize": 9}}, "textFormat"))

    reqs += validaciones(rg)

    def cf(n, formula, fondo, texto, negrita=True):
        return {"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rg(I[n], I[n] + 1, 6, FN)], "booleanRule": {
            "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": formula}]},
            "format": {"backgroundColor": ce.rgb(fondo), "textFormat": {"foregroundColor": ce.rgb(texto), "bold": negrita}}}}}}
    E = f"${C['Estado']}{F1}"
    for texto, fondo, tx in ESTADOS:
        reqs.append(cf("Estado", f'=LEFT({E};{len(texto)})="{texto}"', fondo, tx))
    M = f"${C['¿Se multa?']}{F1}"
    reqs += [cf("¿Se multa?", f'={M}="Sí"', "F8D7DA", "8A1C24"), cf("¿Se multa?", f'={M}="No"', "D4EDDA", "1E5E2E"),
             cf("¿Se multa?", f'={M}="Una parte"', "FFF1CC", "7A5600"),
             cf("Ejecutivo correcto", f'=${C["Ejecutivo correcto"]}{F1}<>""', "D7F0EE", "1E6B64"),
             cf("Días que perdono", f'=AND(${C["Días que perdono"]}{F1}<>"";${C["¿Se multa?"]}{F1}<>"Una parte")', "F8D7DA", "8A1C24"),
             cf("Mandar a CH", f'=AND(${C["Mandar a CH"]}{F1}=TRUE;${C["Estado"]}{F1}<>"Listo para CH")', "F8D7DA", "8A1C24"),
             cf("En CH", f'=${C["En CH"]}{F1}="ENVIADO"', "D4EDDA", "1E5E2E"),
             cf("En CH", f'=${C["En CH"]}{F1}="NO ENVIADO"', "FFF1CC", "7A5600")]
    vista = lambda titulo, formula: {"addFilterView": {"filter": {"title": titulo, "range": rg(0, NCOL, 5, FN), "filterSpecs": [
        {"columnIndex": I["Estado"], "filterCriteria": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": formula}]}}}]}}}
    reqs += [vista("Pendientes", f'=AND({E}<>"";LEFT({E};7)<>"Cerrado")'), vista("Listos para CH", f'={E}="Listo para CH"'),
             vista("Semana más reciente", f'=${C["Semana"]}{F1}=MAX(${C["Semana"]}${F1}:${C["Semana"]})'),
             {"setBasicFilter": {"filter": {"range": rg(0, NCOL, 5, FN)}}}]
    for i, (n, _, t, _) in enumerate(COLS):
        if t == "f":
            reqs.append({"addProtectedRange": {"protectedRange": {"range": rg(i, i + 1, 5, FN), "description": "Lo calcula la hoja",
                                                                  "editors": {"users": ce.EDITORES}}}})
    reqs.append({"addProtectedRange": {"protectedRange": {"range": rg(0, NCOL, 0, 6), "description": "Encabezados", "warningOnly": True}}})
    reqs += candados(rg)
    reqs += notas(sid)
    ss.batch_update({"requests": reqs})
    return ws


def notas(sid):
    """Las notas de los encabezados (renglón 6)."""
    return [{"updateCells": {"range": {"sheetId": sid, "startRowIndex": 5, "endRowIndex": 6, "startColumnIndex": I[n], "endColumnIndex": I[n] + 1},
                             "rows": [{"values": [{"note": t}]}], "fields": "note"}} for n, t in NOTAS.items()]


def formulas_para_ch(titulo):
    """(fórmula de A7, fórmula de R7) de «Para CH»: solo lotes «Listo para CH» con «Mandar a CH» palomeado.

    Ojo (07/12/2026): dentro de LET, IF(arreglo;"") NO se expande a todos los renglones (solo llena uno y el resto queda
    #N/A, que el IFERROR de afuera volvía «Nada palomeado para CH» en las columnas vacías). Las constantes por renglón
    van con MAP (vac, cte).
    """
    S = f"'{titulo}'!"
    col = lambda n: f"{S}{C[n]}{F1}:{C[n]}"
    bloques = []
    for p, nombre in [(x, x) for x in PUESTOS] + [("Ejecutivo", "Responsable (ejecutivo)")]:
        m = col("Cobro " + p.lower())
        bloques.append(f'IFERROR(FILTER(HSTACK({col(nombre)};{m};{col("Lote")};{col("Área")};{col("Semana")};{col("Tipo")});'
                       f'({col("Estado")}="Listo para CH")*({col("Mandar a CH")}=TRUE)*ISNUMBER({m})*({m}>0));HSTACK("";"";"";"";"";""))')
    mes = 'CHOOSE(MONTH(x);"ENERO";"FEBRERO";"MARZO";"ABRIL";"MAYO";"JUNIO";"JULIO";"AGOSTO";"SEPTIEMBRE";"OCTUBRE";"NOVIEMBRE";"DICIEMBRE")'
    sin_acentos = 'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER(ar);"Á";"A");"É";"E");"Í";"I");"Ó";"O");"Ú";"U")'
    formula = (
        f'=IFERROR(LET(tt;VSTACK({";".join(bloques)});u;FILTER(tt;CHOOSECOLS(tt;1)<>"");nm;CHOOSECOLS(u;1);'
        'uno;SEQUENCE(ROWS(u);1;1;0);vac;MAP(uno;LAMBDA(z;""));cte;LAMBDA(v;MAP(uno;LAMBDA(z;v)));mesde;LAMBDA(x;' + mes + ');'
        # depto: «Línea por área» si lo trae; si no, «Deptos CH» (comparando sin acentos ni espacios de más)
        'sa;LAMBDA(y;SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER(TRIM(y));"Á";"A");"É";"E");"Í";"I");"Ó";"O");"Ú";"U"));'
        f"kd;MAP('{ce.DEPTOS}'!$A$4:$A$400;LAMBDA(y;sa(y)));"
        f"dep;MAP(nm;LAMBDA(x;LET(da;IFERROR(VLOOKUP(x;{LIN}!$C$4:$D$60;2;FALSE);\"\");"
        f"IF(da<>\"\";da;IFERROR(INDEX('{ce.DEPTOS}'!$B$4:$B$400;MATCH(sa(x);kd;0));\"\")))));"
        'obs;MAP(CHOOSECOLS(u;6);CHOOSECOLS(u;3);LAMBDA(tp;lo;IF(tp="Incidencia";"INCIDENCIA";"ATRASO")&" EN PROCESO DE CASAS PREMIUM ("&lo&")"));'
        'lk;MAP(CHOOSECOLS(u;5);CHOOSECOLS(u;4);LAMBDA(s;ar;LET(vi;s+4;"ATRASOS CASAS PREMIUM | "&' + sin_acentos + '&" | "&'
        'IF(MONTH(s)=MONTH(vi);"DEL "&TEXT(s;"dd")&" AL "&TEXT(vi;"dd")&" DE "&mesde(vi)&" "&YEAR(vi);'
        '"DEL "&TEXT(s;"dd")&" DE "&mesde(s)&" AL "&TEXT(vi;"dd")&" DE "&mesde(vi)&" "&YEAR(vi)))));'
        'SORT(HSTACK(cte("CASAS PREMIUM");cte($B$2);vac;vac;nm;dep;CHOOSECOLS(u;2);cte($B$3);vac;vac;vac;vac;'
        'cte($B$4);obs;lk;vac);14;TRUE;5;TRUE));"Nada palomeado para CH")')
    lotes_f = (f'=IFERROR(SORT(UNIQUE(FILTER({col("Lote")};({col("Estado")}="Listo para CH")*({col("Mandar a CH")}=TRUE)*'
               f'ISNUMBER({col("Multa")})*({col("Multa")}>0))));"")')
    return formula, lotes_f


def para_ch(ss, hoja):
    """Renglones listos para pegar en « DESC. ATRASOS CASAS» (mismo orden de 16 columnas), una por persona multada."""
    ws = ss.add_worksheet(PARA_CH, rows=500, cols=20, index=1)
    formula, lotes_f = formulas_para_ch(hoja.title)
    ws.update(values=[["PARA DESCUENTOS CH", "", TEXTO_PARA_CH],
                      ["Analista que reporta", "<NOMBRE DE LA ANALISTA>"], ["Capturista", "VIREYDI MOCTEZUMA BONILLA"],
                      ["Descuento leyenda", "PENALIZACION DE CASAS PREMIUM"]], range_name="A1:C4", value_input_option="USER_ENTERED")
    ws.update(values=[CH_ENC + ["", "Lotes a marcar como registrados"]], range_name="A6:R6", value_input_option="USER_ENTERED")
    ws.update(values=[[formula]], range_name="A7", value_input_option="USER_ENTERED")
    ws.update(values=[[lotes_f]], range_name="R7", value_input_option="USER_ENTERED")
    ws.update(values=[[AVISO_DEPTO]], range_name="E4", value_input_option="USER_ENTERED")
    sid = ws.id
    rg = lambda c1, c2, r1, r2: {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2, "startColumnIndex": c1, "endColumnIndex": c2}
    fmt = lambda rango, f, campos: {"repeatCell": {"range": rango, "cell": {"userEnteredFormat": f}, "fields": "userEnteredFormat(" + campos + ")"}}
    reqs = [fmt(rg(0, 18, 0, 500), {"textFormat": {"fontFamily": "Arial", "fontSize": 10, "foregroundColor": ce.TEXTO}}, "textFormat"),
            fmt(rg(0, 1, 0, 1), {"textFormat": {"bold": True, "fontSize": 15, "fontFamily": "Arial", "foregroundColor": ce.NAVY}}, "textFormat"),
            fmt(rg(2, 3, 0, 1), {"wrapStrategy": "WRAP", "textFormat": {"italic": True, "fontSize": 9, "fontFamily": "Arial",
                                                                       "foregroundColor": ce.GRIS_TXT}}, "wrapStrategy,textFormat"),
            fmt(rg(0, 1, 1, 4), {"textFormat": {"bold": True, "fontFamily": "Arial", "fontSize": 9, "foregroundColor": ce.GRIS_TXT}}, "textFormat"),
            fmt(rg(1, 2, 1, 4), {"backgroundColor": ce.BLANCO, "borders": {s: {"style": "SOLID", "color": ce.APAGADO}
                                                                        for s in ("top", "bottom", "left", "right")}}, "backgroundColor,borders"),
            fmt(rg(0, 16, 5, 6), {"backgroundColor": ce.NAVY, "wrapStrategy": "WRAP", "horizontalAlignment": "CENTER",
                                  "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.BLANCO}},
                "backgroundColor,wrapStrategy,horizontalAlignment,textFormat"),
            fmt(rg(17, 18, 5, 6), {"backgroundColor": ce.ORO, "wrapStrategy": "WRAP",
                                   "textFormat": {"bold": True, "fontSize": 9, "fontFamily": "Arial", "foregroundColor": ce.BLANCO}},
                "backgroundColor,wrapStrategy,textFormat"),
            fmt(rg(6, 7, 6, 500), {"numberFormat": {"type": "NUMBER", "pattern": '"$"#,##0.00'}}, "numberFormat"),
            {"mergeCells": {"range": rg(2, 16, 0, 1), "mergeType": "MERGE_ALL"}},
            fmt(rg(4, 5, 3, 4), {"textFormat": {"bold": True, "fontFamily": "Arial", "fontSize": 10, "foregroundColor": ce.rgb("8A1C24")}}, "textFormat"),
            {"addConditionalFormatRule": {"index": 0, "rule": {"ranges": [rg(5, 6, 6, 500)], "booleanRule": {
                "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": '=AND($A7="CASAS PREMIUM";$F7="")'}]},
                "format": {"backgroundColor": ce.rgb("F8D7DA")}}}}},
            {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 6},
                                                      "tabColorStyle": {"rgbColor": ce.rgb("1E5E2E")}},
                                       "fields": "gridProperties(frozenRowCount),tabColorStyle"}},
            {"addProtectedRange": {"protectedRange": {"range": rg(0, 18, 5, 500), "description": "Se arma solo con fórmulas",
                                                      "warningOnly": True}}}]
    for i, a in enumerate([120, 230, 90, 90, 240, 170, 90, 210, 90, 80, 110, 90, 220, 330, 360, 120, 20, 170]):
        reqs.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                                                   "properties": {"pixelSize": a}, "fields": "pixelSize"}})
    ss.batch_update({"requests": reqs})
    return ws


def pasar_lotes(ss, ws):
    """Pruebas: los lotes del Evaluador detallado a la hoja simple (lo del sistema + lo que ya se había capturado)."""
    vieja = next((w for w in ss.worksheets() if w.id != ws.id and "Lote" in w.row_values(6) and "Dictamen" in w.row_values(6)), None)
    if not vieja:
        return 0
    v = vieja.get(f"A6:{ce.col(vieja.col_count - 1)}1000", value_render_option="UNFORMATTED_VALUE")
    enc = v[0]
    g = lambda f, h: (f[enc.index(h)] if h in enc and enc.index(h) < len(f) else "")
    filas = [f for f in v[1:] if str(g(f, "Lote")).strip()]
    dec = {"Se multa todo": "Sí", "Se justifica, no se multa": "No", "Se multa una parte": "Una parte"}
    salida = []
    for f in filas:
        o = {n: g(f, n) for n, _, t, _ in COLS if t == "m"}
        o["Avisé el"] = g(f, "Fecha de notificación")
        o["¿Contestaron?"] = "Sí" if g(f, "¿Respondió con justificación?") in ("Sí", "No") else ""
        o["¿Se multa?"] = dec.get(g(f, "Decisión de la analista"), "")
        o["Días que perdono"] = g(f, "Días cubiertos por la evidencia") if o["¿Se multa?"] == "Una parte" else ""
        o["Ejecutivo correcto"] = g(f, "Ejecutivo corregido")
        o["Comentario"] = g(f, "Observaciones")
        o["Registrado en CH"] = bool(str(g(f, "Estatus CH")).strip())
        salida.append(o)
    datos = []
    for n, _, t, _ in COLS:
        if t == "f":
            continue
        datos.append({"range": f"{C[n]}{F1}:{C[n]}{F1 + len(salida) - 1}", "values": [[o.get(n, "")] for o in salida]})
    if salida:
        ws.batch_update(datos, value_input_option="RAW")
    vieja.update_title("Evaluador detallado (ya no se usa)")
    return len(salida)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hoja", default=ce.HOJA_ID)
    ap.add_argument("--probar", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ss = ce.conectar(a.hoja)
    titulos = [w.title for w in ss.worksheets()]
    print(f"Sheet «{ss.title}» · pestañas: {titulos}")
    if HOJA in titulos:
        sys.exit(f"Ya existe «{HOJA}»: no hago nada.")
    if a.probar:
        return
    ce.deptos(ss)                                           # lista de nombres para «Ejecutivo correcto» y deptos de CH
    if JUST not in titulos:
        justificaciones(ss)
    el.pestanas(ss)                                         # «Listas» (para «Área») y «Eliminados»
    ss.worksheet(el.LISTAS).update(values=[[evi.url_de(a.hoja)]], range_name="B1", value_input_option="RAW")   # web app (evidencia)
    ws = construir(ss)
    n = pasar_lotes(ss, ws)
    para_ch(ss, ws)
    rv.agregar_columna(ss)                                  # «Desde (relevo)» en «Línea por área»
    hi.crear(ss, ce)                                        # «Histórico»: lo cerrado que pasa el sistema
    # a la vista solo lo de Silvia; lo demás se oculta (no se borra)
    reqs = [{"updateSheetProperties": {"properties": {"sheetId": w.id, "hidden": w.title not in VISIBLES}, "fields": "hidden"}}
            for w in ss.worksheets()]
    ss.batch_update({"requests": reqs})
    print(f"Listo: «{HOJA}» con {n} lote(s) y «{PARA_CH}». Visibles: {sorted(VISIBLES)}")


if __name__ == "__main__":
    main()
