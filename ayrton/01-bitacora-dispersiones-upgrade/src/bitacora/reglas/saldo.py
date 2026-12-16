"""5. ¿Hay dinero nuevo? Disponible de la ventana + regla del folio + anticipo + dinero atorado.

Reglas confirmadas por Bere (junta del 20-nov-2026, docs/2026-11-20 - DUDAS EN DISPERSIONES UPGRADE):
- Dinero nuevo = lo que el CRM cuenta como tal (pagos con folio distinto al del traspaso). Lo que el
  cliente pagó entre la corrida y el ingreso a ventanilla, Admon lo mete al traspaso interno con el
  mismo folio y NO cuenta. No se sube ticket por eso (TI siempre responde lo mismo): SIN SALDO + nota.
- No contratado (estatus 9–14): solo se dispersa si el disponible cubre el anticipo COMPLETO.
- Contratado (estatus 15): se dispersa lo que haya, aunque sea poco.
"""

from ..modelo import Etiqueta, Hallazgo
from .base import pesos


def saldo_ventas(e, ctx):
    """Dispersión VENTAS (primera venta): disponible real = Neodata − total pagado (panel Totales lote:
    lo que pagaron los ejecutivos senior + lo dispersado en este lote, incluida la empresa). Todo el
    dinero nuevo se paga, sin importar el estatus (Bere, 20-nov; CINC-035: 221,550.56 − 214,271.18)."""
    v, tol = e.ventana, ctx.config.tolerancia_pesos
    if not v.con_totales:
        return Hallazgo("saldo", Etiqueta.REVISAR, revisar="dispersión VENTAS sin los datos de Totales lote en la descarga: "
                                                           "calcular a mano Neodata − total pagado")
    real = v.disponible_real
    cuenta = (f"Neodata {pesos(v.aportado)} − pagado {pesos(v.total_pagado)} "
              f"(1ª venta {pesos(v.pagado_primera_venta)} + este lote {pesos(v.pagado_lote)})")
    otros = e.reubicada_de
    if otros:
        # Reubicación desde otro lote (26-nov). Bere NO suma el traspaso: disponible = Neodata del lote NUEVO − todo lo
        # pagado de 1ª venta (lote viejo + este lote). Coincide con 13 de sus 17 notas («sin saldo» en GRAH-077,
        # DUIH-047, CIDH-089…; DUIH-047: «NO ESTÁ HACIENDO EL CÁLCULO CORRECTO»). El CRM ofrece Neodata nuevo − lo
        # pagado en ESTE lote (cuadra al centavo en 8 lotes): no resta lo pagado en el lote viejo.
        # Mismo criterio que Upgrade: el CRM reparte de más y no hay dinero → SIN SALDO + nota; hay dinero → TICKET.
        cuenta = (f"Neodata lote nuevo {pesos(v.aportado)} − pagado {pesos(v.total_pagado)} (lote viejo "
                  f"{pesos(v.pagado_primera_venta)} + este lote {pesos(v.pagado_lote)})")
        if real <= tol:
            crm = (f"; EL CRM OFRECE {pesos(v.disponible)} PORQUE NO RESTA LO PAGADO EN EL LOTE VIEJO ({', '.join(otros)})"
                   if v.disponible > tol else "")
            return Hallazgo("saldo", Etiqueta.SIN_SALDO,
                            f"1ER COMISION EN PROCESO DE PAGO / SIN SALDO PARA DISPERSAR: {cuenta} = {pesos(real)}{crm}")
    # LAMH-098: la cuenta está en Neodata con otro nombre (-C2). No aplica a reubicaciones: ahí es normal que el lote
    # nuevo aún no tenga pagos (el dinero viene en el traspaso).
    if not otros and v.aportado <= tol and v.total_pagado > tol:
        # El catálogo de contratos de Neodata dice por qué (LAMH-098: solo existen -C1 y -C2, los dos cancelados).
        from ..fuentes.neodata_catalogo import explicar_neodata_en_cero
        porque = (explicar_neodata_en_cero(e.lote, e.contratos_neodata)
                  or "la cuenta no aparece en Neodata con este nombre (¿otra nomenclatura, p. ej. -C2, o lote cancelado?)")
        return Hallazgo("saldo", Etiqueta.REVISAR, revisar=f"Neodata en $0 para este lote y ya se pagaron "
                                                           f"{pesos(v.total_pagado)}: {porque}")
    if real < -tol:
        return Hallazgo("saldo", Etiqueta.REVISAR, revisar=f"lo pagado supera a Neodata: {cuenta} = {pesos(real)}; "
                                                           f"revisar en Comisiones › Totales lote")
    if real <= tol:
        return Hallazgo("saldo", Etiqueta.SIN_SALDO, f"1ER COMISION EN PROCESO DE PAGO / SIN SALDO PARA DISPERSAR: {cuenta}")
    falta = sum(c.pendiente for c in e.comisionistas)
    if e.primera_comision_liquidada and falta <= tol:
        # El Reporte de ventas marca "liquidada" cuando la fila del panel trae la comisión en $0, no cuando ya se pagó
        # (71/71 VENTAS, 23-nov). Si la VENTANITA sí trae el reparto con pendiente, el $0 del panel es cosmético y se
        # dispersa normal (Ayrton lo verificó en el CRM el 25-nov con ANDH-012: Normal 13,267.18 + Empresa 20% 3,316.80
        # = Neodata; deja dispersar; Bere: «TODO OK, SE PUEDE DISPERSAR»). Solo si la ventanita tampoco tiene
        # comisión pendiente es incidencia de sistemas.
        return Hallazgo("saldo", Etiqueta.TICKET,
                        f"PANEL SIN COMISION REGISTRADA (EL REPORTE LA MARCA LIQUIDADA Y LA VENTANITA NO TRAE COMISION "
                        f"PENDIENTE); HAY {pesos(real)} PARA DISPERSAR "
                        f"({cuenta}): SUBIR TICKET A TI PARA QUE VUELVA A REGISTRAR LA COMISION")
    if e.comisionistas and falta <= tol and v.disponible <= tol:
        # KAUH-110 (26-nov): ya no se debe nada de 1ª venta y el CRM no reparte nada: no es CRM inflado, la 1ª venta
        # está completa. Bere: «COMISION DE 1ER VENTA YA SE LIQUIDO, PASAR A LIQUIDADAS PARA QUE DETONE A LOS
        # COMISIONISTAS UPGRADE». Quién la pasa a liquidadas no está documentado: queda en REVISAR con la nota.
        return Hallazgo("saldo", Etiqueta.REVISAR,
                        revisar=f"1ª venta ya liquidada (los comisionistas no tienen pendiente y el CRM no reparte nada; "
                                f"{cuenta} = {pesos(real)}): pasar a liquidadas para que detone a los comisionistas Upgrade")
    if abs(v.disponible - real) > max(5.0, tol):
        # Bere (20-nov, 1:17–1:19): «si el sistema estuviera correcto… me los estuviera dividiendo de manera correcta,
        # pues yo los disperso»; si no, «no podemos dispersarla porque no me está haciendo el cálculo correcto… subí
        # ticket» (CINC-035: el CRM repartía $81,532 con $7,279 reales). El botón reparte lo que dice el CRM.
        return Hallazgo("saldo", Etiqueta.TICKET,
                        f"1ER COMISION EN PROCESO DE PAGO / HAY {pesos(real)} REALES PARA DISPERSAR PERO EL CRM REPARTE "
                        f"{pesos(v.disponible)}: NO DISPERSAR, SUBIR TICKET A TI PARA QUE CORRIJA EL CALCULO ({cuenta})")
    return Hallazgo("saldo", motivo=f"1ER COMISION EN PROCESO DE PAGO / SE DISPERSA UNA PARTE: HAY DISPONIBLE PARA DISPERSAR "
                                    f"{pesos(real)} ({cuenta}); el CRM lo reparte bien")


def saldo(e, ctx):
    v = e.ventana
    if v is None:
        # El CRM no pone botón de dispersión en algunas filas, y sin botón no hay ventanita (ni para Bere ni para
        # el Downloader, que se las salta con un aviso). Revisado el 23-nov con los 7 lotes sin ventanita.
        p = e.panel or {}
        if str(p.get("enMaderasFlex")) == "1":
            return Hallazgo("saldo", motivo="MADERAS FLEX: EL CRM NO MUESTRA BOTÓN DE DISPERSIÓN (SIN VENTANITA)")
        if "id_sede" in p and not p["id_sede"]:
            return Hallazgo("saldo", Etiqueta.TICKET,
                            "SIN SEDE EN CRM: NO APARECE EL BOTÓN DE DISPERSIÓN (SIN VENTANITA), PEDIR A TI QUE CAPTUREN LA SEDE")
        return Hallazgo("saldo", revisar="no hay ventana del CRM descargada para este lote")
    if e.tipo_dispersion == "VENTAS":
        return saldo_ventas(e, ctx)
    tol = ctx.config.tolerancia_pesos
    # Reubicación con datos limpios: el CRM a veces pone como disponible la comisión completa aunque el dinero nuevo
    # sea menor. Bere (24-nov, ALMH-029 / HUAH-066 / COAH-008): «SUBIR TICKET PARA QUE SE AJUSTE A PAGAR LO DISPONIBLE».
    # Descuadre por traspasos internos (Bere, 25-nov; EVEH-035; TI ticket 159332): lo ya dispersado en el lote supera lo
    # que el cliente ha aportado en Neodata. El CRM lo muestra como «DISPERSIÓN BLOQUEADA: LA VENTA NO CUADRA».
    if v.con_totales and v.pagado_lote > v.aportado + max(5.0, tol):
        return Hallazgo("saldo", Etiqueta.SIN_SALDO,
                        f"SIN SALDO UPGRADE PARA DISPERSAR: DESCUADRE, LO DISPERSADO ({pesos(v.pagado_lote)}) SUPERA LO "
                        f"APORTADO EN NEODATA ({pesos(v.aportado)}); SE ESTABILIZA CUANDO EL CLIENTE APORTE (TI, TICKET 159332)")
    dn = e.dinero_nuevo_reubicacion
    if dn is not None and v.disponible > tol:
        cuenta = f"Neodata {pesos(v.aportado)} − traspaso {pesos(v.enganche)} = {pesos(dn)}"
        if dn <= tol:
            return Hallazgo("saldo", Etiqueta.SIN_SALDO, f"SIN SALDO UPGRADE PARA DISPERSAR: el CRM muestra "
                                                         f"{pesos(v.disponible)} pero no hay dinero nuevo ({cuenta})")
        parte = e.parte_por_cubrir
        if not e.contratado and parte and dn < parte[1] - 1:
            # Bere 24-nov (NOGH-083): «no cuenta con saldo… se traspasaron 39,799.04, en Neodata 43,748.33 y el anticipo
            # de la comisión es de $7,655.88». Sin contratar, el dinero REAL tiene que cubrir la parte completa.
            return Hallazgo("saldo", Etiqueta.SIN_SALDO,
                            f"SIN SALDO UPGRADE PARA DISPERSAR: no contratado (estatus {e.estatus_contratacion or '?'}) y el "
                            f"dinero nuevo no cubre el {parte[0]} de {pesos(parte[1])} ({cuenta}; el CRM muestra "
                            f"{pesos(v.disponible)})")
        if v.disponible > dn + max(5.0, tol):
            return Hallazgo("saldo", Etiqueta.TICKET,
                            f"HAY {pesos(dn)} REALES PARA DISPERSAR PERO EL CRM REPARTE {pesos(v.disponible)}: NO DISPERSAR, "
                            f"SUBIR TICKET PARA QUE SE AJUSTE A PAGAR LO DISPONIBLE ({cuenta})")
    out = []
    nuevos =[d for d in e.depositos if not d.cuenta_anterior]
    repetidos = sorted({d.folio for d in nuevos if d.folio_tambien_en_anterior})

    # Regla del folio: el sobrante de un recibo del traspaso no es dinero nuevo.
    if v.disponible <= tol:
        out.append(Hallazgo("saldo", Etiqueta.SIN_SALDO, "CRM sin saldo por dispersar (disponible $0)"))
    elif repetidos and all(d.folio_tambien_en_anterior for d in nuevos):
        out.append(Hallazgo("saldo", Etiqueta.SIN_SALDO,
                            f"el CRM muestra {pesos(v.disponible)} pero todo el dinero de la cuenta nueva sale del folio "
                            f"del traspaso ({', '.join(repetidos)}): no es dinero nuevo"))
    elif repetidos:
        # Folio mixto (NINH-004): el CRM ya cuenta solo los folios distintos; su disponible es el bueno.
        en_plan_nuevo: dict[str, float] = {}
        for p in e.pagos:
            if p.plan_nuevo:
                en_plan_nuevo[p.folio] = en_plan_nuevo.get(p.folio, 0) + p.capital
        del_folio = sum(en_plan_nuevo.get(f, 0) for f in repetidos)
        out.append(Hallazgo("saldo", motivo=f"el traspaso corresponde al mismo folio ({', '.join(repetidos)}): "
                                            f"{pesos(del_folio)} pagados con ese folio no cuentan como dinero nuevo; "
                                            f"el CRM solo cuenta los folios nuevos ({pesos(v.disponible)})"))

    # Regla general: solo se dispersa cuando el dinero nuevo cubre COMPLETA la parte que toca (anticipo o
    # segunda mitad). Excepción: contratado (15), se dispersa lo que caiga. Siempre con tope en la comisión.
    parte, falta = e.parte_por_cubrir or ("", None)
    pend = e.comision_pendiente
    if v.disponible > tol and pend is not None and pend <= tol:
        out.append(Hallazgo("saldo", Etiqueta.REVISAR, revisar=f"la comisión ya está pagada completa y el CRM muestra "
                                                               f"{pesos(v.disponible)} por dispersar"))
    elif v.disponible > tol and e.por_dispersar > tol and e.por_dispersar < v.disponible - tol:
        out.append(Hallazgo("saldo", motivo=f"se dispersan {pesos(e.por_dispersar)} de los {pesos(v.disponible)} del CRM: "
                                            + ("es lo que falta de la comisión" if e.contratado or e.por_dispersar >= pend - tol
                                               else f"sin contratar solo se paga el {parte} completo")))
    if v.disponible > tol and not e.contratado and falta is not None and falta > tol and v.disponible < falta - tol:
        out.append(Hallazgo("saldo", Etiqueta.SIN_SALDO,
                            f"no contratado (estatus {e.estatus_contratacion or '?'}) y no alcanza a cubrir el {parte}: "
                            f"disponible {pesos(v.disponible)} de {pesos(falta)}, faltan {pesos(falta - v.disponible)}"))
    elif v.disponible > tol and e.contratado:
        out.append(Hallazgo("saldo", motivo="contratado (estatus 15): se dispersa lo que haya"))

    # Dinero que se comió el traspaso: pagos entre la corrida y el ingreso a ventanilla que Admon metió
    # al traspaso interno con el mismo folio (el cliente creía que ya pagaba Upgrade). El CRM no los cuenta.
    if v.atorado > tol and not nuevos:
        out.append(Hallazgo("saldo", motivo=f"Neodata no ha abierto la cuenta nueva: {pesos(v.atorado)} pagados después del "
                                            f"traspaso siguen en la cuenta anterior (TI, ticket 159231: es un traspaso por ajuste "
                                            f"de nomenclatura y se irá corrigiendo)"))
    else:
        a = e.absorbido_traspaso
        if a and a[2] > tol:
            real, reconocido, absorbido = a
            traspaso = (e.control or {}).get("traspaso") or v.enganche
            out.append(Hallazgo("saldo", motivo=f"dinero nuevo real {pesos(real)} (Neodata {pesos(v.aportado)} − traspaso "
                                                f"{pesos(traspaso)}); el CRM solo reconoce {pesos(reconocido)}: {pesos(absorbido)} "
                                                f"absorbidos por el traspaso interno (pagos entre la corrida y el ingreso a "
                                                f"ventanilla, mismo folio){fechas_traspaso(e)}; no cuentan como dinero nuevo"))
        elif a is None and v.atorado > tol:   # sin el total de Neodata: cuenta anterior − enganche
            out.append(Hallazgo("saldo", motivo=f"{pesos(v.atorado)} quedaron dentro del traspaso interno (pagos entre la corrida y el "
                                                f"ingreso a ventanilla; cuenta anterior − enganche){fechas_traspaso(e)}: "
                                                f"no cuentan como dinero nuevo"))
    return out


def fechas_traspaso(e) -> str:
    """'; corrida 05-08-2026, ventanilla 10-09-2026 (36 días)' desde el Control UPGRADE, si está."""
    c = e.control or {}
    corrida, ventanilla = c.get("corrida"), c.get("ventanilla")
    if not corrida and not ventanilla:
        return ""
    partes = [f"corrida {corrida:%d-%m-%Y}" if corrida else "", f"ventanilla {ventanilla:%d-%m-%Y}" if ventanilla else ""]
    dias = f" ({(ventanilla - corrida).days} días)" if corrida and ventanilla else ""
    return "; " + ", ".join(x for x in partes if x) + dias
