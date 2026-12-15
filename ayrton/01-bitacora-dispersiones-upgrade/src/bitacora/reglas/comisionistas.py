"""2. Comisionistas: cuántos (4 o 5 según la fecha de jurídico) y quiénes (DIRECTORIO GERENTES)."""

from __future__ import annotations

from ..fuentes.base import norm
from ..modelo import Etiqueta, Hallazgo


def _mismo(a: str, b: str) -> bool:
    """Mismo nombre si coinciden las primeras palabras (al menos 2) del nombre más corto."""
    x, y = a.split(), b.split()
    n = min(len(x), len(y))
    return n >= 2 and x[:n] == y[:n]


def validar_puesto(directorio, puesto: str, nombre_crm: str, fecha) -> tuple[str, str]:
    """Devuelve (estado, correcto). estado: ok | sin_dato | no_en_directorio | mal."""
    c = norm(nombre_crm)
    if not c or not fecha or c in ("NO REGISTRADO", "NA"):
        return "sin_dato", ""
    suyos = [p for p in directorio if p.puesto == puesto and _mismo(p.nombre, c)]
    if not suyos:
        return "no_en_directorio", ""
    if any(p.inicio <= fecha <= p.fin for p in suyos):
        return "ok", ""
    sedes = {p.sede for p in suyos}
    correctos = [p for p in directorio if p.puesto == puesto and p.sede in sedes and p.inicio <= fecha <= p.fin]
    return "mal", " / ".join(f"{p.nombre_original} ({p.sede})" for p in correctos) or "nadie en el directorio (¿vacante?)"


# Región de subdirector que agrupa las sedes de gerente del DIRECTORIO GERENTES (cada subdirector cubre dos sedes).
REGION_SUBDIRECTOR = {"SAN LUIS POTOSÍ": "SLP-LEON", "LEÓN": "SLP-LEON", "CDMX": "CDMX - QRO", "QUERÉTARO": "CDMX - QRO",
                      "MÉRIDA": "MERIDA-CANCUN", "CANCUN": "MERIDA-CANCUN"}


# Sede del panel del CRM → sede de gerentes del DIRECTORIO (las que no coinciden al quitar acentos).
SEDE_PANEL = {"CIUDAD DE MEXICO": "CDMX", "PENINSULA": "MERIDA"}


def _sin_acentos(t: str) -> str:
    import unicodedata
    return unicodedata.normalize("NFKD", norm(t)).encode("ascii", "ignore").decode()


def gerente_de_la_sede(directorio, sede_panel: str, fecha) -> str:
    """Gerente(s) de la sede DEL LOTE a la fecha. CYCH-031 (Bere, 24-nov): en el CRM estaba Fernando, gerente de
    Querétaro hasta mar-2024; el lote es de San Luis Potosí, así que tocaba Ana Karen (no la sucesora de Fernando)."""
    s = _sin_acentos(sede_panel)
    s = SEDE_PANEL.get(s, s)
    return " / ".join(f"{p.nombre_original} ({p.sede})" for p in directorio
                      if p.puesto == "GERENTE" and _sin_acentos(p.sede) == s and p.inicio <= fecha <= p.fin)


def validar_subdirector(directorio, gerente_crm: str, estado_g: str, correcto_g: str, sub_crm: str, fecha) -> tuple[str, str]:
    """Como validar_puesto, pero el subdirector correcto es el de la REGIÓN del gerente del lote a la fecha de jurídico.
    ALMH-029 (Bere, 24-nov): en el CRM estaba Fernando Álvarez, que en esa fecha era subdirector de CDMX-QRO; la
    gerente era de León, así que tocaba Abel Ramírez (SLP-LEON). validar_puesto solo veía que Fernando era subdirector
    en ALGUNA sede. Si no se sabe la región, o el directorio aún no la cubría en esa fecha (registra subdirectores desde
    mar-2025), se usa validar_puesto."""
    s = norm(sub_crm)
    if not s or not fecha or s in ("NO REGISTRADO", "NA"):
        return "sin_dato", ""
    g = norm(gerente_crm)
    gerentes = [p for p in directorio if p.puesto == "GERENTE" and p.inicio <= fecha <= p.fin
                and (_mismo(p.nombre, g) if estado_g == "ok" else estado_g == "mal" and p.nombre_original in correcto_g)]
    regiones = {REGION_SUBDIRECTOR.get(p.sede) for p in gerentes}
    if len(regiones) == 1 and None not in regiones:
        r = regiones.pop()
        de_la_region = [p for p in directorio if p.puesto == "SUBDIRECTOR" and p.sede == r]
        esperados = [p for p in de_la_region if p.inicio <= fecha <= p.fin]
        if esperados and min(p.inicio for p in de_la_region) <= fecha:
            if any(_mismo(p.nombre, s) for p in esperados):
                return "ok", ""
            return "mal", " / ".join(f"{p.nombre_original} ({p.sede})" for p in esperados)
    return validar_puesto(directorio, "SUBDIRECTOR", sub_crm, fecha)


ROL_ASESOR = "7"   # id_rol del asesor en la ventana del CRM (salidas/evidencia.PUESTOS)


def _mismo_nombre(a: str, b: str) -> bool:
    """Misma persona si comparten al menos 2 palabras (sin acentos): tolera segundo nombre o apellido de más."""
    x, y = set(_sin_acentos(a).split()), set(_sin_acentos(b).split())
    return len(x & y) >= 2


def asesor_vs_control(e):
    """Bere (25-nov): el asesor correcto es el «ASIGNADO A» del Control. Si no coincide con el de la ventana, se manda
    correo a Ventas para confirmar comisionistas (y si uno está inactivo, con autorización de Alejandro González)."""
    asignado = str((e.control or {}).get("asignado") or "").strip()
    asesores = [c.nombre for c in e.comisionistas if c.puesto == ROL_ASESOR and c.nombre]
    if len([w for w in _sin_acentos(asignado).split() if w.isalpha()]) < 2:   # vacío, «*», «#N/A»…: no hay dato
        return None
    if not asesores or any(_mismo_nombre(a, asignado) for a in asesores):
        return None
    return Hallazgo("comisionistas", Etiqueta.VENTAS,
                    f"ASESOR NO COINCIDE CON EL CONTROL: en CRM {' / '.join(asesores)}, en Control (ASIGNADO A) {asignado}; "
                    f"CORREO A VENTAS PARA CONFIRMACIÓN DE COMISIONISTAS (si uno está inactivo, con autorización de "
                    f"Alejandro González)")


def comisionistas(e, ctx):
    if not e.panel:   # lo resuelve fuera_del_panel (YA DISPERSADO)
        return None
    # Conteo 4/5 y directorio de gerentes/subdirectores son reglas SOLO de Upgrade (Ayrton, 23-nov):
    # en primera venta (VENTAS) cobran los comisionistas de la venta original.
    if e.tipo_dispersion == "VENTAS":
        return None
    if not e.fecha_juridico:
        if e.en_espera:   # la nota ya la pone primera_comision si tampoco está en el reporte
            return None if e.primera_comision_liquidada is None else Hallazgo(
                "comisionistas", motivo="UPGRADE RECIENTE (ESTATUS {st}) SIN SALDO: AÚN NO PASA A JURÍDICO NI APARECE EN EL REPORTE DE VENTAS. COMISIONISTAS Y 1ER COMISIÓN SE VALIDAN CUANDO AVANCE DE ESTATUS".format(st=e.estatus_contratacion))
        if e.juridico_sin_reconocer:   # 10-dic: Jurídico sí actuó, pero con un paso que el motor no reconoce
            m = max(e.juridico_sin_reconocer, key=lambda x: x.get("fechaEstatus") or "")
            return Hallazgo("comisionistas", revisar=(
                f"hay un movimiento de Jurídico que el motor no reconoce como fecha de jurídico: «{m.get('movimiento', '')}» "
                f"del {str(m.get('fechaEstatus') or '')[:10]} ({m.get('nombreUsuario', '')}); si es el contrato, esa es la "
                "fecha: validar comisionistas con ella y avisar para ajustar el motor"))
        return Hallazgo("comisionistas", revisar="sin fecha de jurídico: no se pueden validar comisionistas")
    f = e.fecha_juridico.date()
    out = []
    zb = e.fecha_juridico_bere
    zb = zb.date() if hasattr(zb, "date") else zb
    if zb and abs((zb - f).days) > 1:
        # Lotes con más de un proceso (reestructura vieja y nueva): se usa la fecha MÁS RECIENTE (Ayrton, 23-nov).
        out.append(Hallazgo("comisionistas", motivo=f"fecha de jurídico: se usó la más reciente ({f}); Bere tenía {zb}"))
    esperados = 5 if f >= ctx.config.fecha_cinco_comisionistas else 4
    if e.comisionistas and len(e.comisionistas) < esperados:
        # Bere (24 y 25-nov; CYCH-031, ACEH-063): si falta un comisionista, la coordinadora lo agrega desde su panel de
        # incidencias -> MODIFICACIÓN CONTRALORÍA, diciendo quién falta cuando se sabe.
        falta = ("ALEJANDRO GONZÁLEZ DÁVALOS (DIRECTOR DE PROYECTOS ESPECIALES)"
                 if esperados == 5 and not any("GONZALEZ DAVALOS" in _sin_acentos(c.nombre) for c in e.comisionistas)
                 else "UN COMISIONISTA")
        out.append(Hallazgo("comisionistas", Etiqueta.MODIFICACION_CONTRALORIA,
                            f"FALTA COMISIONISTA: {falta}; la ventana trae {len(e.comisionistas)} y por fecha de jurídico "
                            f"({f}) deben ser {esperados}"))
    elif e.comisionistas and len(e.comisionistas) > esperados:
        out.append(Hallazgo("comisionistas", revisar=f"la ventana trae {len(e.comisionistas)} comisionistas y por fecha de jurídico ({f}) deberían ser {esperados}"))
    estado, correcto = validar_puesto(ctx.directorio, "GERENTE", e.panel.get("gerente", ""), f)
    if estado == "mal":
        alt = gerente_de_la_sede(ctx.directorio, str(e.panel.get("sede") or ""), f)
        if alt and alt != correcto:
            nombres = [x.split(" (")[0] for x in alt.split(" / ")]
            if all(n in correcto for n in nombres):
                correcto = alt   # la sede del lote decide entre los candidatos (EBAH-137)
            else:
                # La sede del CRM a veces es la oficina que vendió (lotes de Cancún vendidos en QRO/CDMX), así que no
                # se elige a ciegas: se dan las dos opciones para que Bere confirme.
                correcto = f"{alt} [SEDE DEL LOTE EN CRM] O {correcto} [SEDE DEL GERENTE DEL CRM], CONFIRMAR"
    estado_g, correcto_g = estado, correcto
    vacante = "vacante" in correcto or "SIN GERENTE" in correcto.upper()   # el directorio lo escribe como "SIN GERENTE"
    if estado == "mal" and vacante:
        # Indicación de Bere (20-nov, ALRH-029): si el puesto estaba vacante, se sube ticket a TI.
        out.append(Hallazgo("comisionistas", Etiqueta.TICKET,
                            f"no había gerente en el directorio a la fecha de jurídico {f} (vacante); en CRM está "
                            f"{e.panel.get('gerente')}: subir ticket a TI"))
    elif estado == "mal":
        out.append(Hallazgo("comisionistas", Etiqueta.MODIFICACION_CONTRALORIA,
                            f"GERENTE CORRECTO: {correcto} según directorio a la fecha de jurídico {f}; en CRM está {e.panel.get('gerente')}"))
    elif estado == "no_en_directorio":
        out.append(Hallazgo("comisionistas", revisar=f"el gerente {e.panel.get('gerente')} no aparece en el directorio"))
    estado, correcto = validar_subdirector(ctx.directorio, e.panel.get("gerente", ""), estado_g, correcto_g,
                                           e.panel.get("subdirector", ""), f)
    vacante = "vacante" in correcto or "SIN SUBDIRECTOR" in correcto.upper()
    if estado == "mal" and vacante:
        out.append(Hallazgo("comisionistas", Etiqueta.TICKET,
                            f"no había subdirector en el directorio a la fecha de jurídico {f} (vacante); en CRM está "
                            f"{e.panel.get('subdirector')}: subir ticket a TI"))
    elif estado == "mal":
        # Bere (18-nov, 1:24–1:27): Abel → Alan según la fecha de jurídico y el directorio; la coordinadora lo
        # corrige desde su panel de incidencias: MODIFICACIÓN CONTRALORÍA, «subdirector correcto».
        out.append(Hallazgo("comisionistas", Etiqueta.MODIFICACION_CONTRALORIA,
                            f"SUBDIRECTOR CORRECTO: {correcto} según directorio a la fecha de jurídico {f}; en CRM está "
                            f"{e.panel.get('subdirector')}"))
    # Asesor vs Control al final: si ya hay una corrección concreta (MODIFICACIÓN / TICKET), esa decide y la diferencia
    # del asesor va como nota para la misma revisión (SABH-031: subdirector mal + asesor distinto).
    h = asesor_vs_control(e)
    if h:
        if any(x.etiqueta for x in out):
            h = Hallazgo("comisionistas", motivo=h.motivo)
        out.append(h)
    return out
