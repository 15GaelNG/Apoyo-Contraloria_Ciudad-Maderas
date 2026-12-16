"""Una prueba por regla, con los números de los casos reales que ya validamos a mano.

Ninguna prueba lee descargas ni toca Google: los expedientes se arman aquí.
"""

from datetime import date, datetime
from pathlib import Path

import pytest

from bitacora.config import Config
from bitacora.fuentes.bitacora_bere import Puesto
from bitacora.hojas import Libro, PestanaProtegida
from bitacora.modelo import Comisionista, Deposito, Etiqueta, Expediente, Pago, Ventana
from bitacora.motor import decision_de_bere, evaluar
from bitacora.reglas.base import Contexto

CFG = Config(asignados=("AYRTON",), bitacora_bere=Path("."), descargas=Path("."), llave_google=Path("."),
             cliente_oauth=Path("."), token_lectura=Path("."), correo_lectura="", salida=Path("."), sheet_id="", bere_sheet_id="", no_tocar=("18 NOVIEMBRE 2026",),
             fecha_cinco_comisionistas=date(2024, 3, 10), factor_superficie=1.05, tolerancia_pesos=1.0)

DIRECTORIO = [
    Puesto("SAN LUIS POTOSÍ", "ANA UNO PRUEBA", "ANA UNO PRUEBA", "GERENTE", date(2024, 4, 8), date(2025, 12, 31)),
    Puesto("SAN LUIS POTOSÍ", "BETO DOS PRUEBA", "BETO DOS PRUEBA", "GERENTE", date(2026, 1, 1), date(2026, 10, 25)),
    Puesto("MÉRIDA", "CARLA TRES PRUEBA", "CARLA TRES PRUEBA", "GERENTE", date(2026, 2, 14), date(2026, 9, 15)),
    Puesto("MÉRIDA", "DIEGO CUATRO PRUEBA", "DIEGO CUATRO PRUEBA", "GERENTE", date(2026, 9, 24), date(2099, 12, 31)),
]
CTX = Contexto(CFG, DIRECTORIO)


def reparto(total: float, abonado: float = 0.0) -> list[Comisionista]:
    """Reparto 0.6% en 5 comisionistas (25/10/10/10/5 de cada 60)."""
    partes = [("7", 25), ("3", 10), ("2", 10), ("2", 10), ("1", 5)]
    return [Comisionista(rol, f"PERSONA {i}", p / 60, total * p / 60, abonado * p / 60, total * p / 60 - abonado * p / 60)
            for i, (rol, p) in enumerate(partes)]


def exp(**kw) -> Expediente:
    """Expediente base 'todo bien' (gerente correcto, 1ª comisión liquidada); cada prueba cambia lo suyo."""
    base = dict(lote="CPPYUC-TEST-001", id_lote="1", asignado="AYRTON",
                panel={"gerente": "CARLA TRES PRUEBA", "subdirector": "", "plan_descripcion": "REESTRUCTURA"},
                fecha_juridico=datetime(2026, 9, 14, 17, 22), primera_comision_liquidada=True, tipo_proceso="Reestructura",
                ventana=Ventana(disponible=1755.19, enganche=60559.28, cuenta_anterior_aplicado=60559.28,
                                cuenta_nueva_aplicado=3217.86, mensaje=""),
                depositos=[Deposito("1097126", False, False, 3217.86, "2026-11-11")],
                estatus_contratacion=11, comisionistas=reparto(3510.40))
    base.update(kw)
    return Expediente(**base)


def test_todo_ok_dispersa_lo_de_la_ventana():  # AGPH-070
    r = evaluar(exp(), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    assert "$1,755.19" in r.motivo


def test_primera_comision_pendiente_va_primero():
    r = evaluar(exp(primera_comision_liquidada=False, panel={"gerente": "OTRA PERSONA X"}), CTX)
    assert r.etiqueta == Etiqueta.PENDIENTE


def test_flex_no_se_dispersa():
    r = evaluar(exp(panel={"gerente": "CARLA TRES PRUEBA", "enMaderasFlex": 1}), CTX)
    assert r.etiqueta == Etiqueta.NO_DISPERSAR


def test_gerente_segun_directorio():  # CINC-048: jurídico 12-ene-2026, CRM trae a la gerente anterior
    r = evaluar(exp(panel={"gerente": "ANA UNO PRUEBA"}, fecha_juridico=datetime(2026, 1, 12, 18, 11)), CTX)
    assert r.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA
    assert "BETO DOS PRUEBA" in r.motivo


def test_gerente_vacante_va_a_ticket():  # ALRH-029: Bere indicó "subir ticket" (20-nov)
    r = evaluar(exp(fecha_juridico=datetime(2026, 9, 19, 9, 41)), CTX)
    assert r.etiqueta == Etiqueta.TICKET
    assert "vacante" in r.motivo


def test_no_cubre_el_anticipo_espera():  # ALHH-094 / CLMH-079 / AGPH-071: Bere los dejó sin saldo (20-nov)
    v = Ventana(1500.59, 53475.20, 57976.94, 1500.58, "")
    r = evaluar(exp(ventana=v, depositos=[Deposito("1106992", False, False, 1500.58, "")], comisionistas=reparto(3273.60)), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO
    assert "no alcanza a cubrir el anticipo" in r.motivo and "$1,636.80" in r.motivo


def test_no_cubre_el_anticipo_estatus_11():  # NINH-004: dinero nuevo real $22,817 pero el CRM solo cuenta $3,442.64
    v = Ventana(3442.64, 184958.91, 184958.91, 3442.65, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=11, comisionistas=reparto(8297.22)), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO
    assert "$4,148.61" in r.motivo and "estatus 11" in r.motivo


def test_un_peso_de_diferencia_se_perdona():  # GADH-100: $3,473.11 contra un anticipo de $3,473.10
    v = Ventana(3473.11, 159617.81, 183445.45, 4775.51, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=9, comisionistas=reparto(6946.20)), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR


def test_contratado_dispersa_lo_que_haya():  # Bere 20-nov: en estatus 15 aunque sean $200
    v = Ventana(200.0, 60559.28, 60559.28, 5000, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=15, comisionistas=reparto(3510.40)), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    assert "$200.00" in r.motivo and "estatus 15" in r.motivo


def test_no_contratado_con_anticipo_pagado_debe_cubrir_la_segunda_mitad():
    v = Ventana(500.0, 60559.28, 60559.28, 5000, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=12, comisionistas=reparto(3510.40, abonado=1755.20)), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO
    assert "segunda mitad" in r.motivo and "$1,755.20" in r.motivo


def test_no_contratado_cubre_la_segunda_mitad_completa():
    v = Ventana(1755.20, 60559.28, 60559.28, 5000, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=12, comisionistas=reparto(3510.40, abonado=1755.20)), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR


def test_contratado_tiene_tope_en_lo_que_falta_de_la_comision():
    v = Ventana(5000.0, 60559.28, 60559.28, 5000, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=15, comisionistas=reparto(3510.40, abonado=1755.20)), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    assert "TODO OK PARA DISPERSAR $1,755.20" in r.motivo and "es lo que falta de la comisión" in r.motivo


def test_sin_contratar_paga_solo_el_anticipo_completo():  # alcanza el anticipo pero no toda la comisión
    v = Ventana(2500.0, 60559.28, 60559.28, 2500, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=11, comisionistas=reparto(3510.40)), CTX)
    assert "TODO OK PARA DISPERSAR $1,755.20" in r.motivo and "solo se paga el anticipo completo" in r.motivo


def test_sin_contratar_paga_toda_la_comision_si_alcanza():
    v = Ventana(4000.0, 60559.28, 60559.28, 4000, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=11, comisionistas=reparto(3510.40)), CTX)
    assert "TODO OK PARA DISPERSAR $3,510.40" in r.motivo


def test_comision_ya_pagada_y_el_crm_muestra_saldo():
    v = Ventana(800.0, 60559.28, 60559.28, 800, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=15, comisionistas=reparto(3510.40, abonado=3510.40)), CTX)
    assert r.etiqueta == Etiqueta.REVISAR and "ya está pagada completa" in r.revisar


def test_contratado_con_anticipo_pagado_dispersa_lo_que_haya():  # forma "abonado" de la ventana
    v = Ventana(500.0, 60559.28, 60559.28, 5000, "")
    r = evaluar(exp(ventana=v, estatus_contratacion=15, comisionistas=reparto(3510.40, abonado=1755.20)), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR


def test_tercera_mensualidad_retiene():  # CAMH-151: lleva 1 de 3
    pagos = [Pago("2026-10-05", "1", "PLAN DE CREDITO REFINANCIAMIENTO UPG", 2500.0)]
    r = evaluar(exp(leyenda_mensualidad=3, pagos=pagos), CTX)
    assert r.etiqueta == Etiqueta.TERCERA_MENSUALIDAD
    assert "lleva 1" in r.motivo


def test_tercera_mensualidad_incompleta():  # FORH-109: 3 pagos, pero la 3ª solo trae $1,619.29 a capital
    upg = "PLAN DE CREDITO REFINANCIAMIENTO UPG 1"
    pagos = [Pago("2025-10-01", "592765", upg, 2454.20), Pago("2025-12-05", "627680", upg, 0.17),
             Pago("2025-12-05", "627680", upg, 2454.37), Pago("2025-12-05", "627680", upg, 1619.29)]
    r = evaluar(exp(leyenda_mensualidad=3, pagos=pagos), CTX)
    assert r.etiqueta == Etiqueta.TERCERA_MENSUALIDAD
    assert "lleva 2" in r.motivo and "$835.08" in r.motivo


def test_tercera_mensualidad_completa_libera():
    upg = "PLAN DE CREDITO REFINANCIAMIENTO UPG 1"
    pagos = [Pago(f"2026-0{m}-05", str(m), upg, 2454.37) for m in (8, 9)] + [Pago("2026-10-05", "10", upg, 2453.80)]
    r = evaluar(exp(leyenda_mensualidad=3, pagos=pagos), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR


def test_mensualidades_del_plan_viejo_no_cuentan():
    pagos = [Pago(f"2026-0{m}-05", str(m), "PLAN DE CREDITO 1", 2500.0) for m in (6, 7, 8)]
    r = evaluar(exp(leyenda_mensualidad=2, pagos=pagos), CTX)
    assert r.etiqueta == Etiqueta.SEGUNDA_MENSUALIDAD


def test_sin_saldo():
    v = Ventana(0, 91490.16, 91490.16, 0, "No hay saldo por dispersar")
    assert evaluar(exp(ventana=v, depositos=[]), CTX).etiqueta == Etiqueta.SIN_SALDO


def test_regla_del_folio():  # CLMH-102: el sobrante de $11.88 sale del mismo folio del traspaso
    v = Ventana(11.88, 91490.16, 91490.16, 11.88, "")
    deps = [Deposito("1052065", True, False, 91490.16, ""), Deposito("1052065", False, True, 11.88, "2026-09-07")]
    r = evaluar(exp(ventana=v, depositos=deps), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO
    assert "1052065" in r.motivo


def test_folio_mixto_usa_el_disponible_del_crm():  # NINH-117 / NINH-004: el CRM ya cuenta solo los folios nuevos
    v = Ventana(1755.20, 100000, 100000, 5045.75, "")
    deps = [Deposito("900", False, True, 5045.75, ""), Deposito("901", False, False, 5045.75, "")]
    pagos = [Pago("2026-10-01", "900", "PLAN DE CREDITO REFINANCIAMIENTO UPG", 2134.0)]
    r = evaluar(exp(ventana=v, depositos=deps, pagos=pagos), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    assert not r.revisar
    assert "mismo folio" in r.motivo and "$2,134.00" in r.motivo


def test_ventas_no_valida_gerente_contra_el_directorio():  # CAMH-144 / SACH-070: el directorio es solo de Upgrade
    e = exp(tipo_ventana="VENTAS", tipo_bere="VENTAS",
            panel={"gerente": "ALGUIEN QUE NO ES", "subdirector": "", "plan_descripcion": "REESTRUCTURA"})
    r = evaluar(e, CTX)
    assert r.etiqueta not in (Etiqueta.MODIFICACION_CONTRALORIA, Etiqueta.TICKET)
    assert "GERENTE" not in r.motivo


def test_dispersion_ventas_avisa_y_no_cuenta_comisionistas_upgrade():  # ENEH-061
    r = evaluar(ventas(26981.26, 33302.19, 33302.19, 0.0, primera_comision_liquidada=False), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO                       # sin dinero: SIN SALDO aunque sea terreno
    assert "DISPERSIÓN VENTAS" in r.motivo and "1ER COMISION EN PROCESO DE PAGO" in r.motivo
    assert "comisionistas" not in r.revisar


def ventas(disponible_crm, aportado, primera_venta, lote, **kw):
    v = Ventana(disponible_crm, 0, 0, 0, "", aportado=aportado, pagado_primera_venta=primera_venta,
                pagado_lote=lote, con_totales=True)
    return exp(ventana=v, tipo_ventana="VENTAS", tipo_bere="VENTAS", **kw)


def test_ventas_crm_reparte_mal_es_ticket():  # CINC-035 (junta 20-nov, 1:17): 221,550.56 − 214,271.18 = 7,279.38
    # El CRM reparte $81,532.19: «no podemos dispersarla porque no me está haciendo el cálculo correcto… subí ticket».
    r = evaluar(ventas(81532.19, 221550.56, 119635.44, 94635.74, primera_comision_liquidada=False), CTX)
    assert r.etiqueta == Etiqueta.TICKET and not r.revisar
    assert "$7,279.38 REALES" in r.motivo and "$81,532.19" in r.motivo


def test_ventas_total_pagado_de_enebro_61():  # ENEH-061 (junta): Bere sumó 33,302.20 en Totales lote
    e = ventas(26981.26, 35088.97, 30797.74, 2504.448, primera_comision_liquidada=False)
    assert round(e.ventana.total_pagado, 2) == 33302.19
    r = evaluar(e, CTX)
    assert r.etiqueta == Etiqueta.TICKET and "$1,786.78 REALES" in r.motivo   # el CRM repartía $26,981.26


def test_ventas_crm_reparte_bien_se_dispersa_una_parte():  # el mismo caso, pero con el CRM calculando bien
    r = evaluar(ventas(7279.38, 221550.56, 119635.44, 94635.74, primera_comision_liquidada=False), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    assert "SE DISPERSA UNA PARTE" in r.motivo and "$7,279.38" in r.motivo


def test_ventas_sin_saldo_aunque_el_crm_muestre_dinero():  # LAEH-027: el CRM dice $1,745.89
    r = evaluar(ventas(1745.89, 39520.37, 39520.37, 0.0, estatus_contratacion=11), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO
    assert "SIN SALDO PARA DISPERSAR" in r.motivo


def test_ventas_neodata_en_cero_pide_revision():  # LAMH-098: en Neodata está como -C2; cancelación por demanda
    r = evaluar(ventas(0, 0, 35671.96, 0, primera_comision_liquidada=True), CTX)
    assert r.etiqueta == Etiqueta.REVISAR and "Neodata en $0" in r.revisar
    from bitacora.salidas.dia import nota_bere
    assert nota_bere(r).startswith("REVISAR: NEODATA EN $0")    # la razón que decidió, no el primer aviso


def test_neodata_en_cero_explicado_por_el_catalogo():
    """LAMH-098 (catálogo real de Neodata, 26-nov): solo existen -C1 y -C2, los dos cancelados en Jurídico. El motor
    lo dice como Bere («se encuentra en Neodata como -C2… cancelación por demanda») y deja el lote en REVISAR."""
    from bitacora.reglas.alertas import alertas
    contratos = [{"contrato": "CMNQRO-LAMH-098-C1", "cancelado": True, "estatus": "Jurídico", "fecha": "2021-11-25"},
                 {"contrato": "CMNQRO-LAMH-098-C2", "cancelado": True, "estatus": "Jurídico", "fecha": "2022-09-06"}]
    e = ventas(0, 0, 35671.96, 0, primera_comision_liquidada=True)
    e.lote, e.contratos_neodata = "CMNQRO-LAMH-098", contratos
    r = evaluar(e, CTX)
    assert r.etiqueta == Etiqueta.REVISAR
    assert "solo tiene contratos CANCELADOS: CMNQRO-LAMH-098-C1 (2021-11-25), CMNQRO-LAMH-098-C2" in r.revisar
    assert "confirmar con Administración" in r.revisar
    assert "NEODATA EN $0: CONTRATOS CANCELADOS (-C1, -C2)" in alertas(r)


def test_neodata_en_cero_con_contrato_vigente_con_sufijo():
    from bitacora.fuentes.neodata_catalogo import explicar_neodata_en_cero, resumen_corto
    c = [{"contrato": "CMCQRO-PR8H-289-C2", "cancelado": False, "estatus": "Jurídico", "fecha": "2025-01-10"},
         {"contrato": "CMCQRO-PR8H-289-C1", "cancelado": True, "estatus": "Jurídico", "fecha": "2023-05-02"}]
    assert "el contrato vigente se llama CMCQRO-PR8H-289-C2" in explicar_neodata_en_cero("CMCQRO-PR8H-289", c)
    assert resumen_corto("CMCQRO-PR8H-289", c) == "NEODATA EN $0: EL CONTRATO VIGENTE ES CMCQRO-PR8H-289-C2"
    # con un contrato vigente con el nombre normal, el catálogo no aclara nada: queda la pregunta de siempre
    normal = [{"contrato": "X-1", "cancelado": False, "estatus": "", "fecha": ""}]
    assert explicar_neodata_en_cero("X-1", normal) == "" and resumen_corto("X-1", normal).endswith("(¿OTRA NOMENCLATURA?)")


def test_catalogo_neodata_lee_el_cache_del_downloader(tmp_path):
    import json
    from bitacora.fuentes.neodata_catalogo import ARCHIVO, leer
    (tmp_path / ARCHIVO).parent.mkdir()
    (tmp_path / ARCHIVO).write_text(json.dumps({
        "columnas": ["Empresa", "IdContrato", "Contrato", "Vivienda", "Proyecto", "Referencia", "Cancelado", "estatus", "Fechacontrato"],
        "filas": [["IPQ", "37038", "CMNQRO-LAMH-098-C2", None, "P", None, "Sí", "Jurídico", "2022-09-06"],
                  ["IPQ", "1", "OTRO-LOTE-001", None, "P", None, "No", "Activo", "2024-01-01"]]}), encoding="utf-8")
    d = leer(tmp_path, {"CMNQRO-LAMH-098"})
    assert d == {"CMNQRO-LAMH-098": [{"contrato": "CMNQRO-LAMH-098-C2", "cancelado": True, "estatus": "Jurídico",
                                      "fecha": "2022-09-06"}]}
    assert leer(tmp_path / "no-existe", {"X"}) == {}


def test_ventas_pagado_mayor_que_neodata_pide_revision():
    r = evaluar(ventas(0, 30000, 35671.96, 0), CTX)
    assert r.etiqueta == Etiqueta.REVISAR and "supera a Neodata" in r.revisar


def test_ventas_sin_totales_pide_calculo_a_mano():
    v = Ventana(7056.22, 60559.28, 60559.28, 9000, "")
    r = evaluar(exp(ventana=v, tipo_ventana="VENTAS", tipo_bere="VENTAS"), CTX)
    assert r.etiqueta == Etiqueta.REVISAR and "Neodata − total pagado" in r.revisar


def test_leyenda_sin_pagos_del_plan_nuevo():  # ENEH-072 / DURH-135: "ningún pago aplicado"
    pagos = [Pago("2026-06-05", "1", "PLAN DE CREDITO 1- 1", 2500.0)]
    r = evaluar(exp(leyenda_mensualidad=3, pagos=pagos), CTX)
    assert r.etiqueta == Etiqueta.TERCERA_MENSUALIDAD
    assert "ningún pago aplicado al plan nuevo" in r.motivo


def test_tipo_de_dispersion_contradictorio_pide_revision():
    r = evaluar(exp(tipo_ventana="EEC", tipo_bere="VENTAS"), CTX)
    assert "DETALLES dice VENTAS" in r.revisar


def test_atorado_en_cuenta_del_traspaso():  # LOTH-005: atorado 3 x 2,215.03 y aun así cubre el anticipo
    v = Ventana(1610.93, 78465.77, 85110.86, 4430.08, "")
    r = evaluar(exp(ventana=v, depositos=[Deposito("1", False, False, 4430.08, "")], comisionistas=reparto(3221.88)), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    assert "$6,645.09" in r.motivo


def test_cuenta_nueva_sin_abrir():  # MOLH-151
    v = Ventana(0, 95417.60, 101236.79, 0, "")
    r = evaluar(exp(ventana=v, depositos=[]), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO
    assert "no ha abierto la cuenta nueva" in r.motivo


def test_esquema_excedente():  # 5% de superficie
    r = evaluar(exp(tipo_proceso="Reubicación", superficie_destino=160.0, superficie_origen=146.21,
                    panel={"gerente": "CARLA TRES PRUEBA", "plan_descripcion": "REUBICACIÓN"}), CTX)
    assert r.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA
    assert "EXCEDENTE" in r.motivo


def test_sin_ventana_no_decide():
    r = evaluar(exp(ventana=None, depositos=[]), CTX)
    assert r.etiqueta == Etiqueta.REVISAR and "ventana" in r.revisar


@pytest.mark.parametrize("nombre", ["18 NOVIEMBRE 2026", "AUTO 18 NOVIEMBRE 2026 ", "DIRECTORIO GERENTES"])
def test_el_libro_no_escribe_pestanas_ajenas(nombre):
    lb = object.__new__(Libro)
    lb._no_tocar = {"18 NOVIEMBRE 2026", "AUTO 18 NOVIEMBRE 2026"}
    with pytest.raises(PestanaProtegida):
        lb._verificar(nombre)


def test_fuera_del_panel_es_revisar_y_no_sigue():  # 3-dic: ya no YA DISPERSADO (solo pasa si el panel vino incompleto)
    r = evaluar(exp(panel={}, ventana=None), CTX)
    assert r.etiqueta == Etiqueta.REVISAR
    assert "NO APARECE EN EL PANEL" in r.revisar and [h.regla for h in r.hallazgos] == ["fuera_del_panel"]


def _ok_ayer(abonado_ayer, abonado_hoy, **kw):
    panel = {"gerente": "CARLA TRES PRUEBA", "plan_descripcion": "REESTRUCTURA",
             "tblComisionAbonada": abonado_hoy, "tblComisionPendiente": 1588.69}
    return exp(panel=panel, bere={"AB": "OK", "U": abonado_ayer},
               escrito={"etiqueta": "REVISADO SIN DISPERSAR", "fijado": False}, **kw)


def test_ok_vale_un_dia_si_se_abono_el_motor_vuelve_a_decidir():  # IRIH-002: parcial, se abonaron $1,973.40
    r = evaluar(_ok_ayer(0, 1973.40), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR and r.calculo is None


def test_ok_sin_que_el_crm_registre_la_dispersion_es_revisar():  # NINH-047: abonado igual del 1 al 3-dic
    r = evaluar(_ok_ayer(1588.68, 1588.68), CTX)
    assert r.etiqueta == Etiqueta.REVISAR and "NO REGISTRA LA DISPERSION" in r.revisar and "$1,588.68" in r.revisar


def test_ok_fijado_tampoco_se_arrastra():
    e = _ok_ayer(0, 500.0)
    e.escrito = {"etiqueta": "OK", "fijado": True}
    assert decision_de_bere(e) is None


def test_decision_manual_de_bere_se_respeta():  # NO DISPERSAR por indicación de DG: el motor no la pisa
    r = evaluar(exp(bere={"AB": "NO DISPERSAR", "AC": "DETENIDA HASTA NUEVO AVISO"}), CTX)
    assert r.etiqueta == Etiqueta.NO_DISPERSAR
    assert r.calculo is not None and r.calculo.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    from bitacora.salidas.dia import nota_bere
    assert nota_bere(r).startswith("DECISION MANUAL DE BERE (NO DISPERSAR), SE RESPETA/ EL MOTOR DIRIA: TODO OK")



def test_fila_auto_inserta_observaciones_bere_en_ad():
    from bitacora.salidas import catalogo, dia
    r = evaluar(exp(bere={"AB": "REVISADO SIN DISPERSAR", "AC": "BONO DE TIERRA POR INDICACION DE DG"}), CTX)
    t = dia.tabla([r], {})
    assert len(t[0]) == dia.N_TOTAL
    assert t[0][28:32] == ["ESTADO", "ALERTA SISTEMAS", "OBSERVACIONES MOTOR", "OBSERVACIONES BERE"]
    assert t[0][-1] == "ETIQUETA MOTOR" and t[1][-1] == "REVISADO SIN DISPERSAR"     # la foto oculta
    assert t[1][27] == "REVISADO SIN DISPERSAR" and t[1][30].startswith("TODO OK PARA DISPERSAR")
    assert t[1][28] == catalogo.formula_estado(9, "AB") and t[1][31] == "BONO DE TIERRA POR INDICACION DE DG"
    assert (dia.L_ESTADO, dia.L_ALERTA, dia.L_OBS_MOTOR, dia.L_OBS_BERE) == ("AC", "AD", "AE", "AF")
    assert dia.en_auto("AD") == "AG" and dia.en_auto("AT") == "AW"
    assert t[1][-2].startswith("=NETWORKDAYS(AV")      # la AT de Bere quedó en AW y apunta a su AS (ahora AV)


def test_catalogo_cubre_etiquetas_y_estados():
    from bitacora.salidas import catalogo
    assert {str(x) for x in Etiqueta} == set(catalogo.ETIQUETAS)
    assert set(catalogo.ESTADO_DE.values()) == set(catalogo.ESTADOS)
    assert catalogo.ESTADO_DE["CONFIRMAR CON VENTAS"] == "EN CORRECCIÓN" and catalogo.ESTADO_DE["REVISAR"] == "REVISAR"
    filas, colores = catalogo.leyenda(27)
    assert len(filas) == 6 and sum(1 for f in filas for x in f[::2] if x) == len(catalogo.CATALOGO)


def test_decision_de_bere_con_alias_y_revisar():
    from bitacora.motor import decision_de_bere
    # chip viejo «VENTAS» que el motor escribió ayer y Bere no tocó: no es suyo
    assert decision_de_bere(exp(bere={"AB": "VENTAS"}, escrito={"etiqueta": "VENTAS", "fijado": False})) is None
    # REVISAR (el motor no supo) nunca es decisión de Bere
    assert decision_de_bere(exp(bere={"AB": "REVISAR"}, escrito={"etiqueta": "", "fijado": False})) is None
    # Bere cambió a VENTAS (viejo) un lote que el motor tenía en TICKET: sí es suyo, con el nombre nuevo
    assert decision_de_bere(exp(bere={"AB": "VENTAS"}, escrito={"etiqueta": "TICKET", "fijado": False})) == Etiqueta.VENTAS


def test_dinero_absorbido_por_el_traspaso_con_fechas_del_control():  # NINH-004 (junta 20-nov)
    from datetime import date
    v = Ventana(3442.64, 184958.91, 184958.91, 3442.65, "", aportado=207776.27)
    e = exp(ventana=v, estatus_contratacion=11, comisionistas=reparto(8297.22),
            control={"traspaso": 184958.91, "corrida": date(2026, 8, 5), "ventanilla": date(2026, 9, 10)})
    r = evaluar(e, CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO
    assert "dinero nuevo real $22,817.36" in r.motivo and "$19,374.71 absorbidos" in r.motivo
    assert "corrida 05-08-2026, ventanilla 10-09-2026 (36 días)" in r.motivo
    from bitacora.salidas.dia import nota_bere
    assert "$19,374.71 ABSORBIDOS POR EL TRASPASO INTERNO CORRIDA 05-08-2026" in nota_bere(r)
    from bitacora.reglas.alertas import alertas
    assert alertas(r) == ["TRASPASO ABSORBIÓ $19,374.71"]


def test_alerta_crm_inflado_en_ventas():  # CINC-035: el CRM dice $81,532.19, real $7,279.38
    from bitacora.reglas.alertas import alertas
    r = evaluar(ventas(81532.19, 221550.56, 119635.44, 94635.74, primera_comision_liquidada=False), CTX)
    assert alertas(r) == ["CRM INFLADO: MUESTRA $81,532.19, REAL $7,279.38"]


def test_ventas_liquidada_sin_reparto_en_la_ventanita_va_a_ticket():  # SACH-070: el panel perdió el registro
    r = evaluar(ventas(9669.20, 97280.61, 95617.19, 0.0, primera_comision_liquidada=True,
                       comisionistas=reparto(3510.40, abonado=3510.40)), CTX)
    assert r.etiqueta == Etiqueta.TICKET
    assert "PANEL SIN COMISION REGISTRADA" in r.motivo and "HAY $1,663.42 PARA DISPERSAR" in r.motivo
    from bitacora.reglas.alertas import alertas
    assert alertas(r)[0] == "PANEL SIN COMISIÓN REGISTRADA"


def test_ventas_panel_en_0_con_reparto_en_la_ventanita_se_dispersa():
    # ANDH-012 (25-nov): fila del panel en $0 y Reporte «liquidada», pero la ventanita reparte (Normal 13,267.18 +
    # Empresa 20% 3,316.80 = Neodata) y deja dispersar. Bere: «TODO OK, SE PUEDE DISPERSAR».
    r = evaluar(ventas(1663.42, 97280.61, 95617.19, 0.0, primera_comision_liquidada=True,
                       comisionistas=reparto(3510.40)), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    assert "PANEL SIN COMISION" not in r.motivo and not any("liquidada" in x for x in [r.revisar or ""])
    from bitacora.reglas.alertas import alertas
    assert not any("PANEL" in x or "LIQUIDADA" in x for x in alertas(r))   # cosmético: no se alerta


def test_ventas_reubicada_desde_otro_lote_no_usa_la_formula():  # CHNGTO-ESMH-109 viene de CHNGTO-VIÑH-095
    v = Ventana(5000, 0, 0, 0, "", aportado=1549.84, pagado_primera_venta=45086.16, pagado_lote=0, con_totales=True,
                origen="CHNGTO-VIÑH-095")
    r = evaluar(exp(lote="CHNGTO-ESMH-109", ventana=v, tipo_ventana="VENTAS", tipo_bere="VENTAS", primera_comision_liquidada=False), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO and "EL CRM OFRECE $5,000.00 PORQUE NO RESTA LO PAGADO EN EL LOTE VIEJO" in r.motivo


def test_columnas_de_primera_comision_en_ventas():  # SACH-070 no; PUMC-022 sí tiene la comisión registrada
    from bitacora.salidas.dia import primera_comision
    v = Ventana(27758.30, 0, 0, 0, "", aportado=286415.20, pagado_primera_venta=217019.45, pagado_lote=55516.60,
                con_totales=True, plan_pct=8, origen="CPPYUC-PUMC-022")
    com = [Comisionista("7", "ASESOR", 3, 151409.0, 0, 54412.6), Comisionista("3", "GERENTE", 5, 252348.2, 0, 90687.7)]
    e = exp(lote="CPPYUC-PUMC-022", ventana=v, tipo_ventana="VENTAS", tipo_bere="VENTAS", primera_comision_liquidada=False,
            comisionistas=com, precio_origen=5046965.0)
    c = primera_comision(e)
    assert c["AO"] == 403757.20 and c["AQ"] == 145100.30 and c["AP"] == 258656.90 and c["AM"] == "SI" and c["AR"] == 286415.20
    u = primera_comision(exp(tipo_ventana="EEC", panel={"totalNeto2": 595000, "gerente": "", "subdirector": ""}))
    assert u["AM"] == "UPGRADE" and u["AO"] == 3510.40 and u["AP"] == 0 and u["AQ"] == 3510.40 and u["AN"] == 595000


def test_lote_de_casas_por_pagos_de_casas():  # ARBH-009: pagosCasas $90,273
    v = Ventana(5000, 0, 0, 0, "", pagos_casas=90273.25, registro_casas=True, esquema_casas="2")
    r = evaluar(exp(ventana=v), CTX)
    assert r.etiqueta == Etiqueta.CASAS and "LOTE DE CASAS" in r.motivo


def test_esquema_de_casas_solo_es_alerta():  # PIRH-016: "no tiene vivienda"
    from bitacora.reglas.alertas import alertas
    v = Ventana(1755.19, 60559.28, 60559.28, 3217.86, "", esquema_casas="2")
    r = evaluar(exp(ventana=v), CTX)
    assert r.etiqueta != Etiqueta.CASAS and "ESQUEMA DE CRÉDITO DE CASAS: ¿ES DE CASAS?" in alertas(r)



def test_ventas_reubicada_no_suma_el_traspaso():  # GRAH-077: Bere «sin saldo»; el CRM ofrece 17,035.20
    v = Ventana(17035.20, 0, 0, 0, "", aportado=43243.20, pagado_primera_venta=65122.91, pagado_lote=0, con_totales=True,
                origen="CPPYUC-XXXH-001")
    r = evaluar(exp(lote="CPPYUC-GRAH-077", ventana=v, tipo_ventana="VENTAS", tipo_bere="VENTAS", primera_comision_liquidada=False,
                    control={"traspaso": 38914.91}), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO and "SIN SALDO PARA DISPERSAR" in r.motivo and "EL CRM OFRECE $17,035.20" in r.motivo


def test_ventas_reubicada_con_traspaso_ya_incluido_es_sin_saldo():  # MONH-027: 75,046.50 − 75,046.50 = 0
    v = Ventana(15609.69, 0, 0, 0, "", aportado=75046.50, pagado_primera_venta=75046.50, pagado_lote=0, con_totales=True,
                origen="CMNJAL-ACEH-027")
    r = evaluar(exp(lote="CMNJAL-MONH-027", ventana=v, tipo_ventana="VENTAS", tipo_bere="VENTAS", primera_comision_liquidada=False,
                    control={"traspaso": 58942.33}), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO and "EL CRM OFRECE $15,609.69" in r.motivo


def test_ventas_reubicada_con_dinero_y_crm_de_mas_es_ticket():  # EBAH-105: 131,842.28 − 130,926.73 = 915.55; CRM 43,721.44
    v = Ventana(43721.44, 0, 0, 0, "", aportado=131842.28, pagado_primera_venta=130926.73, pagado_lote=0, con_totales=True,
                origen="CMMJAL-XXXH-001")
    r = evaluar(exp(lote="CMMJAL-EBAH-105", ventana=v, tipo_ventana="VENTAS", tipo_bere="VENTAS", primera_comision_liquidada=False),
                CTX)
    assert r.etiqueta == Etiqueta.TICKET and "HAY $915.55 REALES" in r.motivo and "REPARTE $43,721.44" in r.motivo
    from bitacora.reglas.alertas import alertas
    assert "CRM INFLADO: MUESTRA $43,721.44, REAL $915.55" in alertas(r)



def test_upgrade_recien_apartado_sin_saldo_no_pide_revision():  # PERH-036: estatus 10, apartado 9-nov, sin jurídico ni reporte
    v = Ventana(0, 0, 0, 0, "")
    r = evaluar(exp(lote="CMPYUC-PERH-036", ventana=v, estatus_contratacion=10, fecha_juridico=None,
                    primera_comision_liquidada=None), CTX)
    assert not r.revisar and "UPGRADE RECIENTE (ESTATUS 10)" in r.motivo



def test_flex_sin_ventanita_no_pide_revision():  # ABEH-121: el CRM no da botón a los lotes Flex
    r = evaluar(exp(lote="CMPYUC-ABEH-121", ventana=None, panel={"enMaderasFlex": 1, "id_sede": 5}), CTX)
    assert "no hay ventana" not in r.revisar and "MADERAS FLEX" in r.motivo


def test_sin_sede_en_crm_es_ticket_con_alerta():  # VIIH-012: id_sede vacío, el CRM esconde el botón
    from bitacora.reglas.alertas import alertas
    r = evaluar(exp(lote="CNCQRO-VIIH-012", ventana=None, panel={"enMaderasFlex": 0, "id_sede": None}), CTX)
    assert r.etiqueta == Etiqueta.TICKET and "SIN SEDE EN CRM" in r.motivo and not r.revisar
    assert "SIN SEDE EN CRM: NO APARECE EL BOTÓN DE DISPERSIÓN" in alertas(r)


def test_lote_con_enie():
    from bitacora.fuentes.base import LOTE_RE
    assert LOTE_RE.match("CHNGTO-VIÑH-148 (CHNGTO-VIÑH-148)").group() == "CHNGTO-VIÑH-148"


def test_subdirector_equivocado_es_modificacion_contraloria():  # Bere 18-nov 1:24: Abel → Alan por fecha de jurídico
    from bitacora.reglas.comisionistas import comisionistas
    import sys as _sys
    m = _sys.modules["bitacora.reglas.comisionistas"]
    orig = m.validar_puesto
    m.validar_puesto = lambda d, puesto, nombre, f: ("mal", "ALAN UNO PRUEBA (SLP)") if puesto == "SUBDIRECTOR" else ("ok", "")
    try:
        hs = comisionistas(exp(panel={"gerente": "X", "subdirector": "ABEL OTRO"}, fecha_juridico=datetime(2026, 9, 3)), CTX)
    finally:
        m.validar_puesto = orig
    h = [x for x in hs if x.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA]
    assert h and "SUBDIRECTOR CORRECTO: ALAN UNO PRUEBA" in h[0].motivo


def test_esquema_excedente_por_precio_no_se_acusa():  # AREH-014 (video 18-nov 1:42): Bere lo validó como excedente
    from bitacora.reglas.esquema import esquema
    e = exp(panel={"gerente": "X", "plan_descripcion": "REUBICACIÓN EXCEDENTE", "totalNeto2": 557140.31},
            superficie_destino=136.39, superficie_origen=129.91, precio_origen=520852.31, tipo_proceso="Reubicación excedente")
    h = esquema(e, CTX)
    assert h is None or (h.etiqueta is None and "dudoso" in h.revisar)   # nunca MODIFICACIÓN CONTRALORÍA


def test_esquema_los_dos_criterios_contra_el_crm():  # LATH-072: +50% de superficie y +$231k, el CRM dice normal
    from bitacora.reglas.esquema import esquema
    e = exp(panel={"gerente": "X", "plan_descripcion": "REUBICACIÓN", "totalNeto2": 745933.07},
            superficie_destino=203.95, superficie_origen=136.0, precio_origen=514567.15, tipo_proceso="Reubicación")
    h = esquema(e, CTX)
    assert h.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA and "ESQUEMA CORRECTO: EXCEDENTE" in h.motivo


def _reubicada(disponible, aportado, traspaso, pagos, total):
    """Upgrade reubicado, contratado, sin abonos (como ALMH-029 / HUAH-066 / COAH-008)."""
    return exp(ventana=Ventana(disponible=disponible, enganche=traspaso, cuenta_anterior_aplicado=0, cuenta_nueva_aplicado=0,
                               mensaje="", aportado=aportado, con_totales=True, origen="CMNJAL-VIEH-001"),
               control={"traspaso": traspaso}, estatus_contratacion=15, depositos=[], comisionistas=reparto(total),
               pagos=[Pago("2026-10-16", "1", "ENGANCHE", traspaso)] + [Pago("2026-11-01", "2", "PLAN DE CREDITO 1", p) for p in pagos])


def test_reubicada_crm_reparte_mas_que_el_dinero_nuevo_va_a_ticket():  # HUAH-066 (Bere 24-nov)
    r = evaluar(_reubicada(28255.32, 306242.55, 294864.90, [2400.06, 1392.49, 3558.34, 234.21, 3792.55], 28255.32), CTX)
    assert r.etiqueta == Etiqueta.TICKET
    assert "$11,377.65" in r.motivo and "AJUSTE A PAGAR LO DISPONIBLE" in r.motivo


def test_reubicada_sin_dinero_nuevo_es_sin_saldo():  # FICH-039
    r = evaluar(_reubicada(3383.40, 120000.0, 120000.0, [], 6766.80), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO


def test_reubicada_crm_igual_o_menor_que_el_real_se_dispersa():  # APAH-002: CRM 5,841.19, real 7,375.24
    r = evaluar(_reubicada(5841.19, 107375.24, 100000.0, [7375.24], 11682.37), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR


def test_reubicada_con_neodata_sin_traspaso_no_usa_la_resta():  # MAGH-057: Neodata no trae el traspaso
    e = _reubicada(661.87, 18387.48, 897920.11, [18387.48], 11878.15)
    assert e.dinero_nuevo_reubicacion is None
    assert "AJUSTE A PAGAR LO DISPONIBLE" not in (evaluar(e, CTX).motivo or "")


def test_reubicada_sin_contratar_y_el_real_no_cubre_el_anticipo_es_sin_saldo():  # NOGH-083 (Bere 24-nov)
    e = _reubicada(7655.88, 43748.33, 39799.04, [3949.29], 15311.76)
    e.estatus_contratacion = 12
    r = evaluar(e, CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO and "$7,655.88" in r.motivo


# Directorio con subdirectores por región (ALMH-029, 24-nov): Fernando pasa de SLP-LEON a CDMX - QRO; Abel entra a SLP-LEON.
DIR_SUB = [
    Puesto("LEÓN", "ROSA GERENTE PRUEBA", "ROSA GERENTE PRUEBA", "GERENTE", date(2025, 4, 10), date(2099, 12, 31)),
    Puesto("SLP-LEON", "FER SUB PRUEBA", "FER SUB PRUEBA", "SUBDIRECTOR", date(2025, 3, 9), date(2025, 10, 6)),
    Puesto("CDMX - QRO", "FER SUB PRUEBA", "FER SUB PRUEBA", "SUBDIRECTOR", date(2025, 3, 9), date(2099, 12, 31)),
    Puesto("SLP-LEON", "ABEL SUB PRUEBA", "ABEL SUB PRUEBA", "SUBDIRECTOR", date(2025, 10, 6), date(2026, 8, 27)),
]


def test_subdirector_de_otra_region_es_modificacion():  # ALMH-029: Fernando era subdirector, pero de CDMX-QRO
    r = evaluar(exp(panel={"gerente": "ROSA GERENTE PRUEBA", "subdirector": "FER SUB PRUEBA"},
                    fecha_juridico=datetime(2026, 8, 5, 17, 31)), Contexto(CFG, DIR_SUB))
    assert r.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA
    assert "SUBDIRECTOR CORRECTO: ABEL SUB PRUEBA" in r.motivo


def test_subdirector_de_la_region_es_correcto():
    r = evaluar(exp(panel={"gerente": "ROSA GERENTE PRUEBA", "subdirector": "ABEL SUB PRUEBA"},
                    fecha_juridico=datetime(2026, 8, 5, 17, 31)), Contexto(CFG, DIR_SUB))
    assert "SUBDIRECTOR CORRECTO" not in (r.motivo or "")


def test_subdirector_antes_de_que_el_directorio_cubra_la_region_no_se_acusa():  # lotes de 2023: el directorio empieza en 2025
    r = evaluar(exp(panel={"gerente": "ROSA GERENTE PRUEBA", "subdirector": "OTRO NOMBRE PRUEBA"},
                    fecha_juridico=datetime(2024, 1, 16, 10, 0)), Contexto(CFG, DIR_SUB))
    assert "SUBDIRECTOR CORRECTO" not in (r.motivo or "")


def test_nota_de_modificacion_incluye_el_ticket_de_saldo():  # ALMH-029: Bere pide el subdirector Y el ticket
    from bitacora.salidas.dia import nota_bere
    e = _reubicada(14843.52, 171252.64, 158902.68, [12349.96], 14843.52)
    e.panel = {"gerente": "ROSA GERENTE PRUEBA", "subdirector": "FER SUB PRUEBA"}
    e.fecha_juridico = datetime(2026, 8, 5, 17, 31)
    r = evaluar(e, Contexto(CFG, DIR_SUB))
    n = nota_bere(r, date(2026, 11, 24))
    assert r.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA
    assert "SUBDIRECTOR CORRECTO: ABEL SUB PRUEBA" in n and "AJUSTE A PAGAR LO DISPONIBLE" in n


def test_gerente_correcto_es_el_de_la_sede_del_lote():  # CYCH-031: Bere dice Ana Karen (SLP), no la sucesora de Fernando (QRO)
    dir_ = [Puesto("SAN LUIS POTOSÍ", "ANA SLP PRUEBA", "ANA SLP PRUEBA", "GERENTE", date(2023, 10, 1), date(2024, 4, 7)),
            Puesto("QUERÉTARO", "FER QRO PRUEBA", "FER QRO PRUEBA", "GERENTE", date(2023, 10, 1), date(2024, 3, 9)),
            Puesto("QUERÉTARO", "CLAU QRO PRUEBA", "CLAU QRO PRUEBA", "GERENTE", date(2024, 3, 9), date(2024, 6, 2))]
    r = evaluar(exp(panel={"gerente": "FER QRO PRUEBA", "sede": "San Luis Potosí"}, fecha_juridico=datetime(2024, 4, 6, 10, 1)),
                Contexto(CFG, dir_))
    assert r.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA
    assert "GERENTE CORRECTO: ANA SLP PRUEBA" in r.motivo and "CLAU QRO PRUEBA" in r.motivo and "CONFIRMAR" in r.motivo


# ---------- Ronda 5 (reunión con Bere, 25-nov-2026) ----------

def test_falta_alejandro_es_modificacion():  # ACEH-063: 4 comisionistas, falta el director de proyectos especiales
    r = evaluar(exp(comisionistas=reparto(3510.40)[:4]), CTX)
    assert r.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA
    assert "ALEJANDRO GONZÁLEZ" in r.motivo


def test_asesor_distinto_al_control_es_confirmacion():  # Bere: el asesor bueno es el ASIGNADO A del Control
    r = evaluar(exp(control={"asignado": "JUANA PRUEBA LOPEZ"}), CTX)
    assert r.etiqueta == Etiqueta.VENTAS
    assert "ASESOR NO COINCIDE" in r.motivo
    # mismo asesor con un nombre de más: no se acusa
    r = evaluar(exp(control={"asignado": "PERSONA 0 SEGUNDO"}), CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    # el Control a veces trae «*» o «#N/A» en vez de nombre: no hay dato, no se acusa (SEQH-039)
    assert evaluar(exp(control={"asignado": "*"}), CTX).etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR
    # si además hay una corrección concreta (gerente), esa decide y el asesor queda como nota (SABH-031)
    r = evaluar(exp(panel={"gerente": "ANA UNO PRUEBA"}, fecha_juridico=datetime(2026, 1, 12, 18, 11),
                    control={"asignado": "JUANA PRUEBA LOPEZ"}), CTX)
    assert r.etiqueta == Etiqueta.MODIFICACION_CONTRALORIA and "ASESOR NO COINCIDE" in r.motivo


def test_listados_del_control_no_se_dispersan():  # «LOTES CPCQRO» / «Reubicacion sin beneficios»
    r = evaluar(exp(listado="REUBICACIÓN ESPECIAL ORIGEN CPCQRO"), CTX)
    assert r.etiqueta == Etiqueta.NO_DISPERSAR and "ESQUEMA" in r.motivo
    r = evaluar(exp(listado="REUBICACIÓN SIN BENEFICIOS"), CTX)
    assert r.etiqueta == Etiqueta.LOTE_SIN_BENEFICIOS


def test_descuadre_por_traspasos_internos():  # EVEH-035: dispersado 29,813.22 > aportado 18,497.67 (TI 159332)
    v = Ventana(0.0, 0.0, 0.0, 18497.67, "", aportado=18497.67, pagado_lote=29813.22, con_totales=True)
    r = evaluar(exp(ventana=v), CTX)
    assert r.etiqueta == Etiqueta.SIN_SALDO
    assert "DESCUADRE" in r.motivo and "159332" in r.motivo


def test_segundo_proceso_excedente_correcto():  # ACEH-063: 131.61 vs 131.59, el 5% ya se dio en el primer proceso
    from bitacora.reglas.esquema import esquema
    e = exp(panel={"gerente": "X", "plan_descripcion": "REUBICACIÓN EXCEDENTE", "totalNeto2": 623517.04},
            superficie_destino=131.61, superficie_origen=131.59, precio_origen=623407.04,
            tipo_proceso="Reubicación excedente", control={"tipo_origen": "2do"})
    h = esquema(e, CTX)
    assert h is not None and h.etiqueta is None and "SEGUNDO PROCESO" in h.motivo
    # mismo caso pero el CRM lo trae como costo de operación: no se acusa, se pide revisar
    e.panel["plan_descripcion"] = "REUBICACIÓN"
    h = esquema(e, CTX)
    assert h.etiqueta is None and "segundo proceso" in h.revisar


def test_tipo_origen_del_control():
    from bitacora.fuentes.control_upgrade import tipo_origen
    assert tipo_origen("2.º PROCESO") == tipo_origen("2DO PROCESO") == tipo_origen("2.° proceso") == "2do"
    assert tipo_origen("1.º proceso") == "1er" and tipo_origen("Destino reubicado") == "destino_reubicado"
    assert tipo_origen("NORMAL") == "normal" and tipo_origen("***") == ""


def test_ventas_primera_venta_completa_no_es_ticket():  # KAUH-110: nadie tiene pendiente, el CRM reparte $0, Neodata de sobra
    v = Ventana(0, 0, 0, 0, "", aportado=158417.00, pagado_primera_venta=47794.82, pagado_lote=2566.07, con_totales=True,
                origen="CMMSLP-VOLH-176")
    r = evaluar(exp(lote="CDMSLP-KAUH-110", ventana=v, tipo_ventana="VENTAS", tipo_bere="VENTAS", primera_comision_liquidada=False,
                    comisionistas=reparto(0.0)), CTX)
    assert r.etiqueta == Etiqueta.REVISAR and "1ª venta ya liquidada" in r.revisar and "pasar a liquidadas" in r.revisar


def test_advertencia_de_un_lote_etiquetado_se_ve_en_la_observacion():  # 26-nov: 44 lotes con advertencia invisible
    from bitacora.modelo import Hallazgo, Resultado
    from bitacora.salidas.dia import advertencia, nota_bere
    h = [Hallazgo("saldo", Etiqueta.SIN_SALDO, "SIN SALDO UPGRADE PARA DISPERSAR"),
         Hallazgo("esquema", revisar="segundo proceso: confirmar en Control › Lotes 2da reub")]
    r = Resultado(exp(), Etiqueta.SIN_SALDO, h)
    assert advertencia(r) == "segundo proceso: confirmar en Control › Lotes 2da reub"
    assert "// VERIFICAR: SEGUNDO PROCESO" in nota_bere(r)
    assert advertencia(Resultado(exp(), Etiqueta.REVISAR, h)) == ""            # en REVISAR ya va en la nota


def test_observacion_con_verificar_va_en_amarillo():   # 26-nov: regla condicional en OBSERVACIONES MOTOR (AE)
    from bitacora.salidas import libro
    req = libro.formato_administrado(7, 10)
    r = [x for x in req if "addConditionalFormatRule" in x and
         x["addConditionalFormatRule"]["rule"]["booleanRule"]["condition"]["type"] == "TEXT_CONTAINS"]
    assert len(r) == 1
    regla = r[0]["addConditionalFormatRule"]["rule"]
    assert regla["ranges"][0]["startColumnIndex"] == 30          # AE (base 0)
    assert regla["booleanRule"]["condition"]["values"][0]["userEnteredValue"] == "// VERIFICAR:"
    assert libro.FIRMA_VERIFICAR in libro.FIRMAS_DEL_MOTOR


def test_guardar_usuario_del_crm_desde_la_pagina(tmp_path):   # 26-nov: ya no se pide en el instalador
    from types import SimpleNamespace
    from bitacora.app import utiles
    (tmp_path / ".env").write_text("DL_GPH_TOKEN=abc\n", encoding="utf-8")
    cfg, ev = SimpleNamespace(downloader=tmp_path), []
    assert not utiles.guardar_crm(cfg, "bere", "", ev.append)                 # primera vez: falta la contraseña
    assert utiles.guardar_crm(cfg, " bere ", "s3creta", ev.append)
    env = (tmp_path / ".env").read_text(encoding="utf-8")
    assert "DL_GPH_TOKEN=abc" in env and "DL_CRM_USUARIO=bere" in env and "DL_CRM_PASSWORD=s3creta" in env
    assert utiles.guardar_crm(cfg, "bere2", "", ev.append)                    # vacía = conserva la que había
    assert "DL_CRM_PASSWORD=s3creta" in (tmp_path / ".env").read_text(encoding="utf-8")
    assert utiles.leer_env(tmp_path / ".env", "DL_CRM_USUARIO") == "bere2"
    assert not utiles.guardar_crm(cfg, "", "x", ev.append)
    assert not any("s3creta" in str(e) for e in ev)                           # la contraseña nunca sale en avisos


def test_ok_arrastrado_de_antes_no_se_compara():  # IRIH-002: OK del 2-dic, en la hoja del 3-dic ya va fijado
    e = _ok_ayer(1973.40, 1973.40)
    e.escrito = {"etiqueta": "OK", "fijado": True}
    r = evaluar(e, CTX)
    assert r.etiqueta == Etiqueta.REVISADO_SIN_DISPERSAR and "NO REGISTRA" not in r.revisar


# --- Revisión a mano del 10-dic (119 lotes de Ayrton y Gus) -------------------------------------------------------

def _reubicada_con_leyenda(n, mensualidades, monto):
    """Reubicación (lote nuevo con su PLAN DE CREDITO 1) con leyenda de pago hasta la n-ésima mensualidad."""
    e = _reubicada(monto, monto * (mensualidades + 2), 349254.72, [monto] * mensualidades, monto * 3)
    e.leyenda_mensualidad = n
    return e


def test_reubicacion_cuenta_las_mensualidades_del_lote_nuevo():  # EVEH-033: 4 mensualidades de $5,736.50, leyenda 2ª
    r = evaluar(_reubicada_con_leyenda(2, 4, 5736.50), CTX)
    assert r.etiqueta != Etiqueta.SEGUNDA_MENSUALIDAD
    assert any("cumplida (4 completas con el plan del lote nuevo)" in h.motivo for h in r.hallazgos)


def test_reubicacion_con_pocas_mensualidades_sigue_reteniendo():
    r = evaluar(_reubicada_con_leyenda(3, 1, 2858.86), CTX)
    assert r.etiqueta == Etiqueta.TERCERA_MENSUALIDAD and "lleva 1 completas con el plan del lote nuevo" in r.motivo


def test_en_reubicacion_el_enganche_y_el_abono_a_capital_no_son_mensualidades():
    from bitacora.reglas.mensualidad import mensualidades_plan_nuevo
    pagos = [Pago("2026-08-25", "1", "ENGANCHE", 218283.55), Pago("2026-08-27", "2", "PLAN DE CREDITO 1", 4000.0),
             Pago("2026-10-12", "3", "ABONO CAPITAL", 5500.0)]
    assert mensualidades_plan_nuevo(pagos, 1.0, reubicacion=True) == (1, 4000.0, 4000.0)


def test_ok_puesto_hoy_no_se_compara_en_la_segunda_corrida():  # 10-dic: 10 OK de Bere salían REVISAR de más
    r = evaluar(_ok_ayer(1588.68, 1588.68, hoja_de_hoy=True), CTX)
    assert r.etiqueta != Etiqueta.REVISAR


def test_alerta_panel_liquidado_y_comisionistas_en_cero():  # TUNH-031: panel $10,990.82 pagado, comisionistas $0
    from bitacora.reglas.alertas import alertas
    e = _reubicada(611.17, 11602.0, 200000.0, [11602.0], 14506.55)
    e.panel = {**e.panel, "tblComisionAbonada": 10990.82, "tblComisionPendiente": 0.0}
    r = evaluar(e, CTX)
    assert "PANEL LIQUIDADO ($10,990.82) Y COMISIONISTAS EN $0" in alertas(r)
    e.comisionistas = reparto(14506.55, abonado=10990.82)
    assert not any("PANEL LIQUIDADO" in a for a in alertas(evaluar(e, CTX)))


def test_reubicacion_con_disponible_sin_estado_de_cuenta_no_se_dispersa():  # HORH-246: era solo el traspaso
    e = _reubicada(7739.58, 115440.01, 110394.61, [5045.40], 8862.79)
    e.tipo_ventana = "EEC"
    e.pagos, e.pagos_fecha = [], ""
    r = evaluar(e, CTX)
    assert r.etiqueta == Etiqueta.REVISAR and "SIN estado de cuenta" in r.revisar


def test_reestructura_sin_pagos_upg_no_cuenta_el_plan_viejo():  # LAVH-025: 34 mensualidades del plan VIEJO, 0 del UPG
    from bitacora.fuentes.estados_cuenta_neo import testigo_upg
    t = testigo_upg("PLAN DE CREDITO REFINANCIAMIENTO UPG 1")
    pagos = [Pago(f"2025-{m:02d}-10", str(m), "PLAN DE CREDITO 1", 4598.47) for m in range(1, 13)]
    pagos.append(Pago(t["fecha"], t["folio"], t["plan"], t["capital"]))
    e = exp(leyenda_mensualidad=2, pagos=pagos, pagos_origen="neo")
    r = evaluar(e, CTX)
    assert r.etiqueta == Etiqueta.SEGUNDA_MENSUALIDAD and "ningún pago aplicado al plan nuevo (REFINANCIAMIENTO UPG)" in r.motivo


def test_neodata_sin_upg_se_cuenta_como_reubicacion_aunque_no_este_clasificada():
    pagos = [Pago("2026-08-25", "1", "ENGANCHE", 200000.0)] + [Pago(f"2026-{m:02d}-05", str(m), "PLAN DE CREDITO 1", 3000.0)
                                                               for m in (9, 10, 11)]
    r = evaluar(exp(leyenda_mensualidad=3, pagos=pagos, pagos_origen="neo"), CTX)
    assert r.etiqueta != Etiqueta.TERCERA_MENSUALIDAD


def test_leyenda_solo_en_el_control_retiene_y_avisa():  # 10-dic: 6 lotes con «APLICA 2DA MENS = SI» que el CRM no trae
    e = exp(leyenda_mensualidad=2, leyenda_crm=0, leyenda_control=2,
            pagos=[Pago("2026-11-05", "1", "PLAN DE CREDITO REFINANCIAMIENTO UPG 1", 2500.0)])
    r = evaluar(e, CTX)
    assert r.etiqueta == Etiqueta.SEGUNDA_MENSUALIDAD
    assert "Control UPGRADE dice 2ª mensualidad y CRM/comentarios sin leyenda" in r.revisar


def test_control_y_crm_coinciden_no_avisa():
    e = exp(leyenda_mensualidad=3, leyenda_crm=3, leyenda_control=3,
            pagos=[Pago(f"2026-0{m}-05", str(m), "PLAN DE CREDITO REFINANCIAMIENTO UPG 1", 2454.37) for m in (8, 9)]
            + [Pago("2026-10-05", "10", "PLAN DE CREDITO REFINANCIAMIENTO UPG 1", 2454.37)])
    assert "no coincide" not in evaluar(e, CTX).revisar


def test_columnas_de_mensualidad_del_control():
    from bitacora.fuentes.control_upgrade import nivel_mensualidad
    assert nivel_mensualidad("NO", "3era") == 3 and nivel_mensualidad("NO", "SI") == 3
    assert nivel_mensualidad("SI", "NO") == 2 and nivel_mensualidad("SI", "2da") == 2 and nivel_mensualidad("NO", "2DA") == 2
    assert nivel_mensualidad("NO", "NO") == 0 and nivel_mensualidad("no", "") == 0
    assert nivel_mensualidad("", "") is None and nivel_mensualidad("****", "") is None


def test_fecha_de_juridico_con_el_nombre_nuevo_del_movimiento():  # ENEH-056: «Elaboración de corridas, contrato y rescisión»
    from bitacora.expediente import _juridico
    movs = [{"movimiento": "Elaboración de corridas, contrato y rescisión (Nuevo)", "fechaEstatus": "2026-08-12 10:18:50.157",
             "nombreUsuario": "PERSONA UNO (Contraloría)"},
            {"movimiento": "Elaboración de corridas, contrato y rescisión (Nuevo)", "fechaEstatus": "2026-08-13 12:05:20.687",
             "nombreUsuario": "PERSONA DOS (Jurídico)"}]
    e = exp(fecha_juridico=None)
    _juridico(e, movs, "SIN FECHA")
    assert e.fecha_juridico == datetime(2026, 8, 13, 12, 5, 20, 687000) or e.fecha_juridico.date() == date(2026, 8, 13)
    assert "Jurídico" in e.juridico_usuario


def test_movimiento_de_juridico_no_reconocido_avisa_en_vez_de_sin_fecha():  # si el CRM vuelve a renombrar el paso
    from bitacora.expediente import _juridico
    movs = [{"movimiento": "Revisión de propuestas (Rechazo)", "fechaEstatus": "2026-07-29 15:16:31",
             "nombreUsuario": "PERSONA DOS (Jurídico)"},
            {"movimiento": "Firma y elaboración de contratos (Nuevo)", "fechaEstatus": "2026-08-13 12:05:20",
             "nombreUsuario": "PERSONA DOS (Jurídico)"}]
    e = exp(fecha_juridico=None)
    _juridico(e, movs, "SIN FECHA")
    assert e.fecha_juridico is None
    r = evaluar(e, CTX)
    assert "movimiento de Jurídico que el motor no reconoce" in r.revisar
    assert "Firma y elaboración de contratos (Nuevo)" in r.revisar and "2026-08-13" in r.revisar
    assert "sin fecha de jurídico" not in r.revisar


def test_solo_rechazos_de_juridico_sigue_sin_fecha():
    from bitacora.expediente import _juridico
    e = exp(fecha_juridico=None)
    _juridico(e, [{"movimiento": "Revisión de propuestas (Rechazo)", "fechaEstatus": "2026-07-29",
                   "nombreUsuario": "PERSONA DOS (Jurídico)"}], "SIN FECHA")
    assert "sin fecha de jurídico" in evaluar(e, CTX).revisar


# --- Segundo proceso: el primer proceso se busca en los Control (10-dic, 14 CMNQRO) --------------------------------

def _segundo(tiene, primer):
    panel = {"gerente": "CARLA TRES PRUEBA", "plan_descripcion": tiene, "totalNeto2": 384417.0}
    e = exp(panel=panel, tipo_proceso="Reubicación", superficie_destino=147.0, superficie_origen=141.2, precio_origen=384417.0,
            control={"tipo_origen": "destino_reubicado", "traspaso": 0.0}, primer_proceso=primer)
    return evaluar(e, CTX)


def test_segundo_proceso_con_primer_adendum_es_costo_de_operacion():  # MONH-038 <- PECH-066 (adendum 9-may-2024)
    pp = [{"beneficio": False, "fecha_juridico": "9-may-2024",
           "detalle": "ADENDUM de CMNQRO-PECH-066, 141.20 m², jurídico 9-may-2024; Control reestructura › CONTROL ADENDUM"}]
    r = _segundo("REUBICACIÓN", pp)
    assert any("COSTO DE OPERACIÓN CORRECTO, EL PRIMER PROCESO NO TUVO BENEFICIO" in h.motivo for h in r.hallazgos)
    assert "segundo proceso" not in r.revisar


def test_segundo_proceso_con_primer_beneficio_pide_excedente():
    pp = [{"beneficio": True, "fecha_juridico": "19-sep-2024", "detalle": "REUBICACIÓN de A a B (115.50 → 121.00 m²)"}]
    r = _segundo("REUBICACIÓN", pp)
    assert "YA tuvo el 5%" in r.revisar


def test_segundo_proceso_sin_primer_proceso_sigue_pidiendo_confirmar():
    assert "confirmar en Control" in _segundo("REUBICACIÓN", []).revisar


def test_primeros_procesos_lee_adendum_y_reubicaciones():
    from bitacora.fuentes.control_upgrade import primeros_procesos
    pest = {"CONTROL ADENDUM": [["LOTE", "SUPERFICIE", "FECHA CONTRALORÍA AVANZA A JURIDICO"],
                                ["CMNQRO-PECH-066", "141.2", "9-may-2024"]],
            "CONTROL REUBICACIONES": [["LOTE", "SUPERFICIE", "LOTE 1", "SUP. LOTE 1", "LOTE FINAL", "FECHA CONTRALORÍA AVANZA A JURIDICO"],
                                      ["CMNQRO-MARH-028", "115.5", "CMNQRO-AREH-075", "121", "CMNQRO-AREH-075", "19-sep-2024"],
                                      ["CMNQRO-MARH-029", "120", "CMNQRO-AREH-076", "120", "CMNQRO-AREH-076", ""]]}
    pp = primeros_procesos(pest, "Control reestructura")
    assert pp["CMNQRO-PECH-066"][0]["beneficio"] is False and "ADENDUM" in pp["CMNQRO-PECH-066"][0]["detalle"]
    assert pp["CMNQRO-AREH-075"][0]["beneficio"] is True and "115.50 → 121.00" in pp["CMNQRO-AREH-075"][0]["detalle"]
    assert pp["CMNQRO-AREH-076"][0]["beneficio"] is False
