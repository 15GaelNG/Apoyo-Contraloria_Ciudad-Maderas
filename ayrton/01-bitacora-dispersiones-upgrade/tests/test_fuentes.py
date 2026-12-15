"""Fuentes con varios orígenes: estados de cuenta de Neodata y del GPH (24-nov-2026).

Datos sintéticos: ningún nombre ni dato real de clientes.
"""

from __future__ import annotations

import json
from datetime import date, timedelta
from pathlib import Path

from bitacora.fuentes import Datos, estados_cuenta, estados_cuenta_gph, estados_cuenta_neo, leer_descargas
from bitacora.fuentes.base import Origen, fechas_por_lote, leer_varias, origenes

LOTE = "CMCROO-PRUH-001"


def _fila_neo(lote=LOTE, folio="900001", concepto="PLAN DE CREDITO REFINANCIAMIENTO UPG 1- 3", base="2454.37",
              total="2500.00", fecha="2026-11-19 00:00:00", **extra) -> dict:
    return {"LOTE": lote, "empresa": "PHC", "idcontrato": "1", "FolioDeposito": folio, "Concepto": concepto,
            "MontoBase": base, "TotalAplicado": total, "FechaAplicacion": fecha,
            "cliente_Nombre": "PERSONA DE PRUEBA", "cliente_Telefono": "0000000000", **extra}


def _dia_neo(raiz: Path, dia: str, filas: list[dict]) -> Path:
    c = raiz / "neo" / "estados_cuenta" / dia
    c.mkdir(parents=True)
    (c / "filas.jsonl").write_text("\n".join(json.dumps(f) for f in filas) + "\n", encoding="utf-8")
    (c / "estados_cuenta.xlsx").write_bytes(b"x")        # marca de terminada
    return c


_HTML = """<html><body><table>
<tr><td><h3>PLAN DE CREDITO 1- 1</h3></td></tr>
<tr><td>PLAN DE CREDITO REFINANCIAMIENTO UPG 1 - 3</td><td>x</td></tr>
<tr><td>{fecha}</td><td>{folio}</td><td>BANCO</td><td>{capital}</td><td>0</td><td>0</td><td>0</td><td>{total}</td></tr>
</table></body></html>"""


def _dia_gph(raiz: Path, dia: str, lote=LOTE, folio="900001", capital="2,454.37", total="2,500.00",
             fecha="2026-11-19") -> Path:
    c = raiz / "gph" / "estados_cuenta" / dia
    (c / "html").mkdir(parents=True, exist_ok=True)
    (c / "html" / f"{lote}_1PHC.html").write_text(_HTML.format(fecha=fecha, folio=folio, capital=capital, total=total),
                                                  encoding="utf-8")
    (c / "estados_cuenta.xlsx").write_bytes(b"x")
    return c


# 1. Lector de Neodata -----------------------------------------------------------------------------------------

def test_neo_solo_pagos_aplicados_y_sin_datos_personales(tmp_path):
    c = _dia_neo(tmp_path, "2026-11-24", [
        _fila_neo(),
        _fila_neo(folio="", fecha="", total=".0000", concepto="PLAN DE CREDITO REFINANCIAMIENTO UPG 1- 4"),  # por pagar
        _fila_neo(folio="900002", total="0"),                                                               # sin aplicar
        _fila_neo(lote="", folio="900003"),                                                                 # consulta --id
    ])
    pagos = estados_cuenta_neo.leer(c)
    assert list(pagos) == [LOTE]
    assert pagos[LOTE] == [{"fecha": "2026-11-19", "folio": "900001", "plan": "PLAN DE CREDITO REFINANCIAMIENTO UPG 1",
                            "capital": 2454.37, "total": 2500.0}]
    assert not any(k.startswith("cliente") for p in pagos[LOTE] for k in p)


def test_neo_lote_descargado_sin_pagos_aplicados_queda_vacio(tmp_path):
    c = _dia_neo(tmp_path, "2026-11-24", [_fila_neo(folio="", fecha="", total="0", concepto="PLAN DE CREDITO 1- 1")])
    assert estados_cuenta_neo.leer(c) == {LOTE: []}


# 2. Paridad: los dos orígenes entregan el mismo esquema -----------------------------------------------------------

def test_paridad_gph_y_neodata(tmp_path):
    gph = estados_cuenta_gph.leer(_dia_gph(tmp_path, "2026-11-24"))
    neo = estados_cuenta_neo.leer(_dia_neo(tmp_path, "2026-11-24", [_fila_neo()]))
    assert gph == neo


def test_plan_de_quita_el_numero_de_mensualidad():
    assert estados_cuenta.plan_de("PLAN DE CREDITO REFINANCIAMIENTO UPG 1- 3") == "PLAN DE CREDITO REFINANCIAMIENTO UPG 1"
    assert estados_cuenta.plan_de("ENGANCHE- 1") == "ENGANCHE"
    assert estados_cuenta.plan_de("PLAN DE CREDITO- 1") == "PLAN DE CREDITO"   # título de sección del GPH (lotes 2014)


# 3. Varios orígenes: gana la descarga más reciente; en empate, el preferido ---------------------------------------

def test_gana_la_descarga_mas_reciente_de_cualquier_origen(tmp_path):
    _dia_gph(tmp_path, "2026-11-20", capital="1.00", total="1.00")
    _dia_neo(tmp_path, "2026-11-24", [_fila_neo()])
    origen: dict[str, str] = {}
    datos, fechas = leer_varias(tmp_path, estados_cuenta, preferido="gph", origen=origen)
    assert fechas[LOTE] == "2026-11-24" and origen[LOTE] == "neo" and datos[LOTE][0]["capital"] == 2454.37


def test_mismo_dia_gana_el_sistema_preferido(tmp_path):
    _dia_gph(tmp_path, "2026-11-24", capital="1.00", total="1.00")
    _dia_neo(tmp_path, "2026-11-24", [_fila_neo()])
    for preferido, capital in (("gph", 1.0), ("neo", 2454.37)):
        origen: dict[str, str] = {}
        datos, _ = leer_varias(tmp_path, estados_cuenta, preferido=preferido, origen=origen)
        assert origen[LOTE] == preferido and datos[LOTE][0]["capital"] == capital


def test_lote_que_solo_esta_en_un_origen_se_toma_de_ahi(tmp_path):
    _dia_gph(tmp_path, "2026-11-20", lote="CMCROO-SOLH-002")
    _dia_neo(tmp_path, "2026-11-24", [_fila_neo()])
    origen: dict[str, str] = {}
    datos, _ = leer_varias(tmp_path, estados_cuenta, preferido="neo", origen=origen)
    assert origen == {LOTE: "neo", "CMCROO-SOLH-002": "gph"} and set(datos) == {LOTE, "CMCROO-SOLH-002"}


def test_la_ventana_de_dias_cuenta_dias_no_carpetas(tmp_path):
    # Dos sistemas el mismo día cuentan como UN día de la ventana.
    _dia_gph(tmp_path, "2026-11-23", lote="CMCROO-VIEH-003")
    _dia_gph(tmp_path, "2026-11-24", lote="CMCROO-GPHH-004")
    _dia_neo(tmp_path, "2026-11-24", [_fila_neo()])
    datos, _ = leer_varias(tmp_path, estados_cuenta, dias=2)
    assert set(datos) == {LOTE, "CMCROO-GPHH-004", "CMCROO-VIEH-003"}


# 4. Compatibilidad: fuentes de un solo origen -------------------------------------------------------------------

class _UnSoloOrigen:
    SISTEMA, CARPETA, TERMINADA = "crm", "algo", "listo.txt"

    @staticmethod
    def leer(carpeta: Path) -> dict:
        return {"CMCROO-UNOH-005": carpeta.name}


def test_fuente_de_un_solo_origen_sigue_igual(tmp_path):
    for dia in ("2026-11-23", "2026-11-24"):
        c = tmp_path / "crm" / "algo" / dia
        c.mkdir(parents=True)
        (c / "listo.txt").write_text("ok", encoding="utf-8")
    assert [o.sistema for o in origenes(_UnSoloOrigen)] == ["crm"]
    datos, fechas = leer_varias(tmp_path, _UnSoloOrigen)
    assert datos == {"CMCROO-UNOH-005": "2026-11-24"} and fechas == {"CMCROO-UNOH-005": "2026-11-24"}


def test_estados_cuenta_declara_neodata_y_gph():
    assert [o.sistema for o in estados_cuenta.ORIGENES] == ["neo", "gph"]
    assert all(isinstance(o, Origen) for o in estados_cuenta.ORIGENES)


# 5. Incremental y lectura completa -------------------------------------------------------------------------------

def test_fechas_por_lote_usa_todos_los_origenes(tmp_path):
    _dia_gph(tmp_path, "2026-11-20", lote="CMCROO-SOLH-002")
    _dia_gph(tmp_path, "2026-11-20")
    _dia_neo(tmp_path, "2026-11-24", [_fila_neo()])
    assert fechas_por_lote(tmp_path, estados_cuenta) == {LOTE: "2026-11-24", "CMCROO-SOLH-002": "2026-11-20"}


def test_incremental_no_vuelve_a_bajar_lo_que_esta_al_dia_en_el_otro_sistema(tmp_path):
    from bitacora.incremental import fechas_fuente
    _dia_gph(tmp_path, "2026-11-23")
    assert fechas_fuente(tmp_path, "estados_cuenta") == {LOTE: "2026-11-23"}


def test_leer_descargas_anota_el_origen_de_cada_lote(tmp_path):
    _dia_gph(tmp_path, "2026-11-20", lote="CMCROO-SOLH-002")
    _dia_neo(tmp_path, "2026-11-24", [_fila_neo()])
    d = leer_descargas(tmp_path, {"estados_cuenta": "neo"})
    assert isinstance(d, Datos)
    assert d.origen["estados_cuenta"] == {LOTE: "neo", "CMCROO-SOLH-002": "gph"}
    assert "neo 1" in d.carpetas["estados_cuenta"] and "gph 1" in d.carpetas["estados_cuenta"]


# 6. vigencia: reubicación con disponible sin estado de cuenta -----------------------------------------------------

def test_reubicacion_con_disponible_sin_estado_de_cuenta_pide_revisar():
    from test_reglas import CTX, _reubicada
    from bitacora.reglas.vigencia import vigencia
    e = _reubicada(8862.79, 115440.01, 110394.61, [5045.40], 8862.79)
    e.tipo_ventana = "EEC"
    e.pagos, e.pagos_fecha = [], ""
    h = vigencia(e, CTX)
    assert h and "SIN estado de cuenta" in h[0].revisar


def test_reubicacion_con_estado_de_cuenta_viejo_pide_revisar():
    from test_reglas import CTX, _reubicada
    from bitacora.reglas.vigencia import vigencia
    e = _reubicada(8862.79, 115440.01, 110394.61, [5045.40], 8862.79)
    e.tipo_ventana = "EEC"
    e.pagos_fecha = (date.today() - timedelta(days=30)).isoformat()
    h = vigencia(e, CTX)
    assert h and "estado de cuenta es del" in h[0].revisar
    e.pagos_fecha = date.today().isoformat()
    assert vigencia(e, CTX) is None


def test_neodata_abono_a_capital_trae_su_monto_en_monto_abono_capital(tmp_path):  # FLAH-057: $5,500 que salía en $0
    fila = _fila_neo(concepto="ABONO CAPITAL - 1", base=".0000", total="5500.0000", MontoAbonoCapital="5500.0000")
    pagos = estados_cuenta_neo.leer(_dia_neo(tmp_path, "2026-12-10", [fila]))
    assert pagos[LOTE][0]["capital"] == 5500.0 and pagos[LOTE][0]["plan"] == "ABONO CAPITAL"


def test_neodata_plan_upg_por_pagar_deja_testigo(tmp_path):  # LAVH-025: calendario UPG sin pagos todavía
    filas = [_fila_neo(concepto="PLAN DE CREDITO 1- 34", base="4598.47", total="4598.47"),
             _fila_neo(folio="", concepto="PLAN DE CREDITO REFINANCIAMIENTO UPG 1- 1", base="2500", total="0", fecha="")]
    pagos = estados_cuenta_neo.leer(_dia_neo(tmp_path, "2026-12-10", filas))[LOTE]
    assert [p["plan"] for p in pagos] == ["PLAN DE CREDITO 1", "PLAN DE CREDITO REFINANCIAMIENTO UPG 1"]
    assert pagos[1]["capital"] == 0 and pagos[1]["folio"] == ""


def test_neodata_reubicacion_no_lleva_testigo(tmp_path):
    filas = [_fila_neo(concepto="ENGANCHE- 1"), _fila_neo(folio="", concepto="PLAN DE CREDITO 1- 9", total="0", fecha="")]
    assert [p["plan"] for p in estados_cuenta_neo.leer(_dia_neo(tmp_path, "2026-12-10", filas))[LOTE]] == ["ENGANCHE"]
