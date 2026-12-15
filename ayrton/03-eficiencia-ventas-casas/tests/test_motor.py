"""Pruebas del motor con datos sintéticos (sin nombres reales)."""
import datetime as dt

from eficiencia import excepciones as ex
from eficiencia.casas import base, pestanas
from eficiencia.casas.usuarios import Usuarios

ALTA = dt.datetime(2025, 1, 10)


def _u(uid, rol="7", tipo="3", estatus="1", lider=None, **kw):
    return {"id_usuario": uid, "id_rol": rol, "puesto": "ASESOR", "tipo": tipo, "estatus": estatus, "lider": lider,
            "sede": "QUERÉTARO", "grupoSede": "1", "alta": kw.pop("alta", ALTA), "nombre": f"PERSONA {uid}", **kw}


def _proc(pid, lote, asesor, fecha, fuente="en_proceso", casa="1", coord="20", ger="30", sub="40"):
    ln = {"idAsesor": asesor, "idCoordinador": coord, "idGerente": ger, "idSubdirector": sub, "idRegional": None}
    return {"idProceso": pid, "idLote": 1000 + int(pid), "nombreLote": lote, "condominio": "C", "proyecto": "P",
            "idCliente": 9, "fuente": fuente, "fecha_apartado": fecha, "fecha_cancelacion": None, "casa": casa,
            "supC": 90, "tipoContrato": "normal", "nombreProceso": "PASO", "lineas": [ln], **ln}


def _mundo():
    lista = {u["id_usuario"]: u for u in (
        _u("1", lider="20"), _u("2", lider="20"), _u("3", lider="20"), _u("4", lider="20", simbolico="1"),
        _u("20", rol="9", lider="30"), _u("30", rol="3", lider="40"), _u("40", rol="2"),
        _u("5", lider="20", alta=dt.datetime(2026, 9, 15)))}
    U = Usuarios(lista, {"3": [{"fecha": dt.datetime(2026, 9, 20), "campo": "id_rol", "antes": "7", "despues": "7"},
                               {"fecha": dt.datetime(2026, 9, 21), "campo": "estatus", "antes": "1", "despues": "1"}]})
    procs = {"1": _proc("1", "LOTE-A", "1", dt.date(2026, 9, 5)),
             "2": _proc("2", "LOTE-B", "2", dt.date(2026, 9, 6), fuente="finalizados"),
             "3": _proc("3", "LOTE-C", "1", dt.date(2026, 8, 30))}
    montos = {"LOTE-A": {"precio_casa": 100.0, "precio_total": 150.0, "aditivas": None, "fuente": "corrida del sistema"}}
    return U, procs, montos


def _armar(reglas=None):
    U, procs, montos = _mundo()
    return base.armar(2026, 9, U, procs, montos, set(), {}, reglas or ex.Reglas())


def test_sin_excepciones_cuenta_ventas_y_sin_ventas():
    filas, res = _armar()
    assert res["ventas"] == 2
    ventas = [f for f in filas if f.get("idProceso")]
    assert {f["LOTE"] for f in ventas} == {"LOTE-A", "LOTE-B"}
    sin = {f["ID ASESOR"] for f in filas if f["ESTATUS EXPEDIENTE"] == "Sin ventas"}
    assert sin == {"3", "4", "5"}            # activos tipo casas sin venta (el simbólico y el nuevo también salen)


def test_pendiente_en_vez_de_cero():
    filas, res = _armar()
    b = next(f for f in filas if f.get("LOTE") == "LOTE-B")
    assert b["PENDIENTE"] and b["MONTO VENTA"] == 0
    a = next(f for f in filas if f.get("LOTE") == "LOTE-A")
    assert not a["PENDIENTE"] and a["MONTO COMISIONABLE"] == 100.0
    assert res["pendientes"] == 1


def test_monto_manual_quita_el_pendiente():
    mon, avisos = ex.montos_manuales([{"lote": "LOTE-B", "precio_casa": "$1,234.50", "fuente": "OC física"},
                                      {"lote": "LOTE-A", "precio_casa": "5", "fuente": ""}])
    assert set(mon) == {"LOTE-B"} and len(avisos) == 1
    filas, _ = _armar(ex.para_mes([], 2026, 9, mon))
    b = next(f for f in filas if f.get("LOTE") == "LOTE-B")
    assert not b["PENDIENTE"] and b["MONTO CONTRATADO"] == 1234.5 and b["FUENTE MONTO"] == "manual: OC física"


def test_excepciones_de_usuario():
    exc, avisos = ex.validar([
        {"tipo": "Excluir del reporte", "id": "3", "razon": "USUARIO PRUEBA TI"},
        {"tipo": "No aplica", "id": "2", "razon": "Incapacidad", "mes": "2026-09"},
        {"tipo": "Sí aplica", "id": "5", "razon": "Reingreso, no es nuevo"},
        {"tipo": "No aplica", "id": "1", "razon": ""},                       # sin razón: no se aplica
        {"tipo": "No aplica", "id": "1", "razon": "otro mes", "mes": "2026-10"},
    ])
    assert len(exc) == 4 and len(avisos) == 1 and "razón" in avisos[0]
    reglas = ex.para_mes(exc, 2026, 9)
    filas, _ = _armar(reglas)
    ids_sin = {f["ID ASESOR"] for f in filas if f["ESTATUS EXPEDIENTE"] == "Sin ventas"}
    assert "3" not in ids_sin
    b = next(f for f in filas if f.get("LOTE") == "LOTE-B")
    assert b["APLICA/NO APLICA"] == "NO APLICA: Incapacidad"
    a = next(f for f in filas if f.get("LOTE") == "LOTE-A")
    assert a["APLICA/NO APLICA"] == "SÍ APLICA EVALUACIÓN"
    nuevo = next(f for f in filas if f["ID ASESOR"] == "5")
    assert nuevo["APLICA/NO APLICA"] == "SÍ APLICA EVALUACIÓN"
    U, _, _ = _mundo()
    tabs = pestanas.armar(filas, 2026, 9, U, reglas)
    fila2 = next(f for f in tabs["ASESORES"] if f["ID ASESOR"] == "2")
    assert fila2["¿GENERÓ VENTAS?"] == "NO APLICA" and fila2["COMENTARIOS CONTRALORIA"] == "NO APLICA: Incapacidad"


def test_excepciones_de_lote():
    exc, _ = ex.validar([{"tipo": "Agregar lote al mes", "id": "LOTE-C", "razon": "Apartado real en septiembre", "mes": "2026-09"},
                         {"tipo": "Quitar lote del mes", "id": "LOTE-A", "razon": "Duplicado"},
                         {"tipo": "Agregar lote al mes", "id": "NO-EXISTE", "razon": "x"}])
    reglas = ex.para_mes(exc, 2026, 9)
    filas, res = _armar(reglas)
    lotes = {f["LOTE"] for f in filas if f.get("idProceso")}
    assert lotes == {"LOTE-B", "LOTE-C"}
    assert res["agregados_por_excepcion"] == 1 and res["quitados_por_excepcion"] == 1
    assert any("NO-EXISTE" in a for a in reglas.avisos)


def test_validar_rechaza_tipo_y_mes_malos():
    exc, avisos = ex.validar([{"tipo": "Perdonar", "id": "1", "razon": "x"},
                              {"tipo": "No aplica", "id": "1", "razon": "x", "mes": "sept"}])
    assert exc == [] and len(avisos) == 2


def test_estado_en_fecha_deshace_cambios_posteriores():
    lista = {"1": _u("1", rol="9")}
    U = Usuarios(lista, {"1": [{"fecha": dt.datetime(2026, 10, 5), "campo": "id_rol", "antes": "7", "despues": "9"}]})
    assert U.en("1", dt.datetime(2026, 10, 1))["id_rol"] == "7"
    assert U.en("1", dt.datetime(2026, 11, 1))["id_rol"] == "9"
