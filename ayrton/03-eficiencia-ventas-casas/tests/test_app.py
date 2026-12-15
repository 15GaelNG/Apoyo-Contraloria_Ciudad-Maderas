"""Panel y corrida: rutas del servidor, cálculo incremental y que nunca se descargue sin «sí»."""
import datetime as dt
import json
import threading
import urllib.request
from http.server import ThreadingHTTPServer

import pytest

from eficiencia import correr as cr
from eficiencia.app import servidor, utiles
from eficiencia.config import Config


def _u(tipo="3", rol="7", lider="9", estatus="1"):
    return {"tipo": tipo, "id_rol": rol, "lider": lider, "estatus": estatus, "sede": "X", "id_sede": "1"}


def test_usuarios_a_revisar_solo_los_que_importan_y_cambiaron():
    anterior = {"1": _u(), "2": _u(), "3": _u(tipo="1"), "9": _u(rol="9", lider="")}
    lista = {"1": _u(), "2": _u(lider="8"), "3": _u(tipo="1", lider="7"), "4": _u(), "8": _u(rol="9", lider=""),
             "9": _u(rol="9", lider="")}
    procs = {"p": {"fecha_apartado": dt.date(2026, 11, 5), "lineas": [{"idAsesor": "1", "idCoordinador": "9"}]}}
    ids, motivos = cr.usuarios_a_revisar(anterior, lista, {"1", "2", "9", "8"}, procs, 2026, 11, ("id_lider", "tipo"))
    # 2 cambió de líder; 4 es nuevo; 8 (jefe nuevo de 2) es nuevo; 3 no es de Casas y no vendió: no importa
    assert ids == ["2", "4", "8"]
    assert motivos == {"nuevos": 2, "cambiaron": 1, "nunca_revisados": 0}


def test_usuarios_a_revisar_sin_foto_anterior_pide_los_nunca_revisados():
    lista = {"1": _u(), "2": _u()}
    ids, motivos = cr.usuarios_a_revisar(None, lista, {"1"}, {}, 2026, 11, ("tipo",))
    assert ids == ["2"] and motivos["nunca_revisados"] == 1


def test_lotes_sin_monto_ignora_cancelados_y_otros_meses():
    procs = {"a": {"fecha_apartado": dt.date(2026, 11, 2), "fuente": "en_proceso", "nombreLote": "L1"},
             "b": {"fecha_apartado": dt.date(2026, 11, 3), "fuente": "cancelados", "nombreLote": "L2"},
             "c": {"fecha_apartado": dt.date(2026, 10, 3), "fuente": "finalizados", "nombreLote": "L3"},
             "d": {"fecha_apartado": dt.date(2026, 11, 9), "fuente": "finalizados", "nombreLote": "L4"}}
    assert cr.lotes_sin_monto(procs, {"L4": {}}, 2026, 11) == ["L1"]


def test_lotes_sin_monto_con_corte_incluye_canceladas_despues_del_corte():
    procs = {"a": {"fecha_apartado": dt.date(2026, 3, 2), "fuente": "cancelados", "nombreLote": "L1",
                   "fecha_cancelacion": dt.date(2026, 6, 1)},
             "b": {"fecha_apartado": dt.date(2026, 3, 3), "fuente": "cancelados", "nombreLote": "L2",
                   "fecha_cancelacion": dt.date(2026, 4, 1)}}
    assert cr.lotes_sin_monto(procs, {}, 2026, 3) == []
    assert cr.lotes_sin_monto(procs, {}, 2026, 3, corte=dt.date(2026, 5, 7)) == ["L1"]


def test_mes_sugerido():
    assert utiles.mes_sugerido(dt.date(2026, 12, 10)) == (2026, 11)
    assert utiles.mes_sugerido(dt.date(2027, 1, 3)) == (2026, 12)


def test_sin_si_no_se_descarga(monkeypatch, tmp_path):
    """Si la persona dice «Ahora no», no se llama a ninguna descarga con --yes."""
    cfg = Config(raiz=tmp_path, downloader=tmp_path, descargas=tmp_path, salida=tmp_path / "salida")
    llamadas = []
    monkeypatch.setattr(cr.Corrida, "revisar", lambda self: None)
    monkeypatch.setattr(cr.Corrida, "base", lambda self: None)
    monkeypatch.setattr(cr.Corrida, "planear", lambda self: cr.Plan([cr.Paso("x", "X", ["casas", "documents"], peticiones=50)]))
    monkeypatch.setattr(cr, "dl", lambda *a, **k: llamadas.append(a) or (0, {}))
    out = cr.correr(cfg, 2026, 11, confirmar=lambda plan: False)
    assert out == {"cancelado": True} and llamadas == []


def test_tope_detiene(monkeypatch, tmp_path):
    cfg = Config(raiz=tmp_path, downloader=tmp_path, descargas=tmp_path, salida=tmp_path / "salida", tope_peticiones=10)
    c = cr.Corrida(cfg, 2026, 11)
    with pytest.raises(cr.Detenida, match="tope"):
        c.descargar(cr.Plan([cr.Paso("x", "X", ["casas", "documents"], peticiones=50)]))


@pytest.fixture
def panel(tmp_path, monkeypatch):
    cfg = Config(raiz=tmp_path, downloader=tmp_path, descargas=tmp_path, salida=tmp_path / "salida")
    monkeypatch.setattr(utiles, "_doctor", lambda c: {"sistemas": {}})
    est = servidor.Estado(cfg)
    srv = ThreadingHTTPServer(("127.0.0.1", 0), servidor._manejador(est, lambda: None))
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{srv.server_address[1]}", est
    srv.shutdown()


def _post(url, cuerpo, tipo="application/json"):
    req = urllib.request.Request(url, data=json.dumps(cuerpo).encode(), headers={"Content-Type": tipo}, method="POST")
    try:
        with urllib.request.urlopen(req) as r:
            return r.status, json.loads(r.read())
    except urllib.error.HTTPError as ex:
        return ex.code, json.loads(ex.read())


def test_panel_rutas(panel):
    url, est = panel
    with urllib.request.urlopen(url + "/api/estado") as r:
        st = json.loads(r.read())
    assert st["fase"] == "libre" and {c["id"] for c in st["conexiones"]} == {"google", "crm", "casas"}
    assert _post(url + "/api/generar", {"mes": "2026-13"})[0] == 400
    assert _post(url + "/api/apagar", {}, tipo="text/plain")[0] == 403
    with urllib.request.urlopen(url + "/index.html") as r:
        assert b"Eficiencia" in r.read()
    with pytest.raises(urllib.error.HTTPError):
        urllib.request.urlopen(url + "/../config.local.toml")


def test_regenerar_sin_foto_avisa(panel):
    url, est = panel
    code, r = _post(url + "/api/regenerar", {"mes": "2026-11"})
    assert code == 200 and r["ok"]
    evs = est.esperar(0, 5)
    for _ in range(20):
        if est.fase in ("fin", "error"):
            break
        evs = est.esperar(len(evs), 1) and est.eventos
    assert est.fase == "error"
    assert any("todavía no se ha generado" in (e.get("mensaje") or "") for e in est.eventos)


def test_base_anterior_completa_lo_que_no_se_descargo(tmp_path):
    from eficiencia import foto
    cfg = Config(salida=tmp_path)
    foto.guardar(cfg, {"anio": 2026, "mes": 10, "revisados": ["1", "2"],
                       "historial": {"1": [{"fecha": "2026-01-02 00:00:00", "campo": "rol"}]},
                       "montos": {"L-1": {"precio_casa": 10}, "L-2": {"precio_casa": 20}},
                       "historial_procesos": {"77": {"pasos": []}}})
    foto.guardar(cfg, {"anio": 2026, "mes": 11, "revisados": ["9"], "historial": {}, "montos": {}})
    base = foto.base_anterior(cfg, (2026, 11))
    assert base["mes"] == 10                               # nunca la del mismo mes
    hist, revisados, montos, hproc = {"2": ["local"]}, {"2"}, {"L-2": {"precio_casa": 99}}, {}
    foto.completar_con_base(base, hist, revisados, montos, hproc)
    assert revisados == {"1", "2"} and hist["2"] == ["local"] and len(hist["1"]) == 1   # lo descargado gana
    assert montos == {"L-1": {"precio_casa": 10}, "L-2": {"precio_casa": 99}}
    assert hproc == {"77": {"pasos": []}}
    assert foto.base_anterior(Config(salida=tmp_path / "vacia"), (2026, 11)) is None


def test_ping_dice_el_codigo_y_la_vieja_se_cierra(tmp_path, monkeypatch):
    cfg = Config(raiz=tmp_path, downloader=tmp_path, descargas=tmp_path, salida=tmp_path / "salida")
    est = servidor.Estado(cfg)
    est.codigo = "viejo"
    srv = ThreadingHTTPServer(("127.0.0.1", 0), servidor._manejador(est, lambda: srv.shutdown()))
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    url = f"http://127.0.0.1:{srv.server_address[1]}"
    assert servidor._ping(url)["codigo"] == "viejo"
    est.fase = "trabajando"                                   # con una corrida en curso no se cierra
    assert servidor._cerrar_vieja(url, espera=1) is False and servidor._ping(url)
    est.fase = "libre"
    assert servidor._cerrar_vieja(url) is True and servidor._ping(url) is None
    srv.server_close()
