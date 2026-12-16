"""Los lotes de la hoja = los del panel de hoy (3-dic): entran los nuevos y salen los que ya no están."""

from datetime import date

from bitacora import universo
from bitacora.fuentes.bitacora_bere import Bitacora
from bitacora.salidas import catalogo, dia


def _bit(*ids):
    return Bitacora(hoja="02 DICIEMBRE 2026", encabezado={},
                    filas={i: {"C": f"CDMSLP-ABEH-{i}", "E": i, "AB": "OK", "AD": "BERE", "_fila": 9 + n}
                           for n, i in enumerate(ids)})


def _panel(*ids):
    return {i: {"idLote": int(i), "nombreLote": f"CNCQRO-LOBH-{i}"} for i in ids}


def test_entran_los_nuevos_y_salen_los_que_ya_no_estan():
    b = _bit("1", "2", "3", "4")
    c = universo.ajustar(b, _panel("1", "2", "3", "77", "50"), hoy=date(2026, 12, 3))
    assert c.quitados == ["4"]
    assert c.nuevos == ["50", "77"]            # en orden de nombre de lote
    assert set(b.filas) == {"1", "2", "3", "50", "77"}
    nuevo = b.filas["77"]
    assert nuevo["AD"] == "BERE" and nuevo["C"] == "CNCQRO-LOBH-77"
    assert nuevo["AE"] == nuevo["AS"] == "=DATE(2026,12,3)"
    assert nuevo["_fila"] > max(b.filas[k]["_fila"] for k in ("1", "2", "3"))   # al final
    assert b.filas["1"]["AB"] == "OK"          # los que siguen no se tocan


def test_panel_incompleto_no_cambia_nada():
    b = _bit(*[str(i) for i in range(10)])
    c = universo.ajustar(b, _panel("1", "2", "99"))   # solo 2 de 10 siguen: descarga rara
    assert c.aviso and not c.nuevos and not c.quitados
    assert len(b.filas) == 10


def test_sin_panel_no_cambia_nada():
    b = _bit("1", "2")
    c = universo.ajustar(b, {})
    assert c.aviso and set(b.filas) == {"1", "2"}


def test_a_renglon_apunta_las_formulas_a_su_renglon():
    fila = [""] * dia.N_TOTAL
    f = dia.a_renglon(fila, 460)
    assert f[dia.indice_insertada(catalogo.TITULO)] == catalogo.formula_estado(460, dia.COL_COMENTARIO)
    assert f"{dia.en_auto('AS')}460" in "".join(str(x) for x in f if str(x).startswith("=NETWORKDAYS"))
