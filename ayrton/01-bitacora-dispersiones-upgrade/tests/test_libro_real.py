"""Libro REAL de Bere (25-nov-2026): pestaña del día en sus coordenadas, creación segura y filas fijadas por Bere.

Datos sintéticos: ningún nombre ni dato real de clientes.
"""

from __future__ import annotations

import pytest

from bitacora.hojas import Libro, PestanaProtegida
from bitacora.modelo import Etiqueta, Expediente, Resultado
from bitacora.motor import decision_de_bere
from bitacora.salidas import dia


def _exp(ab="", escrito=None, ac="") -> Expediente:
    return Expediente(lote="CMCROO-PRUH-001", id_lote="1", asignado="BERE",
                      bere={"AB": ab, "AC": ac, "E": "1", "_fila": 9}, escrito=escrito)


# 1. Qué es decisión de Bere --------------------------------------------------------------------------------------

def test_pestana_hecha_a_mano_solo_respeta_etiquetas_manuales():
    assert decision_de_bere(_exp("CASAS")) == Etiqueta.CASAS
    assert decision_de_bere(_exp("SIN SALDO UPGRADE")) is None
    assert decision_de_bere(_exp("")) is None


def test_lo_que_escribio_el_motor_y_bere_no_cambio_se_recalcula():
    assert decision_de_bere(_exp("SIN SALDO UPGRADE", {"etiqueta": "SIN SALDO UPGRADE", "fijado": False})) is None
    # aunque sea una etiqueta "manual": la puso el motor, no ella
    assert decision_de_bere(_exp("NO DISPERSAR", {"etiqueta": "NO DISPERSAR", "fijado": False})) is None


def test_lo_que_bere_cambio_se_respeta_cualquier_etiqueta_y_con_acentos():
    assert decision_de_bere(_exp("CASAS", {"etiqueta": "", "fijado": False})) == Etiqueta.CASAS
    assert decision_de_bere(_exp("SIN SALDO UPGRADE", {"etiqueta": "TICKET", "fijado": False})) == Etiqueta.SIN_SALDO
    assert decision_de_bere(_exp("Modificación Contraloría", {"etiqueta": "TICKET", "fijado": False})) \
        == Etiqueta.MODIFICACION_CONTRALORIA


def test_lo_fijado_sigue_fijado_hasta_que_bere_lo_cambie():
    assert decision_de_bere(_exp("CASAS", {"etiqueta": "CASAS", "fijado": True})) == Etiqueta.CASAS


def test_si_bere_borra_su_etiqueta_el_motor_vuelve_a_decidir():
    assert decision_de_bere(_exp("", {"etiqueta": "CASAS", "fijado": True})) is None


def test_texto_que_no_es_etiqueta_no_se_toma_como_decision():
    assert decision_de_bere(_exp("VER CON DG", {"etiqueta": "TICKET", "fijado": False})) is None


# 2. La pestaña en las coordenadas de Bere -----------------------------------------------------------------------

def test_la_pestana_que_hizo_el_motor_se_lee_en_coordenadas_de_bere():
    from bitacora.fuentes.bitacora_bere import _leer_dia
    # Pestaña del motor: A..AB, ALERTA SISTEMAS, OBSERVACIONES MOTOR (en AC), OBSERVACIONES BERE, AD.. de Bere
    titulos = ["PROYECTO", "B", "C", "D", "ID LOTE"] + [f"X{i}" for i in range(5, 27)] + ["COMENTARIO"]
    titulos += ["ALERTA SISTEMAS", "OBSERVACIONES MOTOR", "OBSERVACIONES BERE", "ASIGNADO A"]
    fila = ["P", "", "CMCROO-PRUH-001", "", "123"] + [""] * 22 + ["CASAS", "ALERTA", "NOTA MOTOR", "NOTA DE BERE", "BERE"]
    arriba = [["CMCROO-PRUH-001", "INDICACION"]] + [[]] * 6
    b = _leer_dia(arriba + [titulos, fila], "25 NOVIEMBRE 2026")
    f = b.filas["123"]
    assert f["AB"] == "CASAS" and f["AC"] == "NOTA DE BERE" and f["AD"] == "BERE"
    assert b.encabezado["AC"] == "OBSERVACIONES BERE" and b.indicaciones["CMCROO-PRUH-001"] == "INDICACION"


def test_la_pestana_hecha_a_mano_se_lee_igual():
    from bitacora.fuentes.bitacora_bere import a_coordenadas_de_bere
    filas = [["PROYECTO", "B", "OBSERVACIONES GENERALES"], ["P", "x", "y"]]
    assert a_coordenadas_de_bere(filas) == filas


def test_escritos_marca_lo_fijado():
    calc = Resultado(_exp(), Etiqueta.SIN_SALDO, [])
    fijo = Resultado(_exp("CASAS"), Etiqueta.CASAS, [], calculo=calc)
    assert dia.escritos([fijo]) == {"1": {"etiqueta": "CASAS", "motor": "SIN SALDO UPGRADE", "fijado": True}}


# 3. Creación segura en el libro real ----------------------------------------------------------------------------

class _Ws:
    def __init__(self, title, id_, index):
        self.title, self.id, self.index = title, id_, index


class _Sh:
    def __init__(self, titulos):
        self.ws = [_Ws(t, i + 100, i) for i, t in enumerate(titulos)]
        self.duplicadas = []

    def worksheets(self):
        return self.ws

    def duplicate_sheet(self, sid, insert_sheet_index, new_sheet_name):
        self.duplicadas.append((sid, insert_sheet_index, new_sheet_name))
        w = _Ws(new_sheet_name, 999, insert_sheet_index)
        self.ws.append(w)
        return w


def _libro(titulos, no_tocar=()):
    lb = Libro.__new__(Libro)
    lb._sh, lb._no_tocar, lb._creadas = _Sh(titulos), {n.upper() for n in no_tocar}, set()
    return lb


def test_crea_la_pestana_de_hoy_junto_a_la_de_bere_y_solo_en_ella_se_escribe():
    lb = _libro(["18 NOVIEMBRE 2026", "20 NOVIEMBRE 2026", "DIRECTORIO GERENTES"])
    assert lb.crear_dia_real("20 NOVIEMBRE 2026", "25 NOVIEMBRE 2026") == 999
    assert lb._sh.duplicadas == [(101, 2, "25 NOVIEMBRE 2026")]
    lb._verificar("25 NOVIEMBRE 2026")                           # permitida: la acaba de crear
    for otra in ("20 NOVIEMBRE 2026", "18 NOVIEMBRE 2026", "DIRECTORIO GERENTES"):
        with pytest.raises(PestanaProtegida):
            lb._verificar(otra)


def test_nunca_sobrescribe_una_pestana_que_ya_existe():
    lb = _libro(["20 NOVIEMBRE 2026", "25 NOVIEMBRE 2026"])
    with pytest.raises(PestanaProtegida, match="YA EXISTE"):
        lb.crear_dia_real("20 NOVIEMBRE 2026", "25 NOVIEMBRE 2026")
    assert lb._sh.duplicadas == []


def test_respeta_no_tocar_y_el_formato_del_nombre():
    lb = _libro(["20 NOVIEMBRE 2026"], no_tocar=["25 NOVIEMBRE 2026"])
    with pytest.raises(PestanaProtegida):
        lb.crear_dia_real("20 NOVIEMBRE 2026", "25 NOVIEMBRE 2026")
    with pytest.raises(PestanaProtegida):
        lb.crear_dia_real("20 NOVIEMBRE 2026", "DIRECTORIO GERENTES")
    assert lb._sh.duplicadas == []


def test_nombre_de_la_pestana_como_bere():
    from datetime import date
    from bitacora.fuentes.bitacora_bere import hoja_mas_reciente, nombre_hoja
    assert nombre_hoja(date(2026, 11, 25)) == "25 NOVIEMBRE 2026"
    assert nombre_hoja(date(2026, 9, 3)) == "03 SEPTIEMBRE 2026"
    assert hoja_mas_reciente(["20 NOVIEMBRE 2026", nombre_hoja(date(2026, 11, 25))]) == "25 NOVIEMBRE 2026"


# 4. La foto en la columna oculta y la segunda corrida del día ------------------------------------------------------

def test_la_foto_oculta_se_lee_por_lote():
    from bitacora.fuentes.bitacora_bere import _leer_dia
    titulos = ["PROYECTO", "B", "C", "D", "ID LOTE"] + [f"X{i}" for i in range(5, 27)] + ["COMENTARIO"]
    titulos += ["ALERTA SISTEMAS", "OBSERVACIONES MOTOR", "OBSERVACIONES BERE", "ASIGNADO A", "ETIQUETA MOTOR"]
    base = ["P", "", "CMCROO-PRUH-001", ""]
    filas = [[]] * 7 + [titulos,
                        base + ["1"] + [""] * 22 + ["CASAS", "", "", "", "BERE", "SIN SALDO UPGRADE"],
                        base + ["2"] + [""] * 22 + ["", "", "", "", "BERE", "FIJADO BERE: CASAS"]]
    b = _leer_dia(filas, "25 NOVIEMBRE 2026")
    assert b.escritos == {"1": {"etiqueta": "SIN SALDO UPGRADE", "fijado": False}, "2": {"etiqueta": "CASAS", "fijado": True}}
    assert "AU" not in b.filas["1"] and b.filas["1"]["AD"] == "BERE"     # la foto no se cuela a las columnas de Bere
    assert decision_de_bere(_exp("CASAS", b.escritos["1"])) == Etiqueta.CASAS


def test_pestana_hecha_a_mano_no_trae_foto():
    from bitacora.fuentes.bitacora_bere import _leer_dia
    b = _leer_dia([[]] * 7 + [["PROYECTO", "B", "C", "D", "ID LOTE"], ["P", "", "X", "", "1"]], "20 NOVIEMBRE 2026")
    assert b.escritos is None


class _LibroFalso:
    """Pestaña del motor ya publicada; registra lo que se escribe."""
    def __init__(self, valores):
        self.v, self.celdas, self.formatos = valores, {}, []

    def abrir_dia_real_del_motor(self, nombre, titulos, fila):
        return 7

    def valores(self, nombre):
        return self.v

    def ajustar(self, *a, **k):
        pass

    def escribir_celdas(self, nombre, celdas, formulas=False):
        self.celdas.update(celdas)

    def formato(self, nombre, req):
        self.formatos += req

    def quitar_formatos_condicionales(self, nombre, contiene="", si=None):
        return 0


def _pestana_publicada(ab_por_lote: dict, foto_por_lote: dict, con_estado: bool = True):
    """Pestaña del día como la deja el motor (con ESTADO desde el 27-nov; sin él, la del 26-nov) + foto, con lo que
    Bere haya cambiado."""
    titulos = (["ESTADO"] if con_estado else []) + ["ALERTA SISTEMAS", "OBSERVACIONES MOTOR", "OBSERVACIONES BERE"]
    ancho = 28 + len(titulos) - 1 + 18 + 1      # OBSERVACIONES MOTOR es la AC de Bere (una de sus 18 columnas)
    enc = [""] * ancho
    enc[0], enc[4], enc[27] = "PROYECTO", "ID LOTE", "COMENTARIO"
    enc[28:28 + len(titulos)], enc[-1] = titulos, "ETIQUETA MOTOR"
    i = {t: 28 + k for k, t in enumerate(titulos)}
    filas = [[""] * ancho for _ in range(7)] + [enc]
    for lote, ab in ab_por_lote.items():
        f = [""] * ancho
        f[4], f[27], f[-1] = lote, ab, foto_por_lote[lote]
        f[i["OBSERVACIONES MOTOR"]], f[i["OBSERVACIONES BERE"]] = "NOTA VIEJA DEL MOTOR", "NOTA DE BERE"
        filas.append(f)
    return filas


def _generada(lote, ab, foto):
    f = [""] * dia.N_TOTAL
    f[4], f[27], f[29], f[30], f[-1] = lote, ab, "ALERTA NUEVA", "NOTA NUEVA DEL MOTOR", foto
    return f


def test_segunda_corrida_actualiza_lo_del_motor_y_respeta_lo_de_bere(tmp_path):
    from types import SimpleNamespace
    from bitacora.cli import _actualizar_bere
    lb = _LibroFalso(_pestana_publicada(
        {"1": "SIN SALDO UPGRADE", "2": "CASAS", "3": "", "4": "TICKET"},
        {"1": "SIN SALDO UPGRADE", "2": "SIN SALDO UPGRADE", "3": "CASAS", "4": ""}))
    filas = [["enc"], _generada("1", "TICKET", "TICKET"), _generada("2", "CASAS", "FIJADO BERE: CASAS"),
             _generada("3", "SIN SALDO UPGRADE", "SIN SALDO UPGRADE"), _generada("4", "OK", "OK")]
    _actualizar_bere(lb, "25 NOVIEMBRE 2026", filas, SimpleNamespace(salida=tmp_path))
    c = lb.celdas
    # 1: Bere no la tocó -> el motor pone su etiqueta nueva y actualiza la foto
    assert c["AB9"] == "TICKET" and c["AX9"] == "TICKET"
    # 2: Bere la cambió a CASAS -> se queda la suya, y la foto la marca FIJADA
    assert "AB10" not in c and c["AX10"] == "FIJADO BERE: CASAS"
    # 3: Bere la dejó vacía -> el motor vuelve a decidir
    assert c["AB11"] == "SIN SALDO UPGRADE"
    # 4: sin foto -> no se sabe quién la puso: COMENTARIO no se toca
    assert "AB12" not in c and "AX12" not in c
    # las columnas del motor se reescriben siempre (ALERTA en AD, nota en AE, ESTADO en AC); OBSERVACIONES BERE (AF) nunca
    assert all(c[f"AE{n}"] == "NOTA NUEVA DEL MOTOR" and c[f"AD{n}"] == "ALERTA NUEVA" for n in (9, 10, 11, 12))
    assert c["AC9"].startswith('=IF(AB9="","REVISAR"') and "CATÁLOGO ETIQUETAS" in c["AC9"]
    assert not any(k.startswith("AF") for k in c)


def test_actualizar_pestana_del_26_nov_sin_estado(tmp_path):
    """La pestaña de hoy, hecha antes del catálogo (sin ESTADO), se sigue pudiendo actualizar: columnas por título."""
    from types import SimpleNamespace
    from bitacora.cli import _actualizar_bere
    lb = _LibroFalso(_pestana_publicada({"1": "SIN SALDO UPGRADE"}, {"1": "SIN SALDO UPGRADE"}, con_estado=False))
    _actualizar_bere(lb, "26 NOVIEMBRE 2026", [["enc"], _generada("1", "TICKET", "TICKET")], SimpleNamespace(salida=tmp_path))
    c = lb.celdas
    assert c["AB9"] == "TICKET" and c["AC9"] == "ALERTA NUEVA" and c["AD9"] == "NOTA NUEVA DEL MOTOR" and c["AW9"] == "TICKET"
    assert not any(k.startswith("AE") for k in c)       # OBSERVACIONES BERE (AE en esa pestaña) no se toca


def test_revisar_y_ventas_viejo_no_son_decision_de_bere(tmp_path):
    """REVISAR escrito por el motor (foto REVISAR) y el chip viejo «VENTAS» (= CONFIRMAR CON VENTAS) no cuentan como
    cambios de Bere: el motor sigue decidiendo."""
    from types import SimpleNamespace
    from bitacora.cli import _actualizar_bere
    lb = _LibroFalso(_pestana_publicada({"1": "REVISAR", "2": "VENTAS"}, {"1": "REVISAR", "2": "VENTAS"}))
    _actualizar_bere(lb, "27 NOVIEMBRE 2026", [["enc"], _generada("1", "OK", "OK"), _generada("2", "TICKET", "TICKET")],
                     SimpleNamespace(salida=tmp_path))
    assert lb.celdas["AB9"] == "OK" and lb.celdas["AB10"] == "TICKET"


def test_formula_de_lote_administrado_por_bere():
    from bitacora.salidas import libro
    # solo con COMENTARIO lleno: si Bere lo deja en blanco, el lila se quita al instante
    assert libro.formula_administrado() == '=AND($AB9<>"",OR(LEFT($AX9,13)="FIJADO BERE: ",$AB9<>$AX9))'
    assert libro.FIRMA_REGLA in libro.formula_administrado()
    req = libro.formato_administrado(7, 442)
    rangos = req[0]["addConditionalFormatRule"]["rule"]["ranges"]
    assert [(r["startColumnIndex"], r["startRowIndex"]) for r in rangos] == [(2, 8), (27, 8)]   # C y AB desde la fila 9


def test_al_duplicar_una_pestana_del_motor_no_se_insertan_otra_vez_las_columnas():
    from bitacora.fuentes.bitacora_bere import es_del_motor
    del_motor = ["PROYECTO", "COMENTARIO", "ALERTA SISTEMAS", "OBSERVACIONES MOTOR", "OBSERVACIONES BERE", "ETIQUETA MOTOR"]
    de_bere = ["PROYECTO", " COMENTARIO", "OBSERVACIONES GENERALES", "ASIGNADO A"]
    assert es_del_motor(del_motor) and not es_del_motor(de_bere)


def test_segunda_corrida_agrega_al_final_los_lotes_nuevos_del_panel(tmp_path):
    """3-dic: un lote que entró al panel después de la primera corrida se agrega debajo, con sus fórmulas en su
    renglón y el formato de las demás filas; los demás no se mueven."""
    from types import SimpleNamespace
    from bitacora.cli import _actualizar_bere
    lb = _LibroFalso(_pestana_publicada({"1": "SIN SALDO UPGRADE", "2": "OK"},
                                        {"1": "SIN SALDO UPGRADE", "2": "REVISADO SIN DISPERSAR"}))
    lb.rangos, lb.copias, lb.filtros = [], [], []
    lb.escribir_rango = lambda nombre, celda, filas, formulas=True: lb.rangos.append((celda, filas))
    lb.copiar_formato = lambda nombre, modelo, desde, hasta, cols: lb.copias.append((modelo, desde, hasta))
    lb.extender_filtro = lambda nombre, hasta: lb.filtros.append(hasta)
    filas = [["enc"], _generada("1", "SIN SALDO UPGRADE", "SIN SALDO UPGRADE"), _generada("2", "OK", "OK"),
             _generada("77", "REVISAR", "REVISAR")]
    _actualizar_bere(lb, "03 DICIEMBRE 2026", filas, SimpleNamespace(salida=tmp_path))
    (celda, nuevas), = lb.rangos
    assert celda == "A11" and len(nuevas) == 1 and nuevas[0][4] == "77"     # debajo de los renglones 9 y 10
    assert nuevas[0][dia.indice_insertada("ESTADO")].startswith('=IF(AB11=""')
    assert lb.copias == [(dia.FILA_DATOS, 11, 11)] and lb.filtros == [11]
