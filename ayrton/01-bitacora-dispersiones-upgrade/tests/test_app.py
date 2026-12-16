"""Pruebas de la app de Bere: config compartida + local, corrida (sin pedir nada al servidor), candados."""

import dataclasses
from pathlib import Path

import pytest

from bitacora import config as config_mod
from bitacora import correr as cr


BASE = """
[rutas]
salida = "salida"
[bere]
sheet_id = "REAL"
[sheet]
no_tocar = ["X"]
[reglas]
fecha_cinco_comisionistas = "2024-03-10"
factor_superficie = 1.05
tolerancia_pesos = 1.0
"""


def _cfg(tmp_path: Path, local: str = "") -> config_mod.Config:
    (tmp_path / "config.toml").write_text(BASE, encoding="utf-8")
    if local:
        (tmp_path / "config.local.toml").write_text(local, encoding="utf-8")
    return config_mod.cargar(tmp_path / "config.toml")


def test_sin_local_usa_valores_por_defecto(tmp_path):
    c = _cfg(tmp_path)
    assert c.estados_cuenta == "gph" and c.intervalo == 5 and c.sheet_id == "" and c.asignados == ()
    assert c.no_tocar == ("X",) and not c.permitir_bitacora_real


def test_el_local_gana_y_se_mezcla_por_seccion(tmp_path):
    c = _cfg(tmp_path, '[pc]\npersona = "BERE"\nestados_cuenta = "NEODATA"\n'
                       '[sheet]\nid = "PROPUESTA"\n[rutas]\ndownloader = "dl"\n')
    assert c.persona == "BERE" and c.estados_cuenta == "neodata" and c.sheet_id == "PROPUESTA"
    assert c.no_tocar == ("X",)                      # lo compartido de [sheet] se conserva
    assert c.downloader == (tmp_path / "dl").resolve()  # rutas relativas contra la carpeta del config


def test_faltantes_avisa_lo_que_no_esta_configurado(tmp_path):
    falta = config_mod.faltantes(_cfg(tmp_path))
    assert any("downloader" in f for f in falta) and any("sheet.id" in f for f in falta)


def test_pc_de_bere_no_pide_libro_de_prueba(tmp_path):
    c = _cfg(tmp_path, "[sheet]\npermitir_bitacora_real = true\n")
    assert not any("sheet.id" in f for f in config_mod.faltantes(c))


def test_publicar_sin_libro_de_prueba_va_directo_al_de_bere(tmp_path, monkeypatch):
    from bitacora import cli
    c = _cfg(tmp_path, "[sheet]\npermitir_bitacora_real = true\n")
    llamadas = []
    monkeypatch.setattr(cli, "publicar", lambda cfg: llamadas.append("prueba"))
    monkeypatch.setattr(cli, "publicar_bere",
                        lambda cfg: llamadas.append("bere") or {"url": "U", "modo": "creada", "nombre": "N"})
    corrida = cr.Corrida.__new__(cr.Corrida)
    corrida.cfg, corrida.eventos = c, []
    corrida.emitir = corrida.eventos.append
    corrida._motor = lambda paso, f: f(c)
    assert corrida.publicar() == "U" and llamadas == ["bere"]


def test_modo_prueba_jamas_publica_en_el_libro_real(tmp_path):
    from bitacora import cli
    # mal configurada: modo prueba pero sin cambiar el libro → se niega antes de abrir Google
    c = _cfg(tmp_path, "[pc]\nmodo_prueba = true\n[sheet]\npermitir_bitacora_real = true\n")
    assert c.modo_prueba and c.bere_sheet_id == c.bere_sheet_id_real == "REAL"
    with pytest.raises(SystemExit, match="Modo prueba"):
        cli.publicar_bere(c)
    # bien configurada: apunta a la copia
    c = _cfg(tmp_path, '[pc]\nmodo_prueba = true\n[bere]\nsheet_id = "COPIA"\n[sheet]\npermitir_bitacora_real = true\n')
    assert c.bere_sheet_id == "COPIA" and c.bere_sheet_id_real == "REAL"


def test_estado_sin_google_no_revienta(tmp_path):
    # PC recién instalada: sin token de Google, la página igual tiene que cargar (para poder conectarlo)
    from bitacora.app import utiles
    c = _cfg(tmp_path, '[pc]\nmodo_prueba = true\n[bere]\nsheet_id = "COPIA"\n[sheet]\npermitir_bitacora_real = true\n'
                       '[rutas]\ntoken_escritura = "no_existe.json"\n')
    r = utiles.libro_bere(c)
    assert r["activo"] and r["existe"] is None and "COPIA" in r["url"]


def test_no_publica_en_la_bitacora_real(tmp_path):
    from bitacora import cli
    c = _cfg(tmp_path, '[sheet]\nid = "REAL"\n')
    with pytest.raises(SystemExit, match="bitácora REAL"):
        cli.publicar(c)


def test_costo_sale_del_texto_del_plan():
    # --neodata-only: por_elemento sigue diciendo 4, pero el costo fino (1 por lote) viene en el texto
    r = {"plan": {"peticiones": None, "estimado": 417, "por_elemento": 4, "previas": 1,
                  "costo": "~418 peticiones (estimado: 1 para la lista y ~417 elementos), 1 cada 6s → ~42 min"}}
    assert cr._peticiones(r) == 418
    assert cr._peticiones({"plan": {"estimado": 10, "por_elemento": 4, "previas": 1}}) == 41


def test_json_final_aunque_haya_texto_antes():
    assert cr._json_final('Pidiendo lista…\n{"estado": "completo", "plan": {"costo": "x"}}') == \
        {"estado": "completo", "plan": {"costo": "x"}}
    assert cr._json_final("sin json") == {}


def test_pasos_gph_vs_neodata(tmp_path):
    c = _cfg(tmp_path)
    p = cr.pasos(dataclasses.replace(c, verificar_montos=True), Path("lotes.txt"), ["CMCROO-CAMH-151", "CDMSLP-ABEH-090"])
    # primero lo completo (señales), luego lo incremental; el estado de cuenta DESPUÉS de la ventanita (27-nov:
    # necesita saber qué reubicaciones tienen disponible)
    assert [x.clave for x in p] == ["panel", "reporte", "mensualidades", "historial_proceso",
                                    "historial_contratacion", "ventana", "estados_cuenta"]
    assert p[6].args[:3] == ["gph", "statements", "--cached-index"] and p[6].args.count("--lot") == 2
    # ventanita con --neodata-only: de todos los lotes, ~1 petición por lote (no hace falta elegir)
    assert p[5].replay and not p[5].incremental and p[5].args[-1] == "--neodata-only" and not p[2].incremental
    vieja = cr.pasos(dataclasses.replace(c, ventana_solo_neodata=False, verificar_montos=True), Path("lotes.txt"), ["A-B-001"])[5]
    assert vieja.incremental and vieja.por_lote == 4 and "--neodata-only" not in vieja.args
    neo = cr.pasos(dataclasses.replace(c, estados_cuenta="neodata", verificar_montos=True), Path("lotes.txt"), [])
    assert neo[6].args == ["neo", "statements", "--lots-file", "lotes.txt"]
    assert neo[6].armar(["A-B-001"], Path("x.txt")) == ["neo", "statements", "--lots-file", "x.txt"]


def test_sesion_vencida_detiene_con_el_sistema():
    p = cr.Paso("estados_cuenta", "Estados de cuenta", ["neo", "statements"])
    with pytest.raises(cr.Detenida) as ex:
        cr._revisar_resultado(p, 1, {"estado": "error", "mensaje": "La sesión de Neodata venció"})
    assert ex.value.sistema == "neo"
    cr._revisar_resultado(p, 0, {"estado": "completo"})   # todo bien: no levanta


def test_tope_de_peticiones(tmp_path):
    c = dataclasses.replace(_cfg(tmp_path), salida=tmp_path / "salida", tope_peticiones=10)
    corrida = cr.Corrida(c)
    plan = cr.Plan(1, Path("l.txt"), [cr.Paso("ventana", "Ventanita", ["crm"], peticiones=50)])
    with pytest.raises(cr.Detenida, match="tope"):
        corrida.descargar(plan)
    assert (tmp_path / "salida" / "corridas").is_dir()


def test_pegar_sesion_solo_cambia_su_linea_del_env(tmp_path):
    from bitacora.app import utiles
    env = tmp_path / ".env"
    env.write_text("DL_CRM_USUARIO=yo\nDL_NEO_SESION=\n# comentario\n", encoding="utf-8")
    utiles._guardar_en_env(env, "DL_NEO_SESION", "abc123abc123")
    utiles._guardar_en_env(env, "DL_GPH_SESION", "zzz")
    assert env.read_text(encoding="utf-8") == "DL_CRM_USUARIO=yo\nDL_NEO_SESION=abc123abc123\n# comentario\nDL_GPH_SESION=zzz\n"


def test_pegar_sesion_rechaza_basura_sin_tocar_el_env(tmp_path):
    from bitacora.app import utiles
    c = dataclasses.replace(_cfg(tmp_path), downloader=tmp_path)
    eventos = []
    assert not utiles.pegar_sesion(c, "neo", "hola mundo", eventos.append)
    assert not (tmp_path / ".env").exists() and eventos[0]["estado"] == "error"
    assert not utiles.pegar_sesion(c, "otro", "abcdefghijkl", eventos.append)


def test_lotes_fuera_del_panel_no_se_descargan(tmp_path):
    import json as _json
    raiz = tmp_path / "descargas"
    dia = raiz / "crm" / "dispersion" / "2026-11-24"
    dia.mkdir(parents=True)
    (dia / "manifiesto.json").write_text("{}", encoding="utf-8")
    (dia / "filas.jsonl").write_text(_json.dumps({"nombreLote": "A-AAAH-001", "tipo_venta": "Reestructura"}), encoding="utf-8")
    c = dataclasses.replace(_cfg(tmp_path), descargas=raiz, salida=tmp_path / "salida")
    corrida = cr.Corrida(c)
    corrida.lotes_corrida = ["A-AAAH-001", "A-AAAH-002"]          # 002 ya se dispersó: no está en el panel
    corrida._actualizar_panel()
    ventana = next(x for x in cr.pasos(c, Path("l.txt"), corrida.lotes_corrida) if x.clave == "ventana")
    assert corrida.lotes_de(ventana) == ["A-AAAH-001"]
    assert corrida._archivo_de(ventana)[-1] == "--neodata-only"
    assert (corrida.carpeta / "lotes_ventana_todos.txt").read_text(encoding="utf-8").split() == ["A-AAAH-001"]
    assert corrida.lotes_de(cr.Paso("panel", "Panel", [])) == ["A-AAAH-001", "A-AAAH-002"]
    assert (corrida.carpeta / "lotes_fuera_del_panel.txt").read_text(encoding="utf-8").split() == ["A-AAAH-002"]



def test_sin_verificar_montos_por_defecto(tmp_path):
    c = _cfg(tmp_path)
    assert not c.verificar_montos
    p = cr.pasos(c, Path("lotes.txt"), ["A-B-001"])
    assert [x.clave for x in p] == ["panel", "reporte", "historial_proceso", "historial_contratacion",
                                    "ventana", "estados_cuenta"]
    edo = p[5]
    assert not edo.incremental          # sin detector: los ~23 de leyenda se bajan completos cada día
    assert p[2].incremental             # los historiales siguen con su señal (estatus en el panel)


def test_cuantos_lotes(tmp_path):
    f = tmp_path / "l.txt"
    f.write_text("A-AAAH-001\n\nA-AAAH-002\n", encoding="utf-8")
    assert cr._cuantos_lotes(["crm", "x", "--lots-file", str(f)]) == 2
    assert cr._cuantos_lotes(["gph", "statements", "--lot", "A", "--lot", "B", "--lot", "C"]) == 3
    assert cr._cuantos_lotes(["crm", "dispersion"]) == 1


def test_panel_se_apaga_solo_sin_ventanas(tmp_path):
    """Sin consola (pythonw) nadie puede cerrar la ventana negra: el panel se apaga solo si nadie lo tiene abierto."""
    from bitacora.app.servidor import Estado
    est = Estado(_cfg(tmp_path))
    assert not est.ocioso(60)            # recién arrancado: se le da tiempo a que abra la ventana
    assert est.ocioso(0)
    est.ventana(+1)
    assert not est.ocioso(0)             # con una ventana abierta, nunca
    est.ventana(-1)
    assert est.ocioso(0)
    est.fase = "trabajando"
    assert not est.ocioso(0)             # ni a media corrida


def test_lista_pesada_del_panel_espera_mas(tmp_path, monkeypatch):
    """27-nov: la lista del panel de Dispersión tarda >2 min en otras PCs; a esa descarga se le sube DL_TIMEOUT."""
    import io
    vistos = {}

    class Falso:
        def __init__(self, cmd, env=None, **kw):
            vistos["env"] = env
            self.stdout, self.stderr, self.returncode = io.StringIO('{"estado": "completo"}'), io.StringIO(""), 0

        def wait(self):
            return 0

    monkeypatch.setattr(cr.subprocess, "Popen", Falso)
    cfg = _cfg(tmp_path)
    cr.dl(cfg, ["crm", "dispersion"], espera_ms=cr.ESPERA_LISTA_MS)
    assert vistos["env"]["DL_TIMEOUT"] == str(cr.ESPERA_LISTA_MS)
    monkeypatch.delenv("DL_TIMEOUT", raising=False)
    cr.dl(cfg, ["crm", "reporte"])
    assert "DL_TIMEOUT" not in vistos["env"]


def test_descarga_que_fallo_toda_no_sale_completa():
    """27-nov: dl dijo «completo» con el panel sin conexión. Si TODO falló se detiene con un mensaje claro."""
    p = cr.Paso("panel", "Panel de dispersión", ["crm", "dispersion"], con_lotes=False)
    r = {"estado": "completo", "avance": {"descargados": 0, "saltados": 0, "fallidos": 1, "vacios": 0}}
    with pytest.raises(cr.Detenida, match="no contestó.*Generar"):
        cr._revisar_resultado(p, 0, r)
    cr._revisar_resultado(p, 0, {"estado": "completo", "avance": {"descargados": 1}})   # bien: no dice nada


def test_sin_conexion_da_mensaje_para_reintentar():
    p = cr.Paso("ventana", "Ventanita de dispersión", ["crm", "dispersion-detail"])
    with pytest.raises(cr.Detenida, match="CRM no contestó a tiempo.*no se repite"):
        cr._revisar_resultado(p, 1, {"mensaje": "sin conexión tras 3 reintentos en Comisiones/getDataDispersionPago."})


def test_texto_avance_dice_lo_retomado():
    r = {"avance": {"descargados": 12, "saltados": 430, "fallidos": 2}}
    assert cr.texto_avance(r) == "12 nuevos · 430 ya estaban de hoy (se retomó) · 2 no se pudieron bajar"
    assert cr.texto_avance({}) == ""


def _corrida_con_respuestas(tmp_path, monkeypatch, respuestas):
    """Una Corrida cuyo `dl` devuelve `respuestas` en orden; registra eventos y esperas (sin dormir de verdad)."""
    eventos, esperas, llamadas = [], [], []

    def dl_falso(cfg, args, emitir=None, paso="", espera_ms=None):
        llamadas.append(args)
        return respuestas.pop(0)

    monkeypatch.setattr(cr, "dl", dl_falso)
    c = cr.Corrida(dataclasses.replace(_cfg(tmp_path), salida=tmp_path / "salida"), eventos.append)
    c.dormir = esperas.append
    return c, eventos, esperas, llamadas


PANEL = cr.Paso("panel", "Panel de dispersión", ["crm", "dispersion"], con_lotes=False)
SIN_CONEXION = (1, {"mensaje": "sin conexión tras 3 reintentos en Comisiones/getDataDispersionPago."})
BIEN = (0, {"estado": "completo", "avance": {"descargados": 1}})


def test_falla_pasajera_se_reintenta_sola_y_retoma(tmp_path, monkeypatch):
    c, ev, esperas, llamadas = _corrida_con_respuestas(tmp_path, monkeypatch, [SIN_CONEXION, SIN_CONEXION, BIEN])
    codigo, r = c._bajar(PANEL, ["crm", "dispersion"], 1, 6)
    assert codigo == 0 and len(llamadas) == 3
    assert esperas == [3 * 60, 5 * 60]
    avisos = [e for e in ev if e.get("estado") == "espera"]
    assert [a["reintento"] for a in avisos] == [1, 2]
    assert "no tienes que hacer nada" in avisos[0]["mensaje"] and "Generar" not in avisos[0]["mensaje"]


def test_tras_los_reintentos_se_rinde_con_mensaje_claro(tmp_path, monkeypatch):
    c, ev, esperas, _ = _corrida_con_respuestas(tmp_path, monkeypatch, [SIN_CONEXION] * 4)
    with pytest.raises(cr.Detenida, match="reintenté solo 3 veces"):
        c._bajar(PANEL, ["crm", "dispersion"], 1, 6)
    assert esperas == [180, 300, 600]


def test_sesion_vencida_no_se_reintenta(tmp_path, monkeypatch):
    """Esperar no arregla una sesión vencida: se detiene de inmediato y pide la acción."""
    c, _, esperas, llamadas = _corrida_con_respuestas(
        tmp_path, monkeypatch, [(1, {"estado": "error", "mensaje": "La sesión del CRM venció"})])
    with pytest.raises(cr.Detenida) as ex:
        c._bajar(PANEL, ["crm", "dispersion"], 1, 6)
    assert not isinstance(ex.value, cr.Pasajera) and ex.value.sistema == "crm"
    assert esperas == [] and len(llamadas) == 1


def test_respuesta_rara_no_se_reintenta(tmp_path, monkeypatch):
    c, _, esperas, _ = _corrida_con_respuestas(tmp_path, monkeypatch, [(1, {"mensaje": "404 en Comisiones/x"})])
    with pytest.raises(cr.Detenida):
        c._bajar(PANEL, ["crm", "dispersion"], 1, 6)
    assert esperas == []


def test_lotes_fallidos_se_reintentan_y_al_final_sigue(tmp_path, monkeypatch):
    parcial = (0, {"estado": "completo", "avance": {"descargados": 40, "fallidos": 2}})
    c, _, esperas, llamadas = _corrida_con_respuestas(tmp_path, monkeypatch, [parcial] * 4)
    codigo, r = c._bajar(PANEL, ["crm", "dispersion"], 1, 6)   # no truena: el último parcial pasa como aviso
    assert len(llamadas) == 4 and cr.avance(r)["fallidos"] == 2


def test_mantener_despierta_no_truena():
    with cr.mantener_despierta():
        pass


def test_estado_de_cuenta_de_reubicaciones_con_disponible(tmp_path, monkeypatch):
    """27-nov (PC nueva de Gus): 102 lotes «SIN ESTADO DE CUENTA». Las reubicaciones con disponible sin estado de
    cuenta al día también se piden, no solo las de leyenda de mensualidad."""
    c = cr.Corrida(dataclasses.replace(_cfg(tmp_path), salida=tmp_path / "salida"))
    c.lotes_corrida = ["A-MENS-001", "A-REUB-002", "A-NADA-003"]
    c.lotes_mensualidad = ["A-MENS-001"]
    monkeypatch.setattr(cr, "reubicadas_sin_estado", lambda cfg, lotes, hoy=None: {"A-REUB-002"})
    edo = cr.Paso("estados_cuenta", "Estados de cuenta", ["neo", "statements"])
    assert c.lotes_de(edo) == ["A-MENS-001", "A-REUB-002"]


def test_lotes_nuevos_del_panel_si_se_descargan(tmp_path):
    """3-dic: el lote que entró al panel va a la hoja de hoy, así que también se le bajan sus datos."""
    import json as _json
    raiz = tmp_path / "descargas"
    dia = raiz / "crm" / "dispersion" / "2026-12-03"
    dia.mkdir(parents=True)
    (dia / "manifiesto.json").write_text("{}", encoding="utf-8")
    (dia / "filas.jsonl").write_text("\n".join(_json.dumps({"nombreLote": n, "tipo_venta": "Reestructura"})
                                               for n in ("A-AAAH-001", "A-AAAH-009")), encoding="utf-8")
    c = dataclasses.replace(_cfg(tmp_path), descargas=raiz, salida=tmp_path / "salida", todos=True)
    corrida = cr.Corrida(c)
    corrida.lotes_corrida = ["A-AAAH-001", "A-AAAH-002"]
    corrida._actualizar_panel()
    ventana = next(x for x in cr.pasos(c, Path("l.txt"), corrida.lotes_corrida) if x.clave == "ventana")
    assert corrida.lotes_de(ventana) == ["A-AAAH-001", "A-AAAH-009"]
    assert (corrida.carpeta / "lotes_nuevos_del_panel.txt").read_text(encoding="utf-8").split() == ["A-AAAH-009"]
    corrida._actualizar_panel()                       # después de bajar el panel otra vez: no se duplica
    assert corrida.lotes_corrida.count("A-AAAH-009") == 1


def test_con_leyenda_incluye_los_que_solo_marca_el_control():  # 10-dic: LATH-088, CIPH-141, AGAH-101 sin estado de cuenta
    from types import SimpleNamespace
    from bitacora.correr import _con_leyenda
    bit = SimpleNamespace(filas={1: {"C": "CSMGTO-LATH-088", "AB": "", "AC": ""}, 2: {"C": "CMCROO-CIPH-141", "AB": "", "AC": ""}})
    cfg = SimpleNamespace(descargas=Path("no-existe"))
    control = {"CSMGTO-LATH-088": {"mensualidad": 2}, "CMCROO-CIPH-141": {"mensualidad": 0}}
    assert _con_leyenda(bit, ["CSMGTO-LATH-088", "CMCROO-CIPH-141"], cfg, control) == ["CSMGTO-LATH-088"]


# --- 11-dic: sin sesión de Neodata no se genera la hoja del día ------------------------------------------------------

def _con_estado_de_cuenta_previo(tmp_path):
    d = tmp_path / "descargas" / "neo" / "estados_cuenta" / "2026-12-10"
    d.mkdir(parents=True)
    (d / "hechos.txt").write_text("CIB-80574\t481227\nMPS-2220\t815008\n", encoding="utf-8")
    return tmp_path / "descargas"


def test_contrato_de_prueba_sale_de_la_ultima_descarga(tmp_path):
    assert cr.contrato_de_prueba_neo(_con_estado_de_cuenta_previo(tmp_path)) == "CIB:80574"
    assert cr.contrato_de_prueba_neo(tmp_path / "nada") is None


def test_neodata_vencida_no_deja_generar(tmp_path, monkeypatch):
    vencida = (0, {"estado": "error", "ok": False, "mensaje": "La sesión de Neodata venció. Copia la cookie ci_session…"})
    c, _, _, llamadas = _corrida_con_respuestas(tmp_path, monkeypatch, [vencida])
    c.cfg = dataclasses.replace(c.cfg, descargas=_con_estado_de_cuenta_previo(tmp_path), estados_cuenta="neodata")
    with pytest.raises(cr.Detenida, match="no se genera la hoja del día") as ex:
        c._probar_neodata()
    assert ex.value.sistema == "neo"
    assert llamadas[0][:4] == ["neo", "statements", "--id", "CIB:80574"]


def test_neodata_vigente_sigue(tmp_path, monkeypatch):
    c, _, _, _ = _corrida_con_respuestas(tmp_path, monkeypatch, [BIEN])
    c.cfg = dataclasses.replace(c.cfg, descargas=_con_estado_de_cuenta_previo(tmp_path), estados_cuenta="neodata")
    c._probar_neodata()   # no truena
