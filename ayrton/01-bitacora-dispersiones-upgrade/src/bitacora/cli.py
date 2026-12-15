"""Línea de comandos.

    uv run python -m bitacora generar   # lee bitácora + descargas, aplica reglas, deja salida/ (xlsx de vista previa)
    uv run python -m bitacora validar   # compara el esqueleto A–Y generado contra la pestaña de Bere
"""

from __future__ import annotations

import argparse
import json
from collections import Counter
from datetime import datetime

from openpyxl import Workbook

from . import config as config_mod
from .expediente import construir
from .fuentes import leer_descargas
from .fuentes import bitacora_bere
from .fuentes.base import num
from .modelo import Etiqueta
from .motor import evaluar_todos
from .reglas.base import Contexto
from .salidas import dia, evidencia


def _cargar(cfg):
    from . import cuenta_lectura
    if cfg.bere_sheet_id and cuenta_lectura.hay_sesion(cfg):
        print("Leyendo bitácora de Bere EN VIVO desde Google Sheets (solo lectura)")
        bit, directorio = bitacora_bere.leer_google(cuenta_lectura.para_leer(cfg), cfg.bere_sheet_id)
    else:
        print(f"Leyendo bitácora de Bere desde el archivo {cfg.bitacora_bere.name} (no hay sesión de lectura)")
        bit, directorio = bitacora_bere.leer(cfg.bitacora_bere)
    print(f"  pestaña {bit.hoja}: {len(bit.filas)} lotes; directorio: {len(directorio)} periodos")
    from .fuentes.estados_cuenta import SISTEMA_DE_CONFIG
    datos = leer_descargas(cfg.descargas, {"estados_cuenta": SISTEMA_DE_CONFIG.get(cfg.estados_cuenta, "gph")})
    for nombre, carpeta in datos.carpetas.items():
        print(f"  {nombre:<24} {carpeta}")
    # Los lotes de la hoja = los del panel de hoy: entran los nuevos, salen los que ya no están (3-dic).
    from . import universo
    cambios = universo.ajustar(bit, datos["panel"])
    print(f"  panel de hoy: {universo.texto(cambios)}")
    if cambios.aviso:
        datos.avisos.append(cambios.aviso)
    datos.cambios_universo = cambios
    exps = construir(bit, datos, None if cfg.todos else cfg.asignados)
    # Segunda corrida del día: la pestaña más reciente es la de HOY y sus OK son de hoy, no de ayer (10-dic).
    de_hoy = bit.hoja == bitacora_bere.nombre_hoja(datetime.now().date())
    for e in exps:
        e.hoja_de_hoy = de_hoy
    # Qué escribió el motor en COMENTARIO de esa pestaña: la columna oculta ETIQUETA MOTOR; si no la tiene (pestañas de
    # antes del 25-nov por la tarde), el archivo local de la PC que la publicó.
    escritos = bit.escritos if bit.escritos is not None else leer_escritos(cfg, bit.hoja)
    if escritos is not None:
        for e in exps:
            e.escrito = escritos.get(e.id_lote)
        print(f"  la pestaña {bit.hoja} la escribió el motor: lo que Bere cambió en COMENTARIO se respeta")
    if cfg.control_ids and cuenta_lectura.hay_sesion(cfg):
        from .fuentes import control_upgrade
        try:
            control = control_upgrade.leer_google(cuenta_lectura.para_leer(cfg), list(cfg.control_ids))
        except Exception as ex:   # sin permiso o sin red: la hoja sale igual, sin los datos del Control
            control = {}
            datos.avisos.append(f"No se pudo leer el Control UPGRADE ({type(ex).__name__}): sin traspasos ni "
                                "fechas de corrida/ventanilla; las VENTAS reubicadas quedan para revisar")
        try:   # pestañas «Reubicacion sin beneficios» / «LOTES CPCQRO»: comisión detenida hasta que haya esquema
            listados = control_upgrade.leer_listados(cuenta_lectura.para_leer(cfg), list(cfg.control_ids))
        except Exception:
            listados = {}
        try:   # 10-dic: primer proceso de los «Destino reubicado» / «2.º proceso» (Control UPGRADE + Control reestructura)
            necesitan = [e for e in exps if (control.get(e.lote) or {}).get("tipo_origen") in ("2do", "destino_reubicado")]
            primeros = control_upgrade.leer_primeros_procesos(cuenta_lectura.para_leer(cfg), list(cfg.control_ids),
                                                               list(cfg.control_reestructura_ids)) if necesitan else {}
        except Exception as ex:
            primeros = {}
            datos.avisos.append(f"No se pudo leer el primer proceso de los segundos procesos ({type(ex).__name__})")
        for e in exps:
            e.control = control.get(e.lote)
            e.primer_proceso = [p for o in e.reubicada_de for p in primeros.get(o, [])]
            if e.control and e.control.get("mensualidad") is not None:   # 10-dic: el Control también la trae
                e.leyenda_control = e.control["mensualidad"]
                e.leyenda_mensualidad = max(e.leyenda_mensualidad, e.leyenda_control)
            e.listado = next((listados[x] for x in (e.lote, *e.reubicada_de) if x in listados), "")
        print(f"  Control UPGRADE (solo lectura): {len(control)} lotes; {sum(1 for e in exps if e.control)} de los nuestros; "
              f"{sum(1 for e in exps if e.listado)} en listados de comisión detenida")
    try:   # catálogo de contratos de Neodata (caché del Downloader, 0 peticiones): explica «Neodata en $0»
        from .fuentes import neodata_catalogo
        catalogo_neo = neodata_catalogo.leer(cfg.downloader, {e.lote for e in exps})
        for e in exps:
            e.contratos_neodata = catalogo_neo.get(e.lote, [])
    except Exception as ex:
        datos.avisos.append(f"No se pudo leer el catálogo de contratos de Neodata ({type(ex).__name__}): "
                            "los lotes con Neodata en $0 quedan sin explicación")
    print(f"  {'TODOS los lotes de la pestaña' if cfg.todos else 'asignados a ' + ', '.join(cfg.asignados)}: {len(exps)} lotes")
    return bit, directorio, datos, exps


def generar(cfg) -> dict:
    bit, directorio, datos, exps = _cargar(cfg)
    resultados = evaluar_todos(exps, Contexto(cfg, directorio))
    hoja_dia = dia.tabla(resultados, bit.encabezado)
    hojas_ev = evidencia.tablas(resultados, datos)

    cfg.salida.mkdir(parents=True, exist_ok=True)
    resumen = {"generado": datetime.now().isoformat(timespec="minutes"), "hoja_bere": bit.hoja, "cabecera": bit.cabecera,
               "carpetas": datos.carpetas, "avisos": datos.avisos,
               "etiquetas": Counter(str(r.etiqueta) for r in resultados),
               "con_revision_manual": sum(1 for r in resultados if r.revisar),
               # lo que ve Bere en la hoja: REVISAR en el chip, o una etiqueta con «VERIFICAR» en la observación
               "para_revisar": sum(1 for r in resultados if r.etiqueta == Etiqueta.REVISAR),
               "con_advertencia": sum(1 for r in resultados if dia.advertencia(r)),
               "lotes_nuevos": len(getattr(datos.cambios_universo, "nuevos", []) or []),
               "lotes_quitados": len(getattr(datos.cambios_universo, "quitados", []) or [])}
    (cfg.salida / "dia.json").write_text(json.dumps({"resumen": resumen, "dia": hoja_dia, "evidencia": hojas_ev,
                                                     "escritos": dia.escritos(resultados)},
                                                    ensure_ascii=False, default=str), encoding="utf-8")
    wb = Workbook()
    wb.active.title = bit.hoja
    for f in hoja_dia:
        wb.active.append(f)
    for nombre, filas in hojas_ev.items():
        ws = wb.create_sheet(nombre)
        for f in filas:
            ws.append(f)
    wb.save(cfg.salida / "vista_previa.xlsx")

    print("\nEtiquetas sugeridas:")
    for et, n in resumen["etiquetas"].most_common():
        print(f"  {et:<26} {n}")
    print(f"  para revisar (REVISAR): {resumen['para_revisar']} · con advertencia (VERIFICAR): {resumen['con_advertencia']}")
    for a in datos.avisos:
        print(f"  AVISO: {a}")
    print(f"\nSalida: {cfg.salida}")
    return resumen


def validar(cfg) -> None:
    """¿El esqueleto que armamos desde el panel coincide con lo que Bere pegó?"""
    bit, _, _, exps = _cargar(cfg)
    ok, total = Counter(), Counter()
    for e in exps:
        gen = dia.esqueleto(e)
        for col, valor in gen.items():
            if col in ("X", "AA", "Z"):
                continue
            b = e.bere.get(col)
            total[col] += 1
            igual = str(valor or "").strip() == str(b or "").strip() or (num(valor) == num(b) and num(b) != 0)
            ok[col] += igual
    print("\nEsqueleto generado vs pestaña de Bere (lotes asignados):")
    for col in dia.COLUMNAS:
        if total[col]:
            print(f"  {col:<3} {bit.encabezado.get(col, ''):<38} {ok[col]}/{total[col]}")


# Leyenda que agrega el motor en las filas 1–7 (junto a la de Bere), solo si la celda está vacía.
LEYENDA_MOTOR = {(3, "AH"): "YA DISPERSADO",
                 (3, "AI"): "LOTE QUE YA SE DISPERSO EN UNA BITACORA ANTERIOR Y YA NO APARECE EN EL PANEL DE DISPERSION"}


def _leyenda_motor(filas: list[list]) -> None:
    from openpyxl.utils import column_index_from_string
    for (fila, col), texto in LEYENDA_MOTOR.items():
        c = column_index_from_string(col) - 1
        while len(filas) < fila:
            filas.append([])
        f = filas[fila - 1]
        f.extend([""] * (c + 1 - len(f)))
        if str(f[c] or "").strip() in ("", texto):
            f[c] = texto


def _publicar_dia(lb, nombre_dia: str, filas: list[list], cabecera: list[list], cfg) -> None:
    """La pestaña del día es una copia de AUTO PLANTILLA (formato idéntico al de Bere):
    filas 1–7 = indicaciones vigentes de Bere, fila 8 = encabezados, datos desde la fila 9.
    Se insertan ESTADO, ALERTA SISTEMAS y OBSERVACIONES BERE: lo de Bere se recorre (dia.INSERCIONES)."""
    from .salidas import dia, libro

    n = len(filas) - 1
    ultima = dia.FILA_DATOS + n - 1
    _asegurar_catalogo(lb)
    sid = lb.duplicar(libro.PLANTILLA_NOMBRE, nombre_dia, indice=1)
    for col, _, hereda in dia.orden_de_insercion():   # de derecha a izquierda
        lb.insertar_columna(nombre_dia, dia.COLUMNAS.index(col), hereda)
    ultima_col = dia.en_auto("AT")
    lb.ajustar(nombre_dia, filas=max(ultima, dia.FILA_DATOS) + 2, cols=dia.N_TOTAL, limpiar=f"A{dia.FILA_DATOS}:{ultima_col}")
    if cabecera:  # los errores de fórmula de Bere llegan como texto largo ("#N/A (Did not find…)"): se dejan como los ve ella
        limpia = [["#N/A" if str(v).startswith("#N/A") else v for v in f] for f in cabecera]
        _leyenda_motor(limpia)
        lb.escribir_rango(nombre_dia, "A1", [dia.insertar(f, [""] * len(dia.INSERCIONES)) for f in limpia], formulas=False)
    lb.escribir_rango(nombre_dia, f"A{dia.FILA_ENCABEZADO}", [filas[0]], formulas=False)
    lb.escribir_rango(nombre_dia, f"A{dia.FILA_DATOS}", filas[1:], formulas=True)
    lb.formato(nombre_dia, libro.formato_dia(sid, n) + libro.formato_foto(sid, proteger=False) + libro.formato_administrado(sid, n))
    _estado_y_catalogo(lb, nombre_dia, sid, n, migrar=True)
    return sid, n


def _asegurar_catalogo(lb) -> None:
    """ANTES de escribir los lotes: una fórmula que apunta a una pestaña que aún no existe se queda rota (#REF!)
    aunque la pestaña se cree después (ensayo 26-nov: los 442 lotes salían REVISAR)."""
    from .salidas import catalogo

    cid, escrito = lb.asegurar_catalogo(catalogo.NOMBRE, catalogo.tabla())
    if escrito:
        lb.formato(catalogo.NOMBRE, catalogo.formato_catalogo(cid))
        print(f"  pestaña «{catalogo.NOMBRE}» escrita")


def _estado_y_catalogo(lb, nombre: str, sid: int, n: int, migrar: bool) -> None:
    """Esquema de dos columnas (26-nov): la pestaña CATÁLOGO ETIQUETAS (de ella sale ESTADO) y los colores de ESTADO.
    `migrar` (la pestaña de base aún no tenía ESTADO): además, la lista desplegable de COMENTARIO con las etiquetas del
    catálogo y la leyenda de las filas 1–6 por familia. Después se heredan al duplicar (con los colores de chip que Bere
    ponga a mano), así que no se vuelven a tocar."""
    from .salidas import catalogo, dia

    lb.quitar_formatos_condicionales(nombre, si=catalogo.es_regla_estado)    # la copia trae las de ayer
    lb.formato(nombre, catalogo.colores_estado(sid, dia.indice_insertada(catalogo.TITULO), dia.FILA_DATOS - 1, n))
    if migrar:
        i_ab = dia.COLUMNAS.index(dia.COL_COMENTARIO)
        filas, colores = catalogo.leyenda(i_ab)
        lb.escribir_rango(nombre, f"{dia.COL_COMENTARIO}1", filas, formulas=False)
        lb.formato(nombre, catalogo.lista_etiquetas(sid, i_ab, dia.FILA_DATOS - 1, n) + catalogo.formato_leyenda(sid, colores))
        print("  primera pestaña con ESTADO: lista desplegable y leyenda (filas 1–6) del catálogo")


def publicar(cfg) -> None:
    """Sube lo de salida/dia.json al Sheet (la pestaña del día se vuelve a crear desde la plantilla)."""
    from .hojas import Libro
    from .salidas import consulta, libro

    from . import cuenta_lectura
    if not cfg.sheet_id:
        raise SystemExit("Falta [sheet] id en config.local.toml")
    if cfg.sheet_id == cfg.bere_sheet_id and not cfg.permitir_bitacora_real:
        raise SystemExit("El Sheet destino es la bitácora REAL de Bere. Por seguridad no se publica ahí "
                         "(se habilita con [sheet] permitir_bitacora_real = true, cuando Bere lo decida).")
    datos = json.loads((cfg.salida / "dia.json").read_text(encoding="utf-8"))
    resumen, filas, evid = datos["resumen"], datos["dia"], datos["evidencia"]
    hoy = datetime.fromisoformat(resumen["generado"]).date()
    nombre_dia = libro.nombre_dia(hoy)
    lb = Libro(cfg.sheet_id, cfg.llave_google, cfg.no_tocar, cliente=cuenta_lectura.para_escribir(cfg))

    print(f"Publicando en el Sheet ({len(filas) - 1} lotes)…")
    lb.escribir(libro.LEEME_NOMBRE, libro.leeme(resumen, nombre_dia), indice=0, filtro=False)
    sid_dia, n_lotes = _publicar_dia(lb, nombre_dia, filas, resumen.get("cabecera", []), cfg)
    for i, (tabla, t_filas) in enumerate(evid.items()):
        lb.escribir(libro.nombre(tabla), t_filas, indice=2 + i)
    # La consulta va AL FINAL: sus fórmulas apuntan a las pestañas de arriba, que se acaban de recrear.
    ev = {tabla: libro.nombre(tabla) for tabla in evid}
    sid_consulta = lb.escribir(libro.CONSULTA_NOMBRE, consulta.tabla(nombre_dia, ev), indice=2, filtro=False, formulas=True)
    lb.agregar_fila(libro.LOG_NOMBRE, ["CORRIDA", "PESTAÑA", "PESTAÑA DE BERE", "LOTES", "ETIQUETAS", "DATOS USADOS", "AVISOS"],
                    [resumen["generado"], nombre_dia, resumen["hoja_bere"], len(filas) - 1,
                     ", ".join(f"{k}: {v}" for k, v in resumen["etiquetas"].items()),
                     ", ".join(f"{k}={v}" for k, v in resumen["carpetas"].items()), "; ".join(resumen["avisos"])],
                    indice=3 + len(evid))
    # Formatos al final, a propósito: el autoformato de Sheets pisa los que se aplican junto a la escritura.
    lb.formato(nombre_dia, libro.formato_numeros_dia(sid_dia, n_lotes))
    lb.formato(libro.CONSULTA_NOMBRE, consulta.formato(sid_consulta, nombre_dia))
    print(f"Listo: https://docs.google.com/spreadsheets/d/{cfg.sheet_id}")


def _escritos_dir(cfg):
    return cfg.salida / "escritos"


def leer_escritos(cfg, hoja: str) -> dict | None:
    """Lo que el motor escribió en COMENTARIO de la pestaña `hoja` del libro real; None si esa pestaña no es del motor."""
    f = _escritos_dir(cfg) / f"{hoja}.json"
    return json.loads(f.read_text(encoding="utf-8")) if f.is_file() else None


def publicar_bere(cfg) -> dict:
    """La pestaña del día en el libro REAL de Bere (25-nov-2026), con el mismo esquema que el libro de prueba.

    - Si NO existe: duplica la última pestaña de Bere con el nombre de hoy (a su derecha), inserta ALERTA SISTEMAS y
      OBSERVACIONES BERE, borra los valores de las filas de lotes y escribe los de hoy + la columna oculta ETIQUETA
      MOTOR (la foto de lo que escribió en COMENTARIO).
    - Si YA existe (se corrió dos veces el mismo día): la ACTUALIZA sin perder lo de Bere (`_actualizar_bere`).
    Solo toca esa pestaña y CATÁLOGO ETIQUETAS (de la que sale ESTADO). Devuelve {"url", "modo", "nombre"}.
    """
    from . import cuenta_lectura
    from .hojas import Libro
    from .salidas import catalogo, libro

    if not cfg.bere_sheet_id:
        raise SystemExit("Falta [bere] sheet_id en config.toml")
    if not cfg.permitir_bitacora_real:
        raise SystemExit("Publicar en la bitácora REAL está apagado: [sheet] permitir_bitacora_real = true en config.local.toml")
    if cfg.modo_prueba and cfg.bere_sheet_id == cfg.bere_sheet_id_real:
        raise SystemExit("Modo prueba: esta PC no publica en el libro real de Bere. Pon en config.local.toml "
                         "[bere] sheet_id = el ID de la COPIA de prueba.")
    cliente = cuenta_lectura.para_escribir(cfg)
    if cliente is None:
        raise SystemExit("No hay sesión de Google con permiso de escritura. Corre: bitacora login")
    datos = json.loads((cfg.salida / "dia.json").read_text(encoding="utf-8"))
    resumen, filas = datos["resumen"], datos["dia"]
    if filas[0][-1] != bitacora_bere.TITULO_FOTO:
        raise SystemExit("dia.json es de una versión anterior: vuelve a correr bitacora generar --todos")
    hoy = datetime.fromisoformat(resumen["generado"]).date()
    if hoy != datetime.now().date():
        raise SystemExit(f"dia.json se generó el {hoy}, no hoy: vuelve a correr bitacora generar --todos")
    origen, nombre = resumen["hoja_bere"], bitacora_bere.nombre_hoja(hoy)
    lb = Libro(cfg.bere_sheet_id, None, cfg.no_tocar, cliente=cliente)

    modo = "actualizada" if lb.existe(nombre) else "creada"
    _asegurar_catalogo(lb)
    if modo == "actualizada":
        sid = _actualizar_bere(lb, nombre, filas, cfg)
    else:
        print(f"Libro de Bere: creando «{nombre}» como copia de «{origen}» ({len(filas) - 1} lotes)…")
        enc_base = lb.encabezado(origen, dia.FILA_ENCABEZADO)
        ya_del_motor = bitacora_bere.es_del_motor(enc_base)
        con_estado = catalogo.TITULO in enc_base
        sid = lb.crear_dia_real(origen, nombre)
        if not ya_del_motor:   # la base es una pestaña hecha a mano: se insertan las columnas del motor
            for col, _, hereda in dia.orden_de_insercion():   # de derecha a izquierda
                lb.insertar_columna(nombre, dia.COLUMNAS.index(col), hereda)
        elif not con_estado:   # base del motor de antes del catálogo (26-nov): solo falta ESTADO, antes de ALERTA
            lb.insertar_columna(nombre, dia.indice_insertada(catalogo.TITULO), False)
            print(f"  «{origen}» es del motor sin ESTADO: se inserta ESTADO")
        else:                  # la base ya es del motor con ESTADO (lo normal desde el 27-nov): ya trae las columnas
            print(f"  «{origen}» ya es del motor: se duplica con sus columnas, sin insertar otra vez")
        from openpyxl.utils import get_column_letter
        n = len(filas) - 1
        ultima = dia.FILA_DATOS + n - 1
        renglones, _ = lb.tamano(nombre)
        lb.ajustar(nombre, filas=ultima + 2, cols=dia.N_TOTAL, solo_crecer=True,
                   limpiar=f"A{dia.FILA_DATOS}:{get_column_letter(dia.N_TOTAL)}{max(renglones, ultima)}")
        lb.escribir_rango(nombre, f"A{dia.FILA_ENCABEZADO}", [filas[0]], formulas=False)
        lb.escribir_rango(nombre, f"A{dia.FILA_DATOS}", filas[1:], formulas=True)
        if ultima > renglones:   # lotes nuevos del panel debajo de lo que traía la copia: mismo formato y chip
            lb.copiar_formato(nombre, dia.FILA_DATOS, renglones + 1, ultima, dia.N_TOTAL)
        lb.formato(nombre, libro.formato_dia(sid, n) + libro.formato_foto(sid))
        [lb.quitar_formatos_condicionales(nombre, f) for f in libro.FIRMAS_DEL_MOTOR]    # la copia trae la de ayer
        lb.formato(nombre, libro.formato_administrado(sid, n))
        _estado_y_catalogo(lb, nombre, sid, n, migrar=not con_estado)
        lb.formato(nombre, libro.formato_numeros_dia(sid, n))   # al final: el autoformato de Sheets pisa los anteriores
        print(f"Libro de Bere: «{nombre}» creada")
    url = f"https://docs.google.com/spreadsheets/d/{cfg.bere_sheet_id}/edit#gid={sid}"
    print(f"Listo: {url}")
    return {"url": url, "modo": modo, "nombre": nombre}


def _norm_etiqueta(t) -> str:
    from .motor import norm_etiqueta
    return norm_etiqueta(t)


def _actualizar_bere(lb, nombre: str, filas: list[list], cfg) -> int:
    """Segunda corrida del día: la pestaña ya existe y Bere pudo haber trabajado en ella.

    Por cada lote (emparejado por ID LOTE, sin mover filas):
    - ALERTA SISTEMAS y OBSERVACIONES MOTOR: se reescriben (son del motor).
    - COMENTARIO: solo si Bere NO lo cambió (es igual a la foto ETIQUETA MOTOR) o lo dejó vacío; si lo cambió, se
      queda el suyo y la foto lo marca FIJADO BERE (mañana se sigue respetando).
    - Nada más: OBSERVACIONES BERE, sus columnas de seguimiento, filtros y orden quedan como están.
    """
    from gspread.utils import rowcol_to_a1
    from openpyxl.utils import column_index_from_string, get_column_letter
    from .fuentes.bitacora_bere import leer_foto, texto_foto
    from .salidas import catalogo, libro

    sid = lb.abrir_dia_real_del_motor(nombre, bitacora_bere.COLUMNAS_DEL_MOTOR, dia.FILA_ENCABEZADO)
    v = lb.valores(nombre)
    titulos = [str(t).strip().upper() for t in v[dia.FILA_ENCABEZADO - 1]]
    col = {t: i for i, t in enumerate(titulos)}
    i_id, i_ab = col["ID LOTE"], col["COMENTARIO"]
    i_al, i_om = col["ALERTA SISTEMAS"], col["OBSERVACIONES MOTOR"]
    i_foto = col.get(bitacora_bere.TITULO_FOTO)
    nueva_foto = i_foto is None
    if nueva_foto:   # pestaña de antes de la columna oculta: se agrega, con la foto del archivo local
        i_foto = dia.N_TOTAL - 1
        lb.ajustar(nombre, filas=len(v), cols=dia.N_TOTAL, solo_crecer=True)
    i_est = col.get(catalogo.TITULO)
    archivo = leer_escritos(cfg, nombre) or {}
    # posiciones en las filas generadas (layout de salidas.dia, con las columnas insertadas)
    g_id, g_ab = dia.COLUMNAS.index(dia.COL_ID_LOTE), dia.COLUMNAS.index(dia.COL_COMENTARIO)
    g_al = dia.indice_insertada("ALERTA SISTEMAS")
    g_om = column_index_from_string(dia.L_OBS_MOTOR) - 1
    generados = {str(f[g_id]).strip(): f for f in filas[1:]}

    def celda(f, i):
        return f[i] if i < len(f) else ""

    celdas, formulas, cuenta = [], [], {"motor": 0, "bere": 0, "sin_dato": 0}
    if nueva_foto:
        celdas.append((rowcol_to_a1(dia.FILA_ENCABEZADO, i_foto + 1), bitacora_bere.TITULO_FOTO))
    vistos = set()
    for n, f in enumerate(v[dia.FILA_DATOS - 1:], start=dia.FILA_DATOS):
        id_lote = str(celda(f, i_id)).strip()
        g = generados.get(id_lote)
        if not g:
            continue
        vistos.add(id_lote)
        celdas += [(rowcol_to_a1(n, i_al + 1), g[g_al]), (rowcol_to_a1(n, i_om + 1), g[g_om])]
        if i_est is not None:   # la fórmula apunta a SU renglón (las filas no se mueven al actualizar)
            formulas.append((rowcol_to_a1(n, i_est + 1), catalogo.formula_estado(n, get_column_letter(i_ab + 1))))
        foto = leer_foto(celda(f, i_foto)) if not nueva_foto else archivo.get(id_lote)
        ab = _norm_etiqueta(celda(f, i_ab))
        if foto is None:            # sin foto no se sabe quién puso la etiqueta: no se toca
            cuenta["sin_dato"] += 1
            continue
        if ab and ab != _norm_etiqueta(foto["etiqueta"]):      # Bere la cambió: se queda la suya, fijada
            cuenta["bere"] += 1
            celdas.append((rowcol_to_a1(n, i_foto + 1), texto_foto(celda(f, i_ab).strip(), True)))
            continue
        cuenta["motor"] += 1
        celdas += [(rowcol_to_a1(n, i_ab + 1), g[g_ab]), (rowcol_to_a1(n, i_foto + 1), g[-1])]
    lb.escribir_celdas(nombre, celdas)
    lb.escribir_celdas(nombre, formulas, formulas=True)
    # Lotes de hoy que la pestaña no tiene (entraron al panel después de la primera corrida): al final, con sus
    # fórmulas apuntando a su renglón y el formato/chip de las demás filas. Los que salieron del panel se quedan
    # hasta mañana: Bere pudo haber trabajado en ellos hoy.
    faltantes = [k for k in generados if k not in vistos]
    if faltantes:
        ultima = max((n for n, f in enumerate(v[dia.FILA_DATOS - 1:], start=dia.FILA_DATOS)
                      if str(celda(f, i_id)).strip()), default=dia.FILA_DATOS - 1)
        nuevas = [dia.a_renglon(generados[k], ultima + 1 + j) for j, k in enumerate(faltantes)]
        hasta = ultima + len(nuevas)
        lb.ajustar(nombre, filas=hasta, cols=dia.N_TOTAL, solo_crecer=True)
        lb.escribir_rango(nombre, f"A{ultima + 1}", nuevas, formulas=True)
        lb.copiar_formato(nombre, dia.FILA_DATOS, ultima + 1, hasta, dia.N_TOTAL)
        lb.extender_filtro(nombre, hasta)
        vistos.update(faltantes)
    if nueva_foto:
        lb.formato(nombre, libro.formato_foto(sid))
    [lb.quitar_formatos_condicionales(nombre, f) for f in libro.FIRMAS_DEL_MOTOR]
    lb.formato(nombre, libro.formato_administrado(sid, len(generados)))
    faltan = len(set(generados) - vistos)
    print(f"Libro de Bere: «{nombre}» ya existía → ACTUALIZADA sin mover filas: COMENTARIO del motor en {cuenta['motor']} "
          f"lotes, {cuenta['bere']} con la etiqueta de Bere (se respeta), {cuenta['sin_dato']} sin foto (no se tocan)"
          + (f"; {len(faltantes)} lotes nuevos del panel agregados al final" if faltantes else "")
          + (f"; {faltan} lotes de hoy no están en la pestaña" if faltan else ""))
    return sid


def login(cfg) -> None:
    """Inicia sesión con la cuenta de la persona. Si config.local define token_escritura (app de Bere), pide
    permiso de escribir en Sheets; si no, solo lectura (bitácora real y Controles)."""
    from . import cuenta_lectura

    escritura = cuenta_lectura.usa_escritura(cfg)
    token = cfg.token_escritura if escritura else cfg.token_lectura
    token.parent.mkdir(parents=True, exist_ok=True)
    cuenta_lectura.login(cfg.cliente_oauth, token, cfg.correo_lectura, escritura=escritura)
    print(f"Sesión de Google guardada en {token.name} (no se imprime su contenido).")


def correr_terminal(cfg, solo_costo: bool = False, si: bool = False) -> None:
    """La corrida completa desde la terminal (la app hace lo mismo con botones)."""
    from .correr import Detenida, correr

    def emitir(ev):
        if ev.get("estado") != "info" or ev.get("paso") != "descargar":
            print(f"[{ev['paso']}] {ev['mensaje']}")
        else:
            print(f"    {ev['mensaje']}")

    def confirmar(plan) -> bool:
        if si:
            return True
        r = input(f"\nSe harán ~{plan.peticiones} peticiones (~{plan.minutos(cfg.intervalo)} min). ¿Descargar? [s/N] ")
        return r.strip().lower() in ("s", "si", "sí")

    try:
        correr(cfg, emitir, confirmar, solo_costo=solo_costo)
    except Detenida as ex:
        raise SystemExit(f"\nDetenido: {ex}")


def main(argv=None) -> None:
    ap = argparse.ArgumentParser(prog="bitacora", description="Bitácora diaria de dispersiones Upgrade")
    ap.add_argument("comando", choices=["generar", "validar", "publicar", "publicar-bere", "login", "correr", "app"])
    ap.add_argument("--config", help="ruta a config.toml (por defecto, la de la carpeta motor)")
    ap.add_argument("--todos", action="store_true", help="generar/correr: todos los lotes de la pestaña de Bere, no solo los asignados")
    ap.add_argument("--solo-costo", action="store_true", help="correr: solo calcula cuántas peticiones serían (no pide nada)")
    ap.add_argument("--si", action="store_true", help="correr: no preguntar antes de descargar (la persona ya dijo que sí)")
    ap.add_argument("--puerto", type=int, default=8765, help="app: puerto local")
    a = ap.parse_args(argv)
    cfg = config_mod.cargar(a.config and __import__("pathlib").Path(a.config))
    if a.todos:
        import dataclasses
        cfg = dataclasses.replace(cfg, todos=True)
    if a.comando == "correr":
        return correr_terminal(cfg, a.solo_costo, a.si)
    if a.comando == "app":
        from .app.servidor import servir
        return servir(cfg, a.puerto)
    {"generar": generar, "validar": validar, "publicar": publicar, "publicar-bere": publicar_bere, "login": login}[a.comando](cfg)
