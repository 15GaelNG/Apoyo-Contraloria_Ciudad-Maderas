"""Gateway a Google Sheets (cuenta de servicio).

Reglas de seguridad, en código y no solo de palabra:
- Solo escribe en pestañas cuyo nombre empieza con PREFIJO ("AUTO ") — las que crea el motor.
  ÚNICA excepción (libro real de Bere, 25-nov): `crear_dia_real` crea la pestaña del día ("25 NOVIEMBRE 2026")
  duplicando la última de Bere, SOLO si no existe; después se puede escribir únicamente en esa pestaña recién creada.
  Y `asegurar_catalogo` (26-nov, autorizado por Ayrton): la pestaña CATÁLOGO ETIQUETAS, con ese nombre exacto.
- Nunca escribe en las pestañas de `no_tocar` (config.toml), aunque tengan el prefijo.
- Al reescribir una pestaña del día, CONSERVA lo que las personas escribieron en las
  columnas humanas (CONFIRMADO POR, ETIQUETA FINAL, NOTAS), emparejando por ID LOTE.
"""

from __future__ import annotations

import re
from pathlib import Path

import gspread
from gspread.utils import rowcol_to_a1

PREFIJO = "AUTO "
_DIA_REAL = re.compile(r"^\d{2} (ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE) \d{4}$")


class PestanaProtegida(Exception):
    pass


class Libro:
    def __init__(self, sheet_id: str, llave: Path | None, no_tocar: tuple[str, ...] = (),
                 cliente: gspread.Client | None = None):
        # cliente = OAuth de la persona (app de Bere); si no, la cuenta de servicio de `llave`.
        self._sh = (cliente or gspread.service_account(filename=str(llave))).open_by_key(sheet_id)
        self._no_tocar = {n.strip().upper() for n in no_tocar}
        self._creadas: set[str] = set()   # pestañas del día que este proceso creó en el libro real

    # ---------- seguridad ----------
    def _verificar(self, nombre: str) -> None:
        if nombre in getattr(self, "_creadas", ()):
            return
        if not nombre.startswith(PREFIJO):
            raise PestanaProtegida(f"'{nombre}' no es una pestaña del motor (deben empezar con '{PREFIJO}')")
        if nombre.strip().upper() in self._no_tocar:
            raise PestanaProtegida(f"'{nombre}' está en la lista no_tocar de config.toml")

    def _pestana(self, nombre: str, filas: int, cols: int, indice: int):
        self._verificar(nombre)
        try:
            ws = self._sh.worksheet(nombre)
            if ws.row_count < filas or ws.col_count < cols:
                ws.resize(rows=max(filas, ws.row_count), cols=max(cols, ws.col_count))
            return ws
        except gspread.WorksheetNotFound:
            return self._sh.add_worksheet(title=nombre, rows=max(filas, 50), cols=max(cols, 10), index=indice)

    # ---------- escritura ----------
    def escribir(self, nombre: str, filas: list[list], indice: int = 0, filtro: bool = True, formulas: bool = False) -> int:
        """Vuelve a crear la pestaña desde cero con `filas` (así no se acumulan formatos viejos).
        Con formulas=False los textos se guardan tal cual (fechas como texto, sin conversiones).
        Devuelve el id interno de la pestaña (para aplicar formatos)."""
        self._verificar(nombre)
        cols = max(len(f) for f in filas)
        try:
            self._sh.del_worksheet(self._sh.worksheet(nombre))
        except gspread.WorksheetNotFound:
            pass
        ws = self._sh.add_worksheet(title=nombre, rows=max(len(filas) + 5, 200 if formulas else 0), cols=max(cols, 10), index=indice)
        ws.update(range_name="A1", values=[[_valor(v) for v in f] for f in filas],
                  value_input_option="USER_ENTERED" if formulas else "RAW")
        if filtro:
            ws.freeze(rows=1)
            ws.set_basic_filter(f"A1:{rowcol_to_a1(len(filas), cols)}")
        return ws.id

    def duplicar(self, origen: str, nombre: str, indice: int) -> int:
        """Crea `nombre` como copia exacta de `origen` (formato, fórmulas, validaciones), reemplazando
        la que ya exista. Ambas deben ser pestañas del motor. Devuelve el id de la nueva."""
        self._verificar(origen)
        self._verificar(nombre)
        try:
            self._sh.del_worksheet(self._sh.worksheet(nombre))
        except gspread.WorksheetNotFound:
            pass
        ws = self._sh.duplicate_sheet(self._sh.worksheet(origen).id, insert_sheet_index=indice, new_sheet_name=nombre)
        return ws.id

    def crear_dia_real(self, origen: str, nombre: str) -> int:
        """Libro REAL de Bere: crea `nombre` como copia de su pestaña `origen` (formato, listas, filas 1–7), junto a
        ella. Se niega si `nombre` ya existe (nunca sobrescribe una pestaña de Bere), si no tiene forma de pestaña del
        día o si está en no_tocar. Devuelve el id de la nueva; solo en ella se podrá escribir después."""
        if not _DIA_REAL.match(nombre) or not _DIA_REAL.match(origen):
            raise PestanaProtegida(f"'{nombre}' / '{origen}' no tienen forma de pestaña del día (DD MES AAAA)")
        if nombre.strip().upper() in self._no_tocar:
            raise PestanaProtegida(f"'{nombre}' está en la lista no_tocar de config.toml")
        pestanas = {w.title: w for w in self._sh.worksheets()}
        if nombre in pestanas:
            raise PestanaProtegida(f"'{nombre}' YA EXISTE en el libro: no se sobrescribe (bórrala a mano si es del motor)")
        o = pestanas[origen]
        ws = self._sh.duplicate_sheet(o.id, insert_sheet_index=o.index + 1, new_sheet_name=nombre)
        self._creadas.add(nombre)
        return ws.id

    def encabezado(self, nombre: str, fila: int) -> list[str]:
        """Solo lectura: los títulos de una fila de cualquier pestaña (para saber cómo viene armada)."""
        return [str(v).strip().upper() for v in self._sh.worksheet(nombre).row_values(fila)]

    def existe(self, nombre: str) -> bool:
        return any(w.title == nombre for w in self._sh.worksheets())

    def abrir_dia_real_del_motor(self, nombre: str, titulos: tuple[str, ...], fila_encabezado: int) -> int:
        """Libro REAL: permite ACTUALIZAR `nombre` solo si es una pestaña del día que hizo el motor (sus encabezados
        traen `titulos`, p. ej. ALERTA SISTEMAS y OBSERVACIONES MOTOR). Devuelve su id."""
        if not _DIA_REAL.match(nombre) or nombre.strip().upper() in self._no_tocar:
            raise PestanaProtegida(f"'{nombre}' no se puede actualizar (forma del nombre o no_tocar)")
        ws = self._sh.worksheet(nombre)
        enc = {str(v).strip().upper() for v in ws.row_values(fila_encabezado)}
        if not all(t in enc for t in titulos):
            raise PestanaProtegida(f"'{nombre}' no la hizo el motor (sin {', '.join(titulos)}): no se toca")
        self._creadas.add(nombre)
        return ws.id

    def quitar_formatos_condicionales(self, nombre: str, contiene: str = "", si=None) -> int:
        """Borra las reglas de formato condicional cuya fórmula contiene `contiene` (las del motor; las de Bere no la
        traen), o las que cumplen `si(regla)`. Sirve para reemplazar la regla sin duplicarla, también si cambió de
        versión. Devuelve cuántas quitó."""
        self._verificar(nombre)
        if si is None:
            def si(cf):
                return any(contiene in str(v.get("userEnteredValue", ""))
                           for v in cf.get("booleanRule", {}).get("condition", {}).get("values", []))
        meta = self._sh.fetch_sheet_metadata({"fields": "sheets(properties(sheetId,title),conditionalFormats)"})
        s = next((x for x in meta.get("sheets", []) if x["properties"]["title"] == nombre), None)
        if not s:
            return 0
        indices = [i for i, cf in enumerate(s.get("conditionalFormats", [])) if si(cf)]
        if indices:
            sid = s["properties"]["sheetId"]
            self._sh.batch_update({"requests": [{"deleteConditionalFormatRule": {"sheetId": sid, "index": i}}
                                                for i in sorted(indices, reverse=True)]})
        return len(indices)

    def valores(self, nombre: str) -> list[list[str]]:
        self._verificar(nombre)
        return self._sh.worksheet(nombre).get_values()

    def escribir_celdas(self, nombre: str, celdas: list[tuple[str, object]], formulas: bool = False) -> None:
        """Escribe celdas sueltas (A1, valor) en una sola llamada, como texto (RAW) o como fórmulas."""
        self._verificar(nombre)
        if celdas:
            self._sh.worksheet(nombre).batch_update([{"range": a1, "values": [[_valor(v)]]} for a1, v in celdas],
                                                    value_input_option="USER_ENTERED" if formulas else "RAW")

    def asegurar_catalogo(self, nombre: str, filas: list[list]) -> tuple[int, bool]:
        """La pestaña CATÁLOGO ETIQUETAS (de la que sale la columna ESTADO). Se crea al final del libro si no existe; si
        existe, se reescribe solo si cambió. Nunca borra la pestaña. Devuelve (id, ¿se escribió?)."""
        from .salidas.catalogo import NOMBRE
        if nombre != NOMBRE or nombre.strip().upper() in self._no_tocar:
            raise PestanaProtegida(f"'{nombre}' no es la pestaña del catálogo")
        self._creadas.add(nombre)
        texto = [[str(v) for v in f] for f in filas]
        try:
            ws = self._sh.worksheet(nombre)
            actual = [[c for c in f] for f in ws.get_values()]
            ancho = max(len(f) for f in texto)
            if [(f + [""] * ancho)[:ancho] for f in actual if any(f)] == [(f + [""] * ancho)[:ancho] for f in texto if any(f)]:
                return ws.id, False
            ws.clear()
        except gspread.WorksheetNotFound:
            ws = self._sh.add_worksheet(title=nombre, rows=len(filas) + 5, cols=max(len(f) for f in filas),
                                        index=len(self._sh.worksheets()))
        ws.update(range_name="A1", values=texto, value_input_option="RAW")
        return ws.id, True

    def tamano(self, nombre: str) -> tuple[int, int]:
        ws = self._sh.worksheet(nombre)
        return ws.row_count, ws.col_count

    def insertar_columna(self, nombre: str, indice: int, hereda_izquierda: bool = True) -> None:
        """Inserta una columna en `indice` (base 0); hereda el formato de la izquierda o de la derecha."""
        self._verificar(nombre)
        sid = self._sh.worksheet(nombre).id
        self._sh.batch_update({"requests": [{"insertDimension": {"range": {"sheetId": sid, "dimension": "COLUMNS",
                                                                          "startIndex": indice, "endIndex": indice + 1},
                                                                "inheritFromBefore": hereda_izquierda}}]})

    def escribir_rango(self, nombre: str, celda: str, filas: list[list], formulas: bool = True) -> None:
        self._verificar(nombre)
        self._sh.worksheet(nombre).update(range_name=celda, values=[[_valor(v) for v in f] for f in filas],
                                          value_input_option="USER_ENTERED" if formulas else "RAW")

    def ajustar(self, nombre: str, filas: int, cols: int, limpiar: str = "", solo_crecer: bool = False) -> None:
        """Deja la pestaña con exactamente `filas` x `cols` (o al menos, con solo_crecer) y borra los valores (no el
        formato) de `limpiar`."""
        self._verificar(nombre)
        ws = self._sh.worksheet(nombre)
        if limpiar:
            ws.batch_clear([limpiar])
        ws.resize(rows=max(filas, ws.row_count) if solo_crecer else filas, cols=max(cols, ws.col_count))

    def copiar_formato(self, nombre: str, fila_modelo: int, desde: int, hasta: int, cols: int) -> None:
        """Filas `desde`..`hasta` (base 1, inclusive) con el formato y la validación (el chip de COMENTARIO) de
        `fila_modelo`. Para las filas que se agregan debajo de las que traía la copia de la pestaña (3-dic)."""
        self._verificar(nombre)
        if hasta < desde:
            return
        sid = self._sh.worksheet(nombre).id
        # Dos pegados: PASTE_FORMAT no lleva la lista desplegable (comprobado 3-dic), PASTE_DATA_VALIDATION sí.
        self._sh.batch_update({"requests": [{"copyPaste": {
            "source": {"sheetId": sid, "startRowIndex": fila_modelo - 1, "endRowIndex": fila_modelo,
                       "startColumnIndex": 0, "endColumnIndex": cols},
            "destination": {"sheetId": sid, "startRowIndex": desde - 1, "endRowIndex": hasta,
                            "startColumnIndex": 0, "endColumnIndex": cols},
            "pasteType": tipo}} for tipo in ("PASTE_FORMAT", "PASTE_DATA_VALIDATION")]})

    def extender_filtro(self, nombre: str, hasta: int) -> None:
        """Alarga el filtro de la pestaña hasta el renglón `hasta` (base 1) CONSERVANDO lo que Bere tenga filtrado u
        ordenado (setBasicFilter sin sus criterios se los borraría). Sin filtro, no hace nada."""
        self._verificar(nombre)
        ws = self._sh.worksheet(nombre)
        meta = self._sh.fetch_sheet_metadata({"fields": "sheets(properties(sheetId),basicFilter)"})
        filtro = next((s.get("basicFilter") for s in meta.get("sheets", [])
                       if s.get("properties", {}).get("sheetId") == ws.id), None)
        fin = (filtro or {}).get("range", {}).get("endRowIndex")
        if not filtro or fin is None or fin >= hasta:   # sin filtro, filtro sin límite abajo, o ya alcanza
            return
        filtro["range"]["endRowIndex"] = hasta
        self._sh.batch_update({"requests": [{"setBasicFilter": {"filter": filtro}}]})

    def leer_humanas(self, nombre: str, col_id: int, cols_humanas: list[int]) -> dict[str, list]:
        """id de lote -> valores actuales de las columnas humanas (para no perderlos al re-publicar).
        Busca la fila de encabezados (la que tiene PROYECTO en la columna A)."""
        try:
            valores = self._sh.worksheet(nombre).get_all_values()
        except gspread.WorksheetNotFound:
            return {}
        inicio = next((i + 1 for i, f in enumerate(valores) if f and f[0] == "PROYECTO"), 1)
        out = {}
        for f in valores[inicio:]:
            if len(f) > col_id and f[col_id]:
                out[f[col_id]] = [f[c] if c < len(f) else "" for c in cols_humanas]
        return out

    def formato(self, nombre: str, requests: list[dict]) -> None:
        """Aplica formatos (batchUpdate) a una pestaña del motor."""
        self._verificar(nombre)
        if requests:
            self._sh.batch_update({"requests": requests})

    def agregar_fila(self, nombre: str, encabezado: list, fila: list, indice: int = 0) -> None:
        """Agrega una fila al final (para la bitácora de corridas). Crea la pestaña si no existe."""
        ws = self._pestana(nombre, 2, len(encabezado), indice)
        if not ws.row_values(1):
            ws.update(range_name="A1", values=[encabezado])
        ws.append_row([_valor(v) for v in fila], value_input_option="USER_ENTERED")


def _valor(v):
    if v is None:
        return ""
    if isinstance(v, (int, float, str)):
        return v
    return str(v)
