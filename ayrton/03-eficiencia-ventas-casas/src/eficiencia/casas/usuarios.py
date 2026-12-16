"""Usuarios del CRM y su estado en cualquier fecha (puesto, tipo, estatus, líder, sede).

Trabaja sobre la FOTO del mes (`eficiencia.foto`): la lista de usuarios del día del cierre y el historial de
cambios, ya filtrados con lista blanca por `fuentes.py`. Aquí no se lee ningún archivo.

Estado en una fecha T: se parte de la lista de la foto y se deshacen, del más nuevo al más viejo, los cambios
posteriores a T (cada cambio dice «anterior» → «nuevo»).
"""
from __future__ import annotations

import datetime as dt

# Lista blanca: de la lista solo se leen estas columnas (nunca teléfonos, correos, RFC, CURP ni cuentas).
CAMPOS_LISTA = ("id_usuario", "id_rol", "puesto", "tipo", "tipoUsuario", "nomRes", "estatus", "fac_humano", "simbolico",
                "id_lider", "id_sede", "sede", "grupoSede", "fecha_creacion", "fechaIngreso", "idUsuarioReingreso", "nombre")

# parámetro del historial → campo del estado
CAMPOS_HIST = {"rol": "id_rol", "tipo": "tipo", "estatus": "estatus", "líder": "lider", "sede": "sede",
               "fac_humano": "fac_humano"}

ROL = {"asesor": "7", "coordinador de ventas": "9", "gerente": "3", "subdirector": "2", "gerente casas": "3"}
ESTATUS = {"activo": "1", "inactivo": "0", "inactivo comisionando": "3", "con contraseña provisional": "1"}
NOMBRE_ESTATUS = {"1": "Activo", "0": "Inactivo", "3": "INACTIVO COMISIONANDO"}
PUESTO_ROL = {"7": "ASESOR", "9": "COORDINADOR DE VENTAS", "3": "GERENTE", "2": "SUBDIRECTOR"}
TIPO = {"1": "NORMAL", "2": "MADERAS UPGRADE", "3": "CASAS", "4": "PROTECCIÓN MADERAS", "5": "MEMORIAL", "6": "OOAM",
        "7": "CASAS-TERRENOS", "8": "FLEX", "9": "LIVING"}


def fecha(v) -> dt.datetime | None:
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime.combine(v, dt.time())
    try:
        return dt.datetime.fromisoformat(str(v).strip()[:19])
    except ValueError:
        return None


def norm(campo: str, v):
    if v is None:
        return None
    s = str(v).strip()
    if campo == "id_rol":
        return ROL.get(s.lower(), s)
    if campo == "estatus":
        return ESTATUS.get(s.lower(), s)
    return s


class Usuarios:
    """`lista`: {id: {campos de CAMPOS_LISTA, lider, alta}}; `hist`: {id: [{fecha, campo, antes, despues}]} del más
    viejo al más nuevo; `revisados`: ids a los que ya se les pidió el historial (aunque no tengan cambios)."""

    def __init__(self, lista: dict[str, dict], hist: dict[str, list[dict]], revisados: set[str] | None = None):
        self.lista = lista
        self.hist = {u: [dict(c) for c in cs] for u, cs in hist.items()}
        self.revisados = set(revisados or ())
        self._lider_a_id()

    def _lider_a_id(self):
        """En el historial, «líder» viene con el NOMBRE del jefe, no con su ID: se traduce para poder subir la línea.

        Nombres repetidos (~8 %): primero el líder actual si se llama igual; luego el único con rol de jefe (2, 3, 9);
        luego el único que tiene gente a su cargo hoy; si no, el ID más reciente.
        """
        nrm = lambda v: " ".join(str(v or "").upper().split())
        por_nombre, con_gente = {}, {str(u.get("lider")) for u in self.lista.values()}
        for uid, u in self.lista.items():
            por_nombre.setdefault(nrm(u.get("nombre")), []).append(uid)
        for uid, cambios in self.hist.items():
            actual = str((self.lista.get(uid) or {}).get("lider") or "")
            for c in cambios:
                if c["campo"] != "lider":
                    continue
                for k in ("antes", "despues"):
                    v = c[k]
                    if v in (None, "", "None") or str(v).isdigit():
                        continue
                    c[k] = self._elegir(por_nombre.get(nrm(v), []), actual, con_gente)

    def _elegir(self, ids, actual, con_gente):
        if len(ids) <= 1:
            return ids[0] if ids else None
        if actual in ids:
            return actual
        for filtro in (lambda i: self.lista[i]["id_rol"] in ("2", "3", "9"), lambda i: i in con_gente):
            f = [i for i in ids if filtro(i)]
            if len(f) == 1:
                return f[0]
        return max(ids, key=lambda i: int(i) if i.isdigit() else 0)

    def en(self, uid: str, t: dt.datetime) -> dict | None:
        """Estado del usuario en la fecha t, o None si todavía no existía."""
        hoy = self.lista.get(str(uid))
        if not hoy or (hoy["alta"] and hoy["alta"] > t):
            return None
        e = dict(hoy)
        for c in reversed(self.hist.get(str(uid), [])):
            if c["fecha"] and c["fecha"] > t:
                e[c["campo"]] = c["antes"]
        e["historial_completo"] = str(uid) in self.revisados
        return e

    def linea(self, uid: str, t: dt.datetime) -> dict:
        """Línea de ventas de un usuario en la fecha t, subiendo por «líder»: {coord, ger, sub, dr} (IDs o None).

        Un asesor que tiene asesores a su cargo cuenta como coordinador (en Casas pasa). El primer rol 2 (subdirector)
        es el subdirector; el siguiente rol 2 hacia arriba es el director regional.
        """
        res = {"coord": None, "ger": None, "sub": None, "dr": None}
        actual, vistos = str(uid), {str(uid)}
        for _ in range(8):
            e = self.en(actual, t) or self.lista.get(actual) or {}
            lider = str(e.get("lider") or "")
            if lider in ("", "0", "None") or lider in vistos:
                break
            vistos.add(lider)
            el = self.en(lider, t) or self.lista.get(lider) or {}
            rol = el.get("id_rol")
            if rol in ("7", "9") and not (res["coord"] or res["ger"] or res["sub"]):
                res["coord"] = lider
            elif rol == "3" and not (res["ger"] or res["sub"]):
                res["ger"] = lider
            elif rol == "2":
                if not res["sub"]:
                    res["sub"] = lider
                else:
                    res["dr"] = lider
                    break
            actual = lider
        return res

    def nombre(self, uid) -> str:
        u = self.lista.get(str(uid)) if uid not in (None, "") else None
        return (u.get("nombre") or "").strip().upper() if u else ""

    def a_cargo(self, uid: str, t: dt.datetime) -> int:
        """Cuántos usuarios (activos o inactivos comisionando) lo tenían de líder en la fecha t."""
        if not hasattr(self, "_cand"):
            self._cand = {}
            for o, u in self.lista.items():
                self._cand.setdefault(str(u.get("lider")), set()).add(o)
            for o, cs in self.hist.items():
                for c in cs:
                    if c["campo"] == "lider":
                        for v in (c["antes"], c["despues"]):
                            self._cand.setdefault(str(v), set()).add(o)
        return sum(1 for o in self._cand.get(str(uid), ()) if (e := self.en(o, t)) and str(e.get("lider")) == str(uid)
                   and e["estatus"] in ("1", "3"))

    def cambios_entre(self, uid: str, desde: dt.datetime, hasta: dt.datetime, campos=("id_rol", "estatus", "tipo")):
        return [c for c in self.hist.get(str(uid), []) if c["fecha"] and desde <= c["fecha"] < hasta and c["campo"] in campos
                and c["antes"] != c["despues"]]
