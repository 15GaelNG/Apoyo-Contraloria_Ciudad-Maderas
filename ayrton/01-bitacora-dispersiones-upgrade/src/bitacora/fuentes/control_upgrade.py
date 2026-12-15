"""Control UPGRADE 2025 / 2026 (Google Sheets de ventanilla), pestaña Reestructura, en SOLO LECTURA.

De aquí salen, por lote:
- MONTO A TRASPASAR (NEODATA): el traspaso con el que se hizo la corrida.
- FECHA CONTRALORÍA AVANZA A JURÍDICO: la corrida.
- FECHA EN QUE SE REVISA EXPEDIENTE: el ingreso a ventanilla (ahí Admon hace el traspaso interno).
Los pagos del cliente entre esas dos fechas Admon los mete al traspaso con el mismo folio y el CRM
no los cuenta como dinero nuevo (Bere, junta 20-nov). Un lote puede aparecer varias veces (se avanzó
más de una vez): se toma la fila con la corrida más reciente.
"""

from __future__ import annotations

import re
from datetime import date, datetime

from .base import num

_LOTE = re.compile(r"[A-ZÑ]{6}-[A-ZÑ]{3,5}-\d{3}")


def _fecha(x: str) -> date | None:
    x = str(x or "").strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(x, fmt).date()
        except ValueError:
            continue
    return None


def tipo_origen(x: str) -> str:
    """Columna TIPO ORIGEN del Control: «Normal», «Destino reubicado», «2.º proceso»/«2DO PROCESO», «1.º proceso»…
    → normal | destino_reubicado | 2do | 1er | "" (vacío o «***»)."""
    import unicodedata
    t = unicodedata.normalize("NFKD", str(x or "")).encode("ascii", "ignore").decode().upper()
    if "DESTINO" in t:
        return "destino_reubicado"
    if "PROCESO" in t:
        return "2do" if re.search(r"\b2", t) else "1er" if re.search(r"\b1", t) else ""
    return "normal" if "NORMAL" in t else ""


# Pestañas del Control con lotes cuya comisión se DETIENE hasta que Ventas comparta el esquema (Bere, 25-nov).
# OJO: «LOTES CMCROO/CHNGTO/CPPYUC 2026» y «LOTES CHNGTO SIN BENEFICIOS UPG» son catálogos de qué se puede reubicar
# (cientos de lotes), no listas de comisiones detenidas: NO van aquí.
LISTADOS = {"REUBICACION SIN BENEFICIOS": "REUBICACIÓN SIN BENEFICIOS",
            "LOTES CPCQRO": "REUBICACIÓN ESPECIAL ORIGEN CPCQRO"}


def nivel_mensualidad(aplica_2da: str, aplica_3era: str) -> int | None:
    """Columnas «APLICA 2DA MENS» y «APLICA 3ERA MENS» del Control (10-dic) -> 2, 3, 0 (dice NO) o None (vacías).
    Valores vistos: 2DA = SI/NO; 3ERA = 3era/3ra/SI (3ª), 2da (2ª) o NO."""
    a2, a3 = str(aplica_2da or "").strip().upper(), str(aplica_3era or "").strip().upper()
    if a3.startswith("3") or a3 == "SI":
        return 3
    if a3.startswith("2") or a2 == "SI":
        return 2
    if a2 == "NO" or a3 == "NO":
        return 0
    return None


def _clave(t: str) -> str:
    import unicodedata
    return unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().upper().strip()


def primeros_procesos(pestanas: dict[str, list[list[str]]], fuente: str) -> dict[str, list[dict]]:
    """lote -> procesos en los que ese lote fue el DESTINO (10-dic). Sirve para el segundo proceso: el lote de origen
    de hoy es el destino del primer proceso (Bere, 25-nov 50:00–53:00). Cada proceso trae tipo, fecha de jurídico,
    beneficio (¿ganó superficie? True / False; None = no se sabe) y un detalle con su fuente.
    - CONTROL ADENDUM (Control reestructura viejo) y Reestructura (Control UPGRADE): mismo lote, sin beneficio.
    - CONTROL REUBICACIONES: beneficio si la superficie del lote final es mayor que la del lote original.
    - Reubicación (Control UPGRADE): no trae superficies → beneficio None (se sigue pidiendo confirmar)."""
    out: dict[str, list[dict]] = {}
    for titulo, vals in pestanas.items():
        t = _clave(titulo)
        if not vals:
            continue
        h = [_clave(x) for x in vals[0]]

        def col(prefijo: str) -> int | None:
            return next((i for i, x in enumerate(h) if x.startswith(prefijo)), None)

        c_lote = h.index("LOTE") if "LOTE" in h else None
        c_final, c_jur = col("LOTE FINAL"), col("FECHA CONTRALORIA AVANZA A JURIDICO")
        c_sup = h.index("SUPERFICIE") if "SUPERFICIE" in h else None
        if c_lote is None:
            continue
        mismo_lote = t in ("CONTROL ADENDUM", "REESTRUCTURA")
        if not mismo_lote and t not in ("CONTROL REUBICACIONES", "REUBICACION"):
            continue
        for f in vals[1:]:
            f = f + [""] * (len(h) - len(f))
            jur = f[c_jur].strip() if c_jur is not None else ""
            origen = (_LOTE.findall(f[c_lote].upper()) or [""])[0]
            sup_o = num(f[c_sup]) if c_sup is not None else 0.0
            if mismo_lote:
                if not origen:
                    continue
                tipo = "ADENDUM" if t == "CONTROL ADENDUM" else "REESTRUCTURA"
                procesos = [(origen, False, f"{tipo} de {origen}" + (f", {sup_o:.2f} m²" if sup_o else ""))]
            else:
                procesos = []
                for d in (_LOTE.findall(f[c_final].upper()) if c_final is not None else []):
                    sup_d = _sup_destino(h, f, d)
                    benef = (sup_d > sup_o + 0.01) if sup_o and sup_d else None
                    procesos.append((d, benef, f"REUBICACIÓN de {origen} a {d}"
                                     + (f" ({sup_o:.2f} → {sup_d:.2f} m²)" if sup_o and sup_d else "")))
            for d, benef, det in procesos:
                out.setdefault(d, []).append({"beneficio": benef, "fecha_juridico": jur,
                                              "detalle": det + (f", jurídico {jur}" if jur else "") + f"; {fuente} › {titulo}"})
    return out


def _sup_destino(h: list[str], f: list[str], destino: str) -> float:
    """CONTROL REUBICACIONES: superficie del lote destino (columnas «LOTE n» / «SUP. LOTE n»)."""
    for i, x in enumerate(h):
        if x.startswith("LOTE ") and x[5:].isdigit() and destino in f[i].upper():
            j = f"SUP. LOTE {x[5:]}"
            return num(f[h.index(j)]) if j in h else 0.0
    return 0.0


def leer_primeros_procesos(cliente, ids_upgrade: list[str], ids_viejos: list[str]) -> dict[str, list[dict]]:
    """Lee las pestañas de procesos de los Control UPGRADE y del Control reestructura viejo (solo lectura)."""
    out: dict[str, list[dict]] = {}
    for sheet_id, quiero in [(i, ("Reestructura", "Reubicación")) for i in ids_upgrade] + \
                            [(i, ("CONTROL REUBICACIONES", "CONTROL ADENDUM")) for i in ids_viejos]:
        sh = cliente.open_by_key(sheet_id)
        pestanas = {}
        for p in quiero:
            try:
                pestanas[p] = sh.worksheet(p).get_values()
            except Exception:
                continue
        for lote, ps in primeros_procesos(pestanas, sh.title).items():
            out.setdefault(lote, []).extend(ps)
    return out


def leer_listados(cliente, ids: list[str]) -> dict[str, str]:
    """lote -> nombre del listado (cualquier ID de lote que aparezca en la pestaña: origen o destino)."""
    import unicodedata

    def clave(t: str) -> str:
        return unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode().upper().strip()

    out: dict[str, str] = {}
    for sheet_id in ids:
        sh = cliente.open_by_key(sheet_id)
        for ws in sh.worksheets():
            nombre = LISTADOS.get(clave(ws.title))
            if not nombre:
                continue
            for fila in ws.get_values():
                for celda in fila:
                    for lote in _LOTE.findall(str(celda).upper()):
                        out.setdefault(lote, nombre)
    return out


def leer_google(cliente, ids: list[str]) -> dict[str, dict]:
    """lote DESTINO -> {"traspaso": float, "corrida": date | None, "ventanilla": date | None, "control": libro › pestaña}.
    Lee las pestañas Reestructura y Reubicación. En una reubicación, LOTE es el lote viejo y LOTE FINAL el nuevo:
    se indexa por LOTE FINAL (si no hay, por LOTE). Si un lote aparece varias veces, gana la corrida más reciente."""
    out: dict[str, dict] = {}
    for sheet_id in ids:
        sh = cliente.open_by_key(sheet_id)
        for pestana in ("Reestructura", "Reubicación"):
            try:
                vals = sh.worksheet(pestana).get_values()
            except Exception:
                continue
            if not vals:
                continue
            h = [x.strip().upper() for x in vals[0]]

            def col(prefijo: str) -> int | None:
                return next((i for i, x in enumerate(h) if x.startswith(prefijo)), None)

            c_lote, c_final, c_tras = col("LOTE"), col("LOTE FINAL"), col("MONTO A TRASPASAR")
            c_corr, c_vent = col("FECHA CONTRALOR"), col("FECHA EN QUE SE REVISA")
            c_orig, c_asig = col("TIPO ORIGEN"), col("ASIGNADO A")
            c_m2 = next((i for i, x in enumerate(h) if "APLICA 2DA" in x), None)
            c_m3 = next((i for i, x in enumerate(h) if "APLICA 3ERA" in x or "APLICA 3RA" in x), None)
            if c_lote is None or c_tras is None:
                continue
            for f in vals[1:]:
                f = f + [""] * (len(h) - len(f))
                destinos = _LOTE.findall(f[c_final].strip().upper()) if c_final is not None else []
                destinos = destinos or _LOTE.findall(f[c_lote].strip().upper())[:1]
                fila = {"traspaso": num(f[c_tras]), "corrida": _fecha(f[c_corr]) if c_corr is not None else None,
                        "ventanilla": _fecha(f[c_vent]) if c_vent is not None else None, "control": f"{sh.title} › {pestana}",
                        # Ronda 5 (Bere, 25-nov): segundo proceso = el 5% gratis ya se dio; ASIGNADO A = el asesor bueno
                        "tipo_origen": tipo_origen(f[c_orig]) if c_orig is not None else "",
                        "asignado": f[c_asig].strip() if c_asig is not None else "",
                        # 10-dic: leyenda de 2ª/3ª mensualidad según el Control (None = no la llenaron)
                        "mensualidad": nivel_mensualidad(f[c_m2] if c_m2 is not None else "",
                                                         f[c_m3] if c_m3 is not None else "")}
                for d in destinos:
                    previa = out.get(d)
                    if previa is not None and previa["traspaso"] and not fila["traspaso"]:
                        continue          # una fila sin monto no tapa a otra que sí lo tiene
                    if (previa is None or not previa["traspaso"]
                            or (fila["corrida"] or date.min) >= (previa["corrida"] or date.min)):
                        out[d] = fila
    return out
