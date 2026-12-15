"""Carga en el Evaluador lo que Silvia reportó a las áreas ANTES del sistema (pestaña «Histórico previo»).

Para qué: «Días de semanas anteriores» busca el mismo tramo (lote + estatus + entrada al estatus) en semanas
anteriores. Sin este histórico, la primera semana trataría como nuevos todos los días acumulados.

Fuentes (copia local; el servidor es solo lectura y no se toca):
  ..\\historico-servidor\\CONTRALORIA|JURIDICO|ADMINISTRACION\\*.xlsx   → lo que mandó a cada área (lote, días, monto)
  ..\\historico-servidor\\SEMANA *\\Reporte de clientes en proceso*.xlsx → snapshots diarios del CRM: de ahí sale la
                                                                          «Entrada al estatus» (su «ÚLTIMO MOVIMIENTO» a
                                                                          veces trae fechas posteriores a la semana)
  DESCUENTOS CH (solo lectura)                                         → si ese lote de esa semana se cobró

Uso:
  python -I cargar_historico.py --probar     # arma los renglones y muestra el resumen; no escribe nada
  python -I cargar_historico.py              # crea/reemplaza «Histórico previo» y actualiza la fórmula
"""
import argparse
import datetime as dt
import glob
import os
import re
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

import gspread
import openpyxl
from google.oauth2.credentials import Credentials

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))                     # con python -I la carpeta del script no está en el path
import construir_evaluador as ce  # noqa: E402
HIST = AQUI.parent / "historico-servidor"
LECTURA = r"C:\Users\Ciudad Maderas\.gcp\token_lectura_bitacora.json"
DESCUENTOS_CH = "1KG4QQ6DVKdhtdXglAr_RDdNVktLXxhI9kW09Bp5O6hw"
AREAS = {"CONTRALORIA": "CONTRALORÍA", "JURIDICO": "JURÍDICO", "ADMINISTRACION": "ADMINISTRACIÓN"}
MES = {m: i + 1 for i, m in enumerate("ene feb mar abr may jun jul ago sep oct nov dic".split())}

# Archivos que NO se usan: son copia exacta de la semana anterior (mismo contenido byte por byte). El bueno del
# 31 ago – 04 sep está en la carpeta «SEMANA 31 AL 04 SEP 26».
DUPLICADOS = {"CONTRALORIA/31 al 04 de septiembre - Contraloría.xlsx",
              "CONTRALORIA/21 al 25 de septiembre - Contraloría.xlsx"}
EXTRA = [("CONTRALORIA", "SEMANA 31 AL 04 SEP 26/31 al 04 de septiembre - Contraloría.xlsx")]
# Nombre equivocado: dice octubre pero trae fechas del 24/11.
SEMANA_FORZADA = {"ADMINISTRACION/23 al 27 de octubre- Admon.xlsx": dt.date(2026, 11, 23)}


def norm(t) -> str:
    t = "".join(c for c in unicodedata.normalize("NFD", str(t or "")) if unicodedata.category(c) != "Mn")
    return " ".join(t.upper().split())


def lunes_del_nombre(nombre: str) -> dt.date:
    m = re.match(r"(\d+)\s+al\s+(\d+)\s+de\s+(\w+)", unicodedata.normalize("NFC", nombre.lower()))
    d1, d2, mes = int(m[1]), int(m[2]), MES[m[3][:3]]
    return dt.date(2026, mes - 1 if d1 > d2 else mes, d1)


def leer_reportes():
    """[(lunes, área, lote, proceso, días, monto, fuente)] — un renglón por lote (el Excel trae uno por puesto)."""
    archivos = []
    for area in AREAS:
        for p in sorted(glob.glob(str(HIST / area / "*.xlsx"))):
            rel = os.path.relpath(p, HIST).replace("\\", "/")
            if rel not in DUPLICADOS and not os.path.basename(p).startswith("~$"):
                archivos.append((area, rel))
    archivos += EXTRA
    salida = {}
    for area, rel in archivos:
        lunes = SEMANA_FORZADA.get(rel) or lunes_del_nombre(os.path.basename(rel))
        filas = list(openpyxl.load_workbook(HIST / rel, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))
        h = next(i for i, f in enumerate(filas) if f and f[0] == "ID LOTE")
        ix = {k: i for i, k in enumerate(filas[h])}
        for f in filas[h + 1:]:
            if not f or not f[1]:
                continue
            clave = (lunes, area, str(f[1]).strip())
            dias = f[ix["DÍAS DE ATRASO"]]
            try:
                monto = float(f[ix["MONTO"]] or 0)
            except (TypeError, ValueError):
                monto = 0
            if clave not in salida:
                salida[clave] = [lunes, area, clave[2], norm(f[ix["PROCESO"]]), dias, 0.0, rel]
            salida[clave][5] += monto
    return list(salida.values())


def leer_snapshots():
    """{fecha: {lote: [(proceso normalizado, entrada, días hábiles)]}}. Desde el 25/11 el CRM recorre los encabezados,
    por eso las columnas se toman por posición respecto a «NÚMERO DEL PASO ACTUAL»."""
    por_dia = {}
    for p in glob.glob(str(HIST / "SEMANA*" / "Reporte de clientes*.xlsx")):
        m = re.search(r"_(\d{4}-\d\d-\d\d)_v(\d+)", p)
        dia, ver = dt.date.fromisoformat(m[1]), int(m[2])
        if dia in por_dia and por_dia[dia][0] <= ver:
            continue                                   # dos versiones del mismo día: la de la mañana
        filas = openpyxl.load_workbook(p, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True)
        next(filas)
        enc = [str(c) for c in next(filas)]
        ip, il = enc.index("NÚMERO DEL PASO ACTUAL"), enc.index("LOTE")
        lotes = defaultdict(list)
        for f in filas:
            if not f[il]:
                continue
            fa = str(f[ip + 1] or "")
            md = re.match(r"(\d+) ", str(f[ip + 2] or ""))
            if re.match(r"\d{4}[-/]\d\d[-/]\d\d", fa):
                lotes[str(f[il]).strip()].append((norm(f[ip - 1]), dt.date.fromisoformat(fa[:10].replace("/", "-")),
                                                  int(md[1]) if md else 0))
        por_dia[dia] = (ver, lotes)
    return {d: v[1] for d, v in por_dia.items()}


# Estatus del CRM que se reportan a cada área (prefijos, sin acentos).
DEL_AREA = {"CONTRALORIA": ("REVISION DE EXPEDIENTE", "VALIDACION DE CONTRATO", "FIRMA DE RL"),
            "JURIDICO": ("GENERACION DE CONTRATOS",),
            "ADMINISTRACION": ("VALIDACION DE ENGANCHE", "TOTAL DE ADEUDO")}


def entrada(snap, lunes, area, lote, proceso):
    """(estatus, entrada) del lote esa semana, del snapshot donde tuvo más días (como `detectar`). Primero con el
    estatus que anotó Silvia; si no aparece (a veces anota otro), con el estatus real del lote dentro de su área."""
    def buscar(acepta):
        mejor = None
        for d in sorted(snap):
            if lunes <= d <= lunes + dt.timedelta(days=4):
                for pr, ent, dias in snap[d].get(lote, []):
                    if acepta(pr) and (mejor is None or dias >= mejor[2]):
                        mejor = (pr, ent, dias)
        return mejor
    m = (buscar(lambda pr: pr == proceso or pr.startswith(proceso[:20]) or proceso.startswith(pr[:20]))
         or buscar(lambda pr: pr.startswith(DEL_AREA[area])))
    return (m[0], m[1]) if m else (proceso, None)


def cobrados():
    """{(lunes, área, lote): $} de « DESC. ATRASOS CASAS» (asunto del correo = semana y área)."""
    gc = gspread.authorize(Credentials.from_authorized_user_file(LECTURA))
    filas = gc.open_by_key(DESCUENTOS_CH).worksheet(" DESC. ATRASOS CASAS").get_all_values()
    c = {k: i for i, k in enumerate(filas[0])}
    out = defaultdict(float)
    for f in filas[1:]:
        if norm(f[c["ESTATUS CONTRALORIA"]]) == "CANCELADO":
            continue
        m = re.search(r"\|\s*([A-ZÁÉÍÓÚ]+)\s*\|?\s*DEL (\d+) AL (\d+) DE (\w+)", f[c["LINK CORREO"]].upper())
        if not m:
            continue
        area = "CONTRALORIA" if norm(m[1]).startswith("CONTRALOR") else norm(m[1])
        lunes = lunes_del_nombre(f"{m[2]} al {m[3]} de {m[4]}")
        try:
            monto = float(f[c["MONTO"]].replace("$", "").replace(",", ""))
        except ValueError:
            monto = 0
        for lote in set(re.findall(r"[A-Z0-9]{5,6}-[A-Z0-9]{3,4}-\d{3}", f[c["OBSERVACIONES"]].replace("\t", ""))):
            out[(lunes, area, lote)] += monto
    return out


def armar():
    snap, ch = leer_snapshots(), cobrados()
    renglones, sin_entrada, corregidos, incid = [], [], [], 0
    for lunes, area, lote, proceso, dias, monto, fuente in sorted(leer_reportes()):
        if not isinstance(dias, (int, float)):
            incid += 1                                  # incidencias ("-"): no cuentan para días de semanas anteriores
            continue
        real, ent = entrada(snap, lunes, area, lote, proceso)
        if ent is None:
            sin_entrada.append((lunes, lote, proceso))
        elif real != proceso:
            corregidos.append((lunes, lote, proceso, real))
        renglones.append([lunes.strftime("%d/%m/%Y"), AREAS[area], lote, real,
                          ent.strftime("%d/%m/%Y") if ent else "", int(dias), monto,
                          ch.get((lunes, area, lote), 0) or "", fuente])
    for x in corregidos:
        print("  estatus corregido con el CRM:", x[0], x[1], x[2], "→", x[3])
    return renglones, sin_entrada, incid


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--probar", action="store_true", help="solo muestra el resumen; no escribe")
    ap.add_argument("--hoja", default=ce.HOJA_ID, help="ID del Sheet del Evaluador (por defecto, el de pruebas)")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    renglones, sin_entrada, incid = armar()
    semanas = sorted({r[0] for r in renglones}, key=lambda s: s[6:] + s[3:5] + s[:2])
    print(f"{len(renglones)} renglones (lote × semana) de {len(semanas)} semanas: {semanas[0]} a {semanas[-1]}. "
          f"Incidencias omitidas: {incid}. Cobrados en CH: {sum(1 for r in renglones if r[7])}.")
    if sin_entrada:
        print(f"Sin entrada al estatus en el snapshot ({len(sin_entrada)}): no van a empatar con el Evaluador:")
        for x in sin_entrada:
            print("  ", x[0], x[1], x[2])
    if a.probar:
        return
    cargar(ce.conectar(a.hoja), renglones)


def cargar(ss, renglones):
    """Crea/reemplaza «Histórico previo» en `ss` y deja al día la fórmula «Días de semanas anteriores»."""
    ws = ce.historico(ss)
    ws.batch_clear([f"A4:{ce.col(len(ce.HIST_ENC) - 1)}1000"])
    ws.update(values=renglones, range_name=f"A4:{ce.col(len(ce.HIST_ENC) - 1)}{3 + len(renglones)}",
              value_input_option="USER_ENTERED")
    ev = ss.worksheet(ce.EV)
    celda = f"{ce.C['Días de semanas anteriores']}{ce.F1 - 1}"
    ev.update(values=[[ce.F["Días de semanas anteriores"]]], range_name=celda, value_input_option="USER_ENTERED")
    print(f"Listo: «{ce.HISTORICO}» con {len(renglones)} renglones; fórmula de {celda} actualizada.")


if __name__ == "__main__":
    main()
