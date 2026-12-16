"""Prepara semanas pasadas para la página de PRUEBAS, «como si fuera lunes».

Convierte los snapshots diarios del servidor (copia local en ..\\historico-servidor\\SEMANA …) al formato de la API del CRM
(el mismo que guarda la descarga diaria de la micro página) y los sube a una carpeta de Drive que Pruebas lee:

  Reportes especiales · PRUEBAS · reproducir/
    datos/casas/en_proceso/AAAA-MM-DD.json + indice.json
    datos/casas/historial-dl.json          (historial que ya bajó `dl`, agrupado por idProceso)

Luego, en la página de Pruebas: Atrasos de casas → la semana → «Generar semana». Pruebas nunca consulta el CRM.
Solo se suben los campos que usa la lógica (sin nombres de clientes ni domicilios).

Uso:
  python -I reproducir.py --login              # una vez: permiso de Drive (drive.file = solo lo que crea este script)
  python -I reproducir.py --validar            # compara el convertidor contra las descargas de dl del 27/11 y 30/11
  python -I reproducir.py --preparar           # crea la carpeta y la comparte con la cuenta de la micro página
  python -I reproducir.py --historial          # sube el historial de dl
  python -I reproducir.py --semana 2026-11-23 [--semana …] [--probar]
  python -I reproducir.py --todas [--probar]
"""
import argparse
import datetime as dt
import glob
import json
import re
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

import openpyxl
from google.auth.transport.requests import AuthorizedSession, Request
from google.oauth2.credentials import Credentials

AQUI = Path(__file__).resolve().parent
HIST = AQUI.parent / "historico-servidor"
GCP = Path(r"C:\Users\Ciudad Maderas\.gcp")
CLIENTE = GCP / "generic-tool.json"
TOKEN = GCP / "token_drive_archivos.json"
ALCANCE = ["https://www.googleapis.com/auth/drive.file"]
ESTADO = AQUI / "reproducir_estado.json"          # IDs de las carpetas creadas (no es secreto; fuera de git)
DL = Path(r"D:\Usuarios\Ciudad Maderas\Documentos\Downloader\descargas\casas")
RAIZ = "Reportes especiales · PRUEBAS · reproducir"
CUENTA_PAGINA = "auxiliar6datos.ci@ciudadmaderas.com"   # dueña de los dos proyectos de Apps Script
API = "https://www.googleapis.com/drive/v3/files"
SUBIR = "https://www.googleapis.com/upload/drive/v3/files"


# ── conversión ─────────────────────────────────────────────────────────────────────────────────────

def norm(t) -> str:
    t = "".join(c for c in unicodedata.normalize("NFD", str(t if t is not None else "")) if unicodedata.category(c) != "Mn")
    return " ".join(t.upper().split())


def snapshots() -> dict:
    """{fecha: ruta} del servidor; si hay dos versiones del mismo día, la de la mañana (menor número de versión)."""
    salida = {}
    for p in glob.glob(str(HIST / "SEMANA*" / "Reporte de clientes*.xlsx")):
        m = re.search(r"_(\d{4}-\d\d-\d\d)_v(\d+)", p)
        dia, ver = dt.date.fromisoformat(m[1]), int(m[2])
        if dia not in salida or ver < salida[dia][0]:
            salida[dia] = (ver, p)
    return {d: v[1] for d, v in salida.items()}


def convertir(ruta) -> list[dict]:
    """Filas de un snapshot del servidor → filas con los nombres de la API. Desde el 25/11 el CRM recorre los encabezados
    a partir de «NÚMERO DEL PASO ACTUAL»: esas columnas se toman por posición (validado contra dl con --validar)."""
    it = openpyxl.load_workbook(ruta, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True)
    next(it)
    enc = [str(c) for c in next(it)]
    ip = enc.index("NÚMERO DEL PASO ACTUAL")
    col = lambda nombre: enc.index(nombre)
    ultima = lambda nombre: len(enc) - 1 - enc[::-1].index(nombre)     # «TIPO DE CONTRATO» sale dos veces desde el 25/11
    i_topo = enc.index("¿ESTUDIO TOPOGRÁFICO?") if "¿ESTUDIO TOPOGRÁFICO?" in enc else None
    salida = []
    for f in it:
        if not f or f[0] is None:
            continue
        g = lambda j: f[j] if j is not None and j < len(f) else None
        fa = str(g(ip + 1) or "")
        mh = re.match(r"\s*(-?\d+)", str(g(ip + 2) or ""))
        mn = re.match(r"\s*(-?\d+)", str(g(ip + 3) or ""))
        mov = norm(g(col("MOVIMIENTO")))
        contrato = norm(g(ultima("TIPO DE CONTRATO")))
        topo = norm(g(i_topo))
        salida.append({
            "idProceso": str(f[col("ID PROCESO")]), "idLote": str(f[col("ID LOTE")]), "nombreLote": str(f[col("LOTE")]).strip(),
            "idCliente": str(f[col("ID CLIENTE")]),
            "nombreProceso": str(g(ip - 1) or ""), "noPaso": str(g(ip) if g(ip) is not None else ""),
            "fechaAvance": fa.replace("/", "-")[:16] + ":00.000" if re.match(r"\d{4}[-/]\d\d[-/]\d\d", fa) else None,
            "diasHabiles": mh[1] if mh else None, "diasNaturales": mn[1] if mn else None,
            "tipoMovimiento": {"NUEVO": "1", "RECHAZO": "2"}.get(mov, "0"), "nombreMovimiento": str(g(col("MOVIMIENTO")) or ""),
            "tipoContrato": str(g(ultima("TIPO DE CONTRATO")) or ""),
            "contrato": {"FISICO": "1", "DIGITAL": "2"}.get(contrato, "0"),
            "topografico": "1" if topo in ("SI", "SÍ") else "2" if topo == "NO" else "0",
            "responsableContraloria": str(g(col("RESPONSABLE CONTRALORÍA")) or ""),
            "responsableJuridico": str(g(col("RESPONSABLE TITULACIÓN")) or ""),
            "comentario": "", "fuente": "servidor",
        })
    return salida


def validar():
    """El convertidor contra las descargas de dl del mismo día (formato API), en los campos que usa la lógica."""
    campos = ["idLote", "nombreLote", "idCliente", "nombreProceso", "noPaso", "fechaAvance", "diasHabiles",
              "tipoMovimiento", "tipoContrato", "responsableContraloria", "responsableJuridico"]
    snaps = snapshots()
    for dia in (dt.date(2026, 11, 27), dt.date(2026, 11, 30)):
        dl = {}
        for linea in open(DL / "en_proceso" / dia.isoformat() / "filas.jsonl", encoding="utf-8"):
            r = json.loads(linea)
            dl.setdefault(str(r["idProceso"]), r)
        conv = {r["idProceso"]: r for r in convertir(snaps[dia])}
        comunes = [k for k in conv if k in dl]
        print(f"{dia}: {len(conv)} procesos convertidos, {len(dl)} en dl, {len(comunes)} en ambos")
        for c in campos:
            if c == "fechaAvance":
                igual = sum(1 for k in comunes if str(conv[k][c] or "")[:10] == str(dl[k].get(c) or "")[:10])
            else:
                igual = sum(1 for k in comunes if norm(conv[k][c]) == norm(dl[k].get(c)))
            print(f"   {c:24} {igual:4}/{len(comunes)}  ({100 * igual / max(len(comunes), 1):.1f} %)")
        print("   (las diferencias de estatus/días son lotes que se movieron entre la hora del snapshot y la de dl)")


# ── Drive ──────────────────────────────────────────────────────────────────────────────────────────

def login():
    from google_auth_oauthlib.flow import InstalledAppFlow
    flujo = InstalledAppFlow.from_client_secrets_file(str(CLIENTE), ALCANCE)
    cred = flujo.run_local_server(port=0, open_browser=True,
                                  authorization_prompt_message="Abriendo el navegador para dar permiso de Drive…",
                                  success_message="Listo: ya puedes cerrar esta pestaña.")
    TOKEN.write_text(cred.to_json(), encoding="utf-8")
    print("Token de Drive guardado (alcance drive.file).")


def sesion() -> AuthorizedSession:
    if not TOKEN.is_file():
        sys.exit("No hay permiso de Drive: corre primero  reproducir.py --login")
    cred = Credentials.from_authorized_user_file(str(TOKEN), ALCANCE)
    if cred.expired and cred.refresh_token:
        cred.refresh(Request())
        TOKEN.write_text(cred.to_json(), encoding="utf-8")
    return AuthorizedSession(cred)


def estado() -> dict:
    return json.loads(ESTADO.read_text(encoding="utf-8")) if ESTADO.is_file() else {}


def carpeta(s, nombre, padre=None) -> str:
    meta = {"name": nombre, "mimeType": "application/vnd.google-apps.folder"}
    if padre:
        meta["parents"] = [padre]
    r = s.post(API, json=meta, params={"fields": "id"})
    r.raise_for_status()
    return r.json()["id"]


def subir_json(s, nombre, padre, datos, id_existente=None) -> str:
    """Crea o reemplaza un JSON (multipart). Devuelve su ID."""
    cuerpo = json.dumps(datos, ensure_ascii=False).encode("utf-8")
    limite = "frontera-reproducir"
    meta = {"name": nombre, "mimeType": "text/plain"} if id_existente else {"name": nombre, "parents": [padre], "mimeType": "text/plain"}
    datos_mp = (f"--{limite}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n{json.dumps(meta)}\r\n"
                f"--{limite}\r\nContent-Type: text/plain\r\n\r\n").encode("utf-8") + cuerpo + f"\r\n--{limite}--".encode()
    hdr = {"Content-Type": f"multipart/related; boundary={limite}"}
    if id_existente:
        r = s.patch(f"{SUBIR}/{id_existente}", params={"uploadType": "multipart", "fields": "id"}, data=datos_mp, headers=hdr)
    else:
        r = s.post(SUBIR, params={"uploadType": "multipart", "fields": "id"}, data=datos_mp, headers=hdr)
    r.raise_for_status()
    return r.json()["id"]


def preparar():
    e = estado()
    if e.get("raiz"):
        print(f"Ya existe: https://drive.google.com/drive/folders/{e['raiz']}")
        return
    s = sesion()
    raiz = carpeta(s, RAIZ)
    datos = carpeta(s, "datos", raiz)
    casas = carpeta(s, "casas", datos)
    en_proceso = carpeta(s, "en_proceso", casas)
    r = s.post(f"{API}/{raiz}/permissions", params={"sendNotificationEmail": "false"},
               json={"type": "user", "role": "reader", "emailAddress": CUENTA_PAGINA})
    compartida = r.ok
    ESTADO.write_text(json.dumps({"raiz": raiz, "casas": casas, "en_proceso": en_proceso, "archivos": {}}, indent=1),
                      encoding="utf-8")
    print(f"Carpeta creada: https://drive.google.com/drive/folders/{raiz}")
    print(f"Compartida con {CUENTA_PAGINA}: {'sí' if compartida else 'NO (' + str(r.status_code) + '; ¿es la misma cuenta?)'}")
    print("Ahora, en el editor del proyecto de Pruebas, corre instalarPruebas() (o «Reiniciar pruebas» en la página).")


def historial():
    e = estado()
    if not e.get("raiz"):
        sys.exit("Primero: reproducir.py --preparar")
    por = defaultdict(list)
    for linea in open(DL / "historial" / "desde-2026-08" / "filas.jsonl", encoding="utf-8"):
        r = json.loads(linea)
        por[str(r["idProceso"])].append(r)
    s = sesion()
    e["archivos"]["historial-dl.json"] = subir_json(s, "historial-dl.json", e["casas"], por, e["archivos"].get("historial-dl.json"))
    ESTADO.write_text(json.dumps(e, indent=1), encoding="utf-8")
    print(f"Historial de dl subido: {len(por)} procesos.")


def semanas(lunes_lista, probar):
    snaps = snapshots()
    dias = sorted(d for d in snaps for l in lunes_lista if l <= d <= l + dt.timedelta(days=4))
    if not dias:
        sys.exit("No hay snapshots del servidor para esas semanas.")
    e = estado()
    if not probar and not e.get("raiz"):
        sys.exit("Primero: reproducir.py --preparar")
    s = None if probar else sesion()
    indice = e.get("indice", {})
    for d in dias:
        filas = convertir(snaps[d])
        procesos = len({f["idProceso"] for f in filas})
        print(f"  {d}: {len(filas)} filas, {procesos} procesos  ← {Path(snaps[d]).name}")
        if probar:
            continue
        nombre = f"{d.isoformat()}.json"
        ahora = dt.datetime.now().isoformat(timespec="seconds")
        e["archivos"][nombre] = subir_json(s, nombre, e["en_proceso"],
                                           {"dia": d.isoformat(), "descargado": ahora, "fuente": "servidor", "filas": filas},
                                           e["archivos"].get(nombre))
        indice[d.isoformat()] = {"descargado": ahora, "filas": len(filas), "procesos": procesos, "origen": "servidor"}
    if probar:
        print("Nada se subió (--probar).")
        return
    e["indice"] = indice
    e["archivos"]["indice.json"] = subir_json(s, "indice.json", e["en_proceso"], indice, e["archivos"].get("indice.json"))
    ESTADO.write_text(json.dumps(e, indent=1), encoding="utf-8")
    print(f"Listo: {len(dias)} día(s) en «reproducir». En Pruebas: Atrasos de casas → la semana → «Generar semana».")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--login", action="store_true")
    ap.add_argument("--validar", action="store_true")
    ap.add_argument("--preparar", action="store_true")
    ap.add_argument("--historial", action="store_true")
    ap.add_argument("--semana", type=dt.date.fromisoformat, action="append", help="cualquier día de la semana")
    ap.add_argument("--todas", action="store_true")
    ap.add_argument("--probar", action="store_true", help="convierte y muestra; no sube nada")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    if a.login:
        login()
    if a.validar:
        validar()
    if a.preparar:
        preparar()
    if a.historial:
        historial()
    if a.semana or a.todas:
        lunes = sorted({d - dt.timedelta(days=d.weekday()) for d in (a.semana or [])} |
                       ({d - dt.timedelta(days=d.weekday()) for d in snapshots()} if a.todas else set()))
        semanas(lunes, a.probar)


if __name__ == "__main__":
    main()
