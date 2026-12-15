"""HAR LIMPIO de Comisiones › Dispersión para el replay de la ventanita (27-nov).

El replay del Downloader (crm/ventana.py) corre la página REAL del CRM sin red y necesita su HTML y su JS,
que salen de un HAR. Los HAR grabados a mano traen cookies y respuestas con datos de clientes; este script
deja SOLO la página y sus recursos estáticos (sin encabezados, cookies ni respuestas de datos).

    python tools/har_limpio.py <grabado.har> ../recursos/dispersion_pagina.har

Validado: con 30 lotes, original y limpio dan las mismas cifras (saldos y comisionistas). Si TI cambia esa
pantalla, se graba un HAR nuevo (recargando Comisiones › Dispersión), se limpia con esto y se rehace el .zip.
"""
import sys, json, re
from pathlib import Path
origen, destino = Path(sys.argv[1]), Path(sys.argv[2])
ESTATICOS = (".js", ".css", ".png", ".gif", ".jpg", ".jpeg", ".svg", ".woff", ".woff2", ".ttf", ".eot", ".ico", ".webp", ".map")
PERMITIDOS = ("Comisiones/dispersion", "dist/js/jquery.i18n/langs.json", "static/spanishLoader_v2.json",
              "Ajuste/permisosModulosDinamica", "Comisiones/lotes")
har = json.loads(origen.read_text(encoding="utf-8"))
vistos, out = set(), []
for e in har["log"]["entries"]:
    url = e["request"]["url"]
    base = url.split("?")[0].replace(".com//", ".com/")
    rel = base.split("gphsis.com/")[-1] if "gphsis.com" in base else base
    if e["response"]["status"] != 200 or e["response"]["content"].get("text") is None:
        continue
    if not (base.lower().endswith(ESTATICOS) or rel in PERMITIDOS) or base in vistos:
        continue
    vistos.add(base)
    c = e["response"]["content"]
    out.append({"startedDateTime": e.get("startedDateTime", ""), "time": 0,
                "request": {"method": "GET", "url": url, "httpVersion": "HTTP/1.1", "headers": [], "queryString": [],
                            "cookies": [], "headersSize": -1, "bodySize": 0},
                "response": {"status": 200, "statusText": "OK", "httpVersion": "HTTP/1.1", "headers": [], "cookies": [],
                             "content": {k: c[k] for k in ("size", "mimeType", "text", "encoding") if k in c},
                             "redirectURL": "", "headersSize": -1, "bodySize": -1},
                "cache": {}, "timings": {"send": 0, "wait": 0, "receive": 0}})
limpio = {"log": {"version": "1.2", "creator": {"name": "bitacora-har-limpio", "version": "1"}, "entries": out}}
destino.write_text(json.dumps(limpio, ensure_ascii=False), encoding="utf-8")
pag = next(x for x in out if x["request"]["url"].split("?")[0].endswith("Comisiones/dispersion"))["response"]["content"]["text"]
print("entradas:", len(out), "tamaño MB:", round(destino.stat().st_size / 1e6, 2))
print("señales en la página (conteos, sin mostrar contenido):",
      {k: len(re.findall(p, pag, re.I)) for k, p in {"csrf": r"csrf", "token": r"token", "correo": r"[\w.-]+@[\w-]+\.\w+",
       "password": r"passw", "session": r"sess(ion|id)", "cookie": r"cookie"}.items()})
