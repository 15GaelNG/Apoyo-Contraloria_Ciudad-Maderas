# Lee el reporte mensual que entregó el especialista (hojas CONTRATADOS <MES> y COMISIONES <MES>) y devuelve sus cifras en formato largo.
import re, unicodedata, openpyxl, pandas as pd

def norm(s):
    if s is None or str(s).strip() == '': return '(EN BLANCO)'
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().upper().strip()
    return ' '.join(s.split())

def _bloques(rows):
    """Encuentra tablas dinámicas: renglón con 'Etiquetas de fila' (o SEDE) y sus columnas, hasta 'Total general'/'TOTAL'."""
    out = []
    for i, r in enumerate(rows):
        for j, x in enumerate(r):
            if isinstance(x, str) and x.strip().upper() in ('ETIQUETAS DE FILA', 'SEDE'):
                hdr = {}
                for k in range(j + 1, len(r)):
                    h = r[k]
                    if h is None or (isinstance(h, str) and h.strip().upper() in ('ETIQUETAS DE FILA', 'SEDE')): break
                    hdr[k] = str(h).strip()
                datos = []
                for r2 in rows[i + 1:]:
                    et = r2[j] if j < len(r2) else None
                    if et is None and all(r2[k] is None for k in hdr if k < len(r2)): break
                    if isinstance(et, str) and et.strip().upper() in ('TOTAL GENERAL', 'TOTAL'): break
                    for k, h in hdr.items():
                        v = r2[k] if k < len(r2) else None
                        if isinstance(v, (int, float)) and v: datos.append((norm(et), h, float(v)))
                out.append({'fila': i, 'col': j, 'hdr': list(hdr.values()), 'datos': datos})
    return out

def _rotulo(rows, fila, col):
    """Busca arriba de la tabla el rótulo que escribió el especialista (HABITACIONAL / TERRENO / COMERCIAL);
    así no importa si puso primero la comercial o la habitacional."""
    for i in range(fila - 1, max(fila - 7, -1), -1):
        for k in range(col, min(col + 4, len(rows[i]))):
            x = norm(rows[i][k])
            if x in ('COMERCIAL', 'COMERCIALES'): return 'COMERCIAL'
            if x in ('HABITACIONAL', 'TERRENO', 'TERRENOS', 'HABITACIONALES'): return 'HABITACIONAL'
    return None

def leer(ruta):
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    res = []
    for ws in wb.worksheets:
        t = ws.title.upper()
        if not (t.startswith('CONTRATADOS') or t.startswith('COMISIONES')): continue
        if ws.max_row and ws.max_row > 400: continue
        rows = [list(r) for r in ws.iter_rows(max_row=300, max_col=40, values_only=True)]
        bl = _bloques(rows)
        # el primer bloque (más a la izquierda / arriba) es HABITACIONAL o TERRENO; el siguiente, COMERCIAL
        bl.sort(key=lambda b: (b['fila'], b['col']))
        for n, b in enumerate(bl):
            uso = _rotulo(rows, b['fila'], b['col']) or ('HABITACIONAL' if n == 0 else 'COMERCIAL')
            for sede, h, v in b['datos']:
                h2 = re.sub(r'^(SUMA|CUENTA) DE ', '', h.upper()).strip()
                res.append({'HOJA': 'CONTRATADOS' if t.startswith('CONTRATADOS') else 'COMISIONES', 'USO': uso,
                            'SEDE': sede, 'CONCEPTO': h2, 'VALOR': v})
    return pd.DataFrame(res)

if __name__ == '__main__':
    import sys
    d = leer(sys.argv[1])
    print(d.groupby(['HOJA', 'USO', 'CONCEPTO']).VALOR.sum().round(2).to_string())
