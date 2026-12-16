# Genera una plantilla ligera del simulador (mismo formato y fórmulas; inventario reducido)
import zipfile, re, sys, base64, io
src, out_js, out_xlsx = sys.argv[1], sys.argv[2], sys.argv[3]
z = zipfile.ZipFile(src)
files = {}
for n in z.namelist():
    if n in ('xl/worksheets/sheet8.xml', 'xl/externalLinks/externalLink1.xml', 'xl/calcChain.xml'): continue
    files[n] = z.read(n)

# INVENTARIO: encabezados (filas 1-2) + fila 3 de muestra (se reemplaza al generar)
with z.open('xl/worksheets/sheet8.xml') as f: head = f.read(80000).decode('utf8')
i0 = head.index('<sheetData>') + len('<sheetData>')
i4 = head.index('<row r="4"')
pre, filas = head[:i0], head[i0:i4]
# Fila 3: solo se conservan las fórmulas (AT:AW). Los datos de muestra son de un cliente real
# (nombres de cliente, copropietario y asesores) y simulador.js los reemplaza de todos modos.
a3 = filas.index('<row r="3"'); b3 = filas.index('</row>', a3)
r3 = filas[a3:b3]
celdas = re.findall(r'<c\b[^>]*/>|<c\b[^>]*>.*?</c>', r3, re.S)
filas = filas[:a3] + re.match(r'<row[^>]*>', r3).group(0) + ''.join(c for c in celdas if '<f' in c) + filas[b3:]
data = z.read('xl/worksheets/sheet8.xml'); tail = data[data.rfind(b'</sheetData>'):].decode('utf8')
pre = pre.replace('<dimension ref="A1:AW108414"/>', '<dimension ref="A1:AW3"/>')
tail = tail.replace('A2:AV108414', 'A2:AW3')
files['xl/worksheets/sheet8.xml'] = (pre + filas + tail).encode('utf8')

# Vínculo externo (lo usa la hoja FUSION): se quita la copia en caché de 250 MB
x = z.read('xl/externalLinks/externalLink1.xml').decode('utf8')
x = re.sub(r'<sheetData sheetId="(\d+)">.*?</sheetData>', r'<sheetData sheetId="\1"/>', x, flags=re.S)
files['xl/externalLinks/externalLink1.xml'] = x.encode('utf8')

# calcChain fuera (Excel lo rehace) y recalcular al abrir
files['xl/_rels/workbook.xml.rels'] = re.sub(rb'<Relationship Id="[^"]+" Type="[^"]+/calcChain" Target="calcChain.xml"/>', b'', files['xl/_rels/workbook.xml.rels'])
files['[Content_Types].xml'] = re.sub(rb'<Override PartName="/xl/calcChain.xml"[^>]*/>', b'', files['[Content_Types].xml'])
wb = files['xl/workbook.xml'].decode('utf8')
wb = wb.replace('<calcPr calcId="191029"/>', '<calcPr calcId="191029" fullCalcOnLoad="1"/>')
wb = wb.replace('INVENTARIO!$A$2:$AV$108414', 'INVENTARIO!$A$2:$AW$3').replace('activeTab="2"', 'activeTab="1"')
assert 'fullCalcOnLoad' in wb
files['xl/workbook.xml'] = wb.encode('utf8')
for n in list(files):
    if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
        s = files[n].decode('utf8').replace(' tabSelected="1"', '')
        if n == 'xl/worksheets/sheet2.xml': s = s.replace('<sheetView ', '<sheetView tabSelected="1" ', 1)
        files[n] = s.encode('utf8')

# Cadenas compartidas: solo las que se siguen usando
sst = files['xl/sharedStrings.xml'].decode('utf8')
sis = re.findall(r'<si>.*?</si>|<si/>', sst, re.S)
usados = {}
pat = re.compile(r'(<c\b[^>]*\bt="s"[^>]*>)<v>(\d+)</v>')
for n in sorted(files):
    if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
        for m in pat.finditer(files[n].decode('utf8')): usados.setdefault(int(m.group(2)), len(usados))
for n in list(files):
    if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
        files[n] = pat.sub(lambda m: f'{m.group(1)}<v>{usados[int(m.group(2))]}</v>', files[n].decode('utf8')).encode('utf8')
nuevos = [None] * len(usados)
for old, new in usados.items(): nuevos[new] = sis[old]
i = sst.index('<sst'); j = sst.index('>', i)
cab = re.sub(r'count="\d+"', f'count="{len(nuevos)}"', sst[i:j+1]); cab = re.sub(r'uniqueCount="\d+"', f'uniqueCount="{len(nuevos)}"', cab)
files['xl/sharedStrings.xml'] = (sst[:i] + cab + ''.join(nuevos) + '</sst>').encode('utf8')

buf = io.BytesIO()
with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as o:
    for n in [i.filename for i in z.infolist()]:
        if n in files: o.writestr(n, files[n])
open(out_xlsx, 'wb').write(buf.getvalue())
b64 = base64.b64encode(buf.getvalue()).decode()
open(out_js, 'w', encoding='utf8').write(
  '// Plantilla del simulador de corridas (hoja INVERSION). Generada a partir de\n'
  '// "' + src.split('/')[-1] + '": mismo formato y fórmulas; INVENTARIO reducido a un renglón.\n'
  'window.PLANTILLA_SIMULADOR = "' + b64 + '";\n')
print('strings', len(sis), '->', len(nuevos), '| xlsx', len(buf.getvalue()), 'bytes')
