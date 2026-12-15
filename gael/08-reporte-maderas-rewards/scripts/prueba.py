# Prueba de punta a punta del Sistema Reporte Maderas Rewards con un reporte real ya enviado.
# Uso: python prueba.py <sistema.xlsm> <reporte_real.xlsx> <carpeta_trabajo> <MES> <AÑO>
# Arma, a partir del reporte real, las "descargas" de entrada (CRM por corte, portal, Cxp y XML),
# corre los 5 pasos en modo prueba y compara el resultado con el reporte real.
import os, sys, shutil, datetime
import openpyxl
import win32com.client as w

sistema, real, trabajo, mes, anio = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4], int(sys.argv[5])
entrada = os.path.join(trabajo, 'entrada'); xmls = os.path.join(trabajo, 'xml'); salida = os.path.join(trabajo, 'salida')
for d in (entrada, xmls, salida):
    shutil.rmtree(d, ignore_errors=True); os.makedirs(d)

wb = openpyxl.load_workbook(real, data_only=True)
conc = wb['CONCENTRADO']
enc = [str(c.value or '').strip() for c in conc[2]][:33]
filas = [r for r in conc.iter_rows(min_row=3, values_only=True) if r[2] or r[5]]
cortes = sorted({r[0] for r in filas})
print('Filas reales:', len(filas), 'cortes:', cortes)

# CRM por corte (+ 2 filas que NO deben entrar)
for i, corte in enumerate(cortes):
    o = openpyxl.Workbook(); s = o.active; s.title = 'Historial'
    s.append(enc + ['ESTATUS CRM'])
    for r in filas:
        if r[0] == corte:
            s.append(list(r[:33]) + ['NUEVA, SIN SOLICITAR'])
    base = list(filas[0][:33])
    otro = base[:]; otro[2] = 99999991; otro[25] = 'OTRO ASESOR'; s.append(otro + ['NUEVA, SIN SOLICITAR'])
    pag = base[:]; pag[2] = 99999992; s.append(pag + ['PAGADO'])
    o.save(os.path.join(entrada, 'crm_corte%d.xlsx' % (i + 1)))

def copia_hoja(nombre, archivo):
    o = openpyxl.Workbook(); s = o.active; s.title = nombre
    for r in wb[nombre].iter_rows(values_only=True):
        s.append(list(r))
    o.save(os.path.join(entrada, archivo))
copia_hoja('MADERAS REWARDS', 'portal.xlsx')
copia_hoja('Cxp', 'cxp.xlsx')

# XML a partir de la hoja FACTURAS (si existe) o de los totales por empresa y corte
RAZON = {'IPQ': 'INMOBILIARIA PLAZA QUERETARO', 'PHC': 'PROMOCIONES HABITACIONALES DEL CENTRO DE MEXICO',
         'FRO': 'FRACCIONADORA LA ROMITA', 'VME': 'VALLE DE LOS MEZQUITES'}
facturas = []
if 'FACTURAS' in wb.sheetnames:
    for r in wb['FACTURAS'].iter_rows(min_row=2, values_only=True):
        if r[3] and r[4]:
            facturas.append((r[0], r[2], r[3], float(r[4])))
else:
    tot = {}
    for r in filas:
        k = (r[12], r[0]); tot[k] = tot.get(k, 0) + float(r[19] or 0)
    for n, ((emp, corte), t) in enumerate(sorted(tot.items(), key=lambda x: str(x[0]))):
        facturas.append((corte, RAZON.get(emp, emp), '00000000-0000-0000-0000-%012d' % (n + 1), round(t, 2)))
for n, (fecha, receptor, uuid, total) in enumerate(facturas):
    f = fecha if isinstance(fecha, datetime.datetime) else datetime.datetime(anio, 1, 1)
    x = ('<?xml version="1.0" encoding="utf-8"?>\n'
         '<cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/4" Version="4.0" Fecha="%s" SubTotal="%.2f" Total="%.2f" Moneda="MXN">'
         '<cfdi:Emisor Rfc="XAXX010101000" Nombre="PROVEEDOR DE PRUEBA" RegimenFiscal="626"/>'
         '<cfdi:Receptor Rfc="" Nombre="%s" UsoCFDI="G03"/>'
         '<cfdi:Complemento><tfd:TimbreFiscalDigital xmlns:tfd="http://www.sat.gob.mx/TimbreFiscalDigital" Version="1.1" UUID="%s"/></cfdi:Complemento>'
         '</cfdi:Comprobante>') % (f.strftime('%Y-%m-%dT10:00:00'), total, total, receptor, uuid)
    open(os.path.join(xmls, '%s.xml' % uuid), 'w', encoding='utf-8').write(x)
open(os.path.join(xmls, 'no_es_factura.xml'), 'w', encoding='utf-8').write('<?xml version="1.0"?><otra/>')
print('XML generados:', len(facturas))

# Montos de Internomex por corte = suma de Cxp por corte (texto como viene en el correo)
cxp = wb['Cxp']; montos = {}
for r in cxp.iter_rows(min_row=4, values_only=True):
    if r[12] is not None and r[18]:
        fc = str(r[18]).split('||')[-1].strip(); montos[fc] = montos.get(fc, 0) + float(r[12])

# ---- Corre el sistema ----
xl = w.DispatchEx('Excel.Application'); xl.Visible = False; xl.DisplayAlerts = False
copia = os.path.join(trabajo, 'Sistema_prueba.xlsm'); shutil.copy(sistema, copia)
s = xl.Workbooks.Open(copia)
ini = s.Worksheets('INICIO')
ini.Range('MesReporte').Value = mes; ini.Range('AnioReporte').Value = anio
for i, corte in enumerate(cortes):
    ini.Cells(9 + i, 2).Value = corte
    ini.Cells(9 + i, 3).Value = '$ %s' % format(montos.get(corte.strftime('%d-%m-%Y'), 0), ',.2f')
for i, corte in enumerate(cortes):
    ini.Range('CorteActual').Value = corte
    xl.Run('ModoPrueba', True, os.path.join(entrada, 'crm_corte%d.xlsx' % (i + 1))); xl.Run('CargarCRM')
    print('CRM corte', i + 1, '->', ini.Range('EstadoPaso1').Value, xl.Run('LeeBitacora'))
xl.Run('ModoPrueba', True, os.path.join(entrada, 'portal.xlsx')); xl.Run('CargarPortal')
print('PORTAL ->', ini.Range('EstadoPaso2').Value, xl.Run('LeeBitacora'))
xl.Run('ModoPrueba', True, os.path.join(entrada, 'cxp.xlsx')); xl.Run('CargarCxp')
print('CXP ->', ini.Range('EstadoPaso3').Value, xl.Run('LeeBitacora'))
xl.Run('ModoPrueba', True, xmls); xl.Run('LeerFacturas')
print('FACTURAS ->', ini.Range('EstadoPaso4').Value); print(xl.Run('LeeBitacora'))
xl.Run('ModoPrueba', True, salida); xl.Run('GenerarReporte')
print('REPORTE ->', ini.Range('EstadoPaso5').Value, xl.Run('LeeBitacora'))

c = s.Worksheets('CONCENTRADO'); u = c.Cells(c.Rows.Count, 3).End(-4162).Row
print('Filas en CONCENTRADO:', u - 2, '(reales %d)' % len(filas), 'TOTAL A PAGAR:', c.Range('T1').Value)
sin_ref = sum(1 for r in range(3, u + 1) if not c.Cells(r, 37).Value)
sin_uuid = sum(1 for r in range(3, u + 1) if not c.Cells(r, 35).Value)
print('Sin referido:', sin_ref, ' Sin UUID:', sin_uuid)
f = s.Worksheets('FACTURAS')
for r in range(2, f.Cells(f.Rows.Count, 7).End(-4162).Row + 1):
    print('  FACT', f.Cells(r, 6).Value, f.Cells(r, 9).Value, f.Cells(r, 10).Value, f.Cells(r, 13).Value)
s.Close(False)

archivos = os.listdir(salida); print('Salida:', archivos)
if archivos:
    rep = xl.Workbooks.Open(os.path.join(salida, archivos[0]))
    print('Hojas:', [sh.Name for sh in rep.Worksheets])
    t = rep.Worksheets('TOTALES')
    for r in range(1, 60):
        fila = [t.Cells(r, k).Text for k in range(12, 16)]
        if any(fila):
            print('  TOT', r, fila)
    rep.Close(False)
xl.Quit()
