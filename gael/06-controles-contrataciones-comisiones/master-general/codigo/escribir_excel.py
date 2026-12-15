# Escribe el MASTER GENERAL DE CONTROLES en Excel con el formato de reportes de Control Interno
# (modelo «Reporte Tickets Help Desk»): hojas INFO (reporte) primero y hojas BD (bases) al final.
# Aquí se escriben las tablas, las bases y los textos; el encabezado con logos, los párrafos, las tarjetas,
# los segmentadores, las tablas dinámicas y las gráficas los agrega después tablas_dinamicas.ps1 (Excel).
import os, re, datetime as dt
import pandas as pd, numpy as np
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter as L
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.writer.theme import theme_xml
import rutas

# ---------------------------------------------------------------- paleta corporativa
NAVY, GOLD, BLUE, TXT, GRAY = '222B35', 'B4A169', '44546A', '262626', '7F7F7F'
TOTC, TABC, LINEA = '06263A', 'C4BD97', 'D9D9D9'
GREEN, RED, LIGHT, CARD = '2E7D32', 'C62828', 'EEF1F4', 'F7F8FA'
ETAPAS = {'A': ('A · DATOS GENERALES DE LA VENTA', NAVY), 'B': ('B · ESTATUS Y FECHAS DE CONTRATACIÓN', BLUE),
          'C': ('C · COMISIONES (RESUMEN POR VENTA)', '8C7A3E'), 'D': ('D · CANCELACIONES Y TRAZABILIDAD', GRAY)}
MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre']
F_MON = '"$"#,##0.00;[Red]-"$"#,##0.00'
F_FECHA = 'dd/mm/yyyy'
F_ENT = '#,##0'
TITULO = 'MASTER GENERAL DE CONTROLES'

def fill(c): return PatternFill('solid', fgColor=c)
def fnt(size=9, bold=False, color=TXT, name='Century Gothic', italic=False): return Font(name=name, size=size, bold=bold, color=color, italic=italic)
CENTRO = Alignment(horizontal='center', vertical='center', wrap_text=True)
IZQ = Alignment(horizontal='left', vertical='center', wrap_text=True)
DELG = Side(style='thin', color=LINEA)

def tema():
    t = theme_xml
    for a, b in (('4F81BD', NAVY), ('C0504D', GOLD), ('9BBB59', BLUE), ('8064A2', GRAY), ('4BACC6', GREEN), ('F79646', RED), ('1F497D', NAVY), ('EEECE1', LIGHT)):
        t = t.replace(f'<a:srgbClr val="{a}"/>', f'<a:srgbClr val="{b}"/>', 1)
    t = t.replace('<a:latin typeface="Cambria"/>', '<a:latin typeface="Century Gothic"/>', 1)
    return t.encode('utf-8')

def limpio(v):
    if v is None: return None
    if isinstance(v, float) and np.isnan(v): return None
    if isinstance(v, np.generic): v = v.item()
    if isinstance(v, pd.Timestamp): return None if pd.isna(v) else v.to_pydatetime()
    if v is pd.NaT: return None
    if isinstance(v, str):
        v = ILLEGAL_CHARACTERS_RE.sub('', v).strip()
        return v if v and v.lower() not in ('nan', 'nat', 'none') else None
    return v

def valores(s):
    if pd.api.types.is_datetime64_any_dtype(s):
        return [None if pd.isna(x) else x.to_pydatetime() for x in s]
    return [limpio(x) for x in s.astype(object).where(s.notna(), None)]

def celda(ws, v, font=None, fill_=None, al=None, fmt=None, border=None):
    c = WriteOnlyCell(ws, value=v)
    if font: c.font = font
    if fill_: c.fill = fill_
    if al: c.alignment = al
    if fmt: c.number_format = fmt
    if border: c.border = border
    return c

def pie(ws, corte, horizontal=True):
    ws.page_setup.orientation = 'landscape' if horizontal else 'portrait'
    ws.page_setup.paperSize = '1'   # carta
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4; ws.page_margins.top = 0.6; ws.page_margins.bottom = 0.6
    ws.oddFooter.left.text = 'Master General de Controles · Contraloría (Comisiones)'; ws.oddFooter.left.size = 8
    ws.oddFooter.center.text = 'Página &P de &N'; ws.oddFooter.center.size = 8
    ws.oddFooter.right.text = f'Fecha de corte: {corte:%d/%m/%Y}'; ws.oddFooter.right.size = 8

def banda(ws, titulo, subtitulo, ancho_cols):
    """Renglones 1-3: franja azul marino con el título de la hoja (el renglón 3 es una línea dorada)."""
    ultima = L(ancho_cols)
    r1 = [celda(ws, None, fill_=fill(NAVY))] + [celda(ws, titulo if i == 0 else None, fnt(16, True, 'FFFFFF', 'Century Gothic'), fill(NAVY), IZQ) for i in range(ancho_cols - 1)]
    r2 = [celda(ws, None, fill_=fill(NAVY))] + [celda(ws, subtitulo if i == 0 else None, fnt(10, False, GOLD), fill(NAVY), IZQ) for i in range(ancho_cols - 1)]
    r3 = [celda(ws, None, fill_=fill(GOLD)) for _ in range(ancho_cols)]
    ws.row_dimensions[1].height = 30; ws.row_dimensions[2].height = 20; ws.row_dimensions[3].height = 4
    ws.append(r1); ws.append(r2); ws.append(r3)
    ws.merged_cells.add(f'B1:{ultima}1'); ws.merged_cells.add(f'B2:{ultima}2')

# ---------------------------------------------------------------- tablas con formato
DINERO = {'PRECIO FINAL', 'PRECIO POR m²', 'MENSUALIDAD MSI', 'MENSUALIDAD 1%', 'COMISIÓN TOTAL (CRM)', 'PAGADO (CRM)', 'PENDIENTE (CRM)',
          'PAGADO SEGÚN BASE DE PAGOS', 'PAGADO CASAS PREMIUM (BASE)', 'PAGADO CRM COMPARADO', 'PAGADO BASE COMPARADO', 'DIFERENCIA BASE VS CRM', 'MONTO',
          'COMISIÓN TOTAL CRM', 'PAGADO CRM', 'PENDIENTE CRM', 'PAGADO SEGÚN BASE', 'PAGADO A LOTES SIN VENTA EN EL CRM'}
SIN_MILES = {'REFERENCIA', 'ID LOTE', 'AÑO', 'AÑO DE CONTRATACIÓN'}
ENTEROS = {'NÚM. DE PAGOS', 'VENTAS EN EL LOTE', 'PLAZO (MESES)', 'MSI', 'MSI ENGANCHE DIFERIDO', 'VENTAS', 'ACTIVAS', 'CANCELADAS', 'PAGOS EN LA BASE',
           'CONTRATADAS EN EL MES DE CORTE', 'POR FIRMA DEL CLIENTE', 'PROVISIONALES (FINALIZACIÓN)', 'VERDE', 'AMARILLO', 'ROJO', 'GRIS'}

def formato(h, s):
    if h in DINERO: return F_MON
    if pd.api.types.is_datetime64_any_dtype(s): return F_FECHA
    if h in SIN_MILES: return '0'
    if h in ENTEROS: return F_ENT
    if h in ('% COMISIÓN', 'ENGANCHE'): return '0.00%'
    if h.startswith('% '): return '0.0%'
    if h.startswith('SUPERFICIE'): return '#,##0.00'
    return None

def anchos(df, minimo=9, maximo=42):
    out = []
    for h in df.columns:
        s = df[h]
        if h in ('SEMÁFORO', 'DESARROLLO', 'ESTATUS'): w = 12.5
        elif pd.api.types.is_datetime64_any_dtype(s): w = 12
        elif h in DINERO:     # ancho según el importe más grande (también el total), para que nunca salga ####
            mx = pd.to_numeric(s, errors='coerce').abs()
            mx = float(mx.sum() if len(mx) < 200 else mx.max()) if mx.notna().any() else 0
            w = max(14, min(26, len(f'${mx:,.2f}') * 1.2 + 2))
        else:
            m = s.dropna().astype(str).head(3000).str.len()
            w = (m.quantile(0.9) if len(m) else 6) + 2
        w = max(w, min(len(h) * 0.62 + 2, 22))
        out.append(round(min(max(w, minimo), maximo), 1))
    return out

def tabla(ws, df, nombre, fila_ini, color_hdr=NAVY, hdr_colores=None, estilo='TableStyleMedium5', wrap=None):
    # Medium5 usa el gris corporativo (franjas gris claro). Excel la cambia después por el estilo «CM Tabla» (tablas_dinamicas.ps1).
    """Escribe df como tabla de Excel (encabezado con formato, renglones en franjas, filtros). Devuelve la última fila."""
    cols = list(df.columns)
    fmts = [formato(h, df[h]) for h in cols]
    hdr = [celda(ws, h, fnt(9, True, 'FFFFFF'), fill((hdr_colores or {}).get(h, color_hdr)), CENTRO,
                 border=Border(left=Side(style='thin', color='FFFFFF'), right=Side(style='thin', color='FFFFFF'))) for h in cols]
    ws.row_dimensions[fila_ini].height = 36
    ws.append(hdr)
    datos = [valores(df[h]) for h in cols]
    envolver = set(wrap or [])
    n = len(df)
    for i in range(n):
        fila = []
        for j in range(len(cols)):
            v = datos[j][i]
            if fmts[j] or cols[j] in envolver:
                c = WriteOnlyCell(ws, value=v)
                if fmts[j]: c.number_format = fmts[j]
                if cols[j] in envolver: c.alignment = IZQ
                fila.append(c)
            else: fila.append(v)
        ws.append(fila)
    ultima = fila_ini + max(n, 1)
    if n == 0: ws.append([None] * len(cols))
    ref = f'A{fila_ini}:{L(len(cols))}{ultima}' if ws.title not in ('PORTADA',) else None
    t = Table(displayName=nombre, ref=f'{L(1)}{fila_ini}:{L(len(cols))}{ultima}')
    t.tableStyleInfo = TableStyleInfo(name=estilo, showRowStripes=True, showColumnStripes=False)
    t._initialise_columns()
    for col, h in zip(t.tableColumns, cols): col.name = str(h)
    ws.add_table(t)
    return ultima

def semaforo_cf(ws, col, f1, f2):
    rng = f'{col}{f1}:{col}{f2}'
    for txt, bg, fg in (('VERDE', 'C8E6C9', '1B5E20'), ('AMARILLO', 'FFF3C4', '7A5B00'), ('ROJO', 'FFCDD2', 'B71C1C'), ('GRIS', 'E4E6E9', '555B61')):
        ws.conditional_formatting.add(rng, CellIsRule(operator='equal', formula=[f'"{txt}"'], fill=fill(bg), font=Font(bold=True, color=fg)))

# ---------------------------------------------------------------- textos
HOJAS = [
    ('INFO GENERAL', 'Resumen ejecutivo: tarjetas con ventas, activas, canceladas, contratadas del mes (por firma del cliente) y comisiones; gráficas y detalle por desarrollo. Se filtra con los segmentadores de Desarrollo, Sede y Estatus y con la escala de tiempo.'),
    ('INFO DESARROLLOS', 'Una línea por desarrollo con sus totales: ventas, activas, canceladas, contratadas del mes, comisión total, pagado, pendiente y semáforo.'),
    ('INFO CONTRATADOS', 'Ventas contratadas por mes y por desarrollo, contadas por la firma del cliente (si falta, por la finalización y se marca como provisional).'),
    ('INFO COMISIONES', 'Pagos de comisiones por mes, por tipo de validación y por puesto (base de pagos).'),
    ('INFO SEMÁFORO', 'Comparación de lo pagado según la base de pagos contra lo pagado en el CRM: cuántas ventas cuadran (VERDE), tienen diferencia menor (AMARILLO), mayor (ROJO) o no se comparan (GRIS).'),
    ('CALIDAD DE DATOS', 'Qué tan completa viene la información por desarrollo y qué hay que revisar (fechas mal capturadas, pagos sin venta, firmas faltantes, etc.).'),
    ('ACERCA DEL REPORTE', 'Esta hoja: datos del reporte, fuentes de información, qué contiene cada hoja y cómo leer el semáforo.'),
    ('BD VENTAS', 'Base del control general: una fila por venta (ID ÚNICO = ID LOTE-ID CLIENTE), activas y canceladas, con las 4 etapas: A datos generales, B estatus y fechas, C comisiones, D cancelaciones y trazabilidad.'),
    ('BD PAGOS', 'Base de detalle de comisiones: una fila por pago (fecha, validación, puesto, comisionista, monto y archivo de origen), ligada a la venta (cliente), no al lote.'),
    ('BITÁCORA', 'Lista de archivos de validación que se leyeron, con su estatus.'),
    ('GLOSARIO', 'Qué significa cada columna de BD VENTAS y BD PAGOS y de dónde sale el dato.'),
]
SEMAFORO_TXT = [('VERDE', 'Cuadra: lo pagado según la base de pagos es igual a lo pagado en el CRM (o igual sin la parte de Empresa, 1%).', 'C8E6C9', '1B5E20'),
                ('AMARILLO', 'Diferencia menor: hasta 2% de lo pagado en el CRM.', 'FFF3C4', '7A5B00'),
                ('ROJO', 'Diferencia mayor: la base tiene más o menos pago que el CRM. Revisar.', 'FFCDD2', 'B71C1C'),
                ('GRIS', 'No se compara: venta cancelada en un lote con varias ventas, sin dato en el CRM o venta anterior al periodo con pagos disponibles.', 'E4E6E9', '555B61')]

GLOSARIO = {
    'DESARROLLO': ('Clave del desarrollo (proyecto).', 'CRM'),
    'ID ÚNICO': ('Identifica la venta: ID LOTE-ID CLIENTE. Un lote vendido dos veces tiene dos ID ÚNICO; ya no se usan "-C1/-C2".', 'CRM (descargas de comisiones / Lotes contratados) o validaciones'),
    'ESTATUS': ('ACTIVA o CANCELADA.', 'CRM'),
    'ID LOTE': ('Número del lote en el CRM.', 'CRM'), 'ID CLIENTE': ('Número del cliente en el CRM.', 'CRM'),
    'CONDOMINIO': ('Condominio o etapa del lote.', 'CRM'), 'LOTE': ('Nombre actual del lote.', 'CRM'),
    'USO': ('Habitacional o Comercial (según la clave del lote).', 'Calculado'),
    'REFERENCIA': ('Referencia bancaria del lote.', 'CRM / control'), 'CLIENTE': ('Nombre del cliente.', 'CRM'),
    'SEDE': ('Sede de la venta.', 'Control > CRM Lotes contratados > sede del asesor en validaciones (ver FUENTE DE LA SEDE)'),
    'SUPERFICIE (m²)': ('Metros cuadrados del lote.', 'Control del especialista (el CRM de comisiones no la trae)'),
    'PRECIO FINAL': ('Precio total de la venta.', 'CRM'), 'PRECIO POR m²': ('Precio final entre superficie.', 'Calculado'),
    'TIPO DE CONTRATO': ('Físico o Digital.', 'CRM (Lotes contratados / Comisiones activas) > control'),
    'TIPO DE VENTA': ('Tipo de venta.', 'CRM'), 'PLAN DE VENTA': ('Plan de comisión de la venta.', 'CRM'),
    '% COMISIÓN': ('Porcentaje total de comisión de la venta.', 'CRM'),
    'FECHA DE APARTADO': ('Fecha en que se apartó el lote.', 'CRM > control (primer apartado)'),
    'ENGANCHE': ('Porcentaje de enganche.', 'CRM Lotes contratados > control'),
    'PLAZO (MESES)': ('Plazo total del financiamiento.', 'CRM Lotes contratados > control'),
    'MSI': ('Meses sin intereses.', 'CRM Lotes contratados'), 'MSI ENGANCHE DIFERIDO': ('Meses del enganche diferido.', 'CRM Lotes contratados'),
    'PRIMERA MENSUALIDAD': ('Fecha de la primera mensualidad.', 'CRM Lotes contratados > control'),
    'MENSUALIDAD MSI': ('Importe de la mensualidad sin intereses.', 'Control del especialista'),
    'MENSUALIDAD 1%': ('Importe de la mensualidad al 1%.', 'Control del especialista'),
    'ASESOR': ('Asesor(es) de la venta.', 'Validaciones (nombre que más se repite) > CRM > control'),
    'COORDINADOR': ('Coordinador(es).', 'Validaciones > control'), 'GERENTE': ('Gerente(s).', 'Validaciones > CRM > control'),
    'SUBDIRECTOR': ('Subdirector.', 'Validaciones > control'), 'DIRECTOR': ('Director.', 'Validaciones'),
    'REUBICACIÓN': ('Indica si la venta viene de una reubicación.', 'CRM'),
    'ESTATUS DE CONTRATACIÓN': ('CONTRATADA (finalizada), FIRMADA POR EL CLIENTE (en proceso), SIN FECHA EN SISTEMA o CANCELADA.', 'Calculado'),
    'FIRMA DEL CLIENTE': ('Fecha en que el cliente firmó el contrato. Es la fecha con la que se cuenta el "contratado del mes".', 'Control del especialista (columna "Fecha de contrato"); el CRM no la da en descarga masiva'),
    'ENVÍO A REPRESENTANTE LEGAL': ('Fecha en que el contrato se envió a firma del representante legal (Estatus 9).', 'Descarga opcional Estatus 9 del CRM'),
    'FINALIZACIÓN': ('Fecha en que el contrato quedó finalizado (Estatus 15).', 'CRM Lotes contratados > control'),
    'FECHA PARA CONTAR LA VENTA': ('Firma del cliente; si falta, la finalización (provisional).', 'Calculado'),
    'AÑO DE CONTRATACIÓN': ('Año de la fecha para contar la venta.', 'Calculado'), 'MES DE CONTRATACIÓN': ('Mes de la fecha para contar la venta.', 'Calculado'),
    'CONTRATADA EN EL MES DE CORTE': ('SÍ cuando la fecha para contar la venta cae en el mes de corte.', 'Calculado'),
    'CRITERIO DEL CONTEO': ('Qué fecha se usó para contar la venta.', 'Calculado'),
    'FUENTE FIRMA DEL CLIENTE': ('De dónde salió la firma del cliente.', 'Calculado'), 'FUENTE FINALIZACIÓN': ('De dónde salió la finalización.', 'Calculado'),
    'COMISIÓN TOTAL (CRM)': ('Comisión total de la venta.', 'CRM (descargas de comisiones)'),
    'PAGADO (CRM)': ('Comisión pagada según el CRM.', 'CRM'), 'PENDIENTE (CRM)': ('Comisión por pagar según el CRM (0 en canceladas).', 'CRM'),
    'PAGADO SEGÚN BASE DE PAGOS': ('Suma de la hoja BD PAGOS para esta venta (sin Casas Premium).', 'Validaciones + histórico del control'),
    'PAGADO CASAS PREMIUM (BASE)': ('Pagos de validaciones de Casas Premium (no se comparan con el CRM de terrenos).', 'Validaciones Casas Premium'),
    'NÚM. DE PAGOS': ('Cuántos pagos tiene la venta en la hoja BD PAGOS.', 'Calculado'), 'ÚLTIMO PAGO': ('Fecha del pago más reciente.', 'Calculado'),
    'PAGADO CRM COMPARADO': ('Lo pagado en el CRM que se compara (si el lote tiene varias ventas, el total del lote en la venta activa).', 'Calculado'),
    'PAGADO BASE COMPARADO': ('Lo pagado según la base que se compara (mismo criterio).', 'Calculado'),
    'DIFERENCIA BASE VS CRM': ('Pagado base comparado menos pagado CRM comparado.', 'Calculado'),
    'SEMÁFORO': ('VERDE, AMARILLO, ROJO o GRIS (ver INFO SEMÁFORO).', 'Calculado'), 'DETALLE DEL SEMÁFORO': ('Explicación del color.', 'Calculado'),
    'VENTAS EN EL LOTE': ('Cuántas ventas (activas y canceladas) ha tenido el lote.', 'Calculado'),
    'LOTE CON VARIAS VENTAS': ('SÍ cuando el lote tuvo más de una venta.', 'Calculado'),
    'MÓDULO DEL CRM': ('Descarga de donde viene la venta: Activas, Liquidadas o Canceladas.', 'CRM'),
    'LOTE COMO VIENE EN EL CRM': ('Nombre del lote tal como viene en la descarga (puede traer terminaciones).', 'CRM'),
    'FUENTE DEL ID ÚNICO': ('De dónde se tomó el ID ÚNICO.', 'Calculado'), 'FUENTE DE LA SEDE': ('De dónde se tomó la sede.', 'Calculado'),
}
GLOSARIO_PAGOS = {
    'ID ÚNICO DE LA VENTA': 'Venta (cliente) a la que pertenece el pago.', 'ESTATUS DE LA VENTA': 'ACTIVA, CANCELADA o SIN VENTA EN EL CRM.',
    'FECHA DE PAGO': 'Fecha de corte de la validación en que se pagó.', 'AÑO': 'Año del pago.', 'MES': 'Mes del pago.', 'PERIODO': 'Año-mes del pago (para ordenar).',
    'TIPO DE VALIDACIÓN': 'Tipo de validación (ordinaria, Upgrade, Casas Premium, resguardos, etc.).', 'VALIDACIÓN (COMO VIENE)': 'Nombre del archivo o columna de donde salió.',
    'PUESTO': 'Puesto del comisionista (homologado).', 'COMISIONISTA': 'Nombre del comisionista (en validaciones).', 'MONTO': 'Importe pagado.',
    'ORIGEN': 'VALIDACIÓN (carpeta 26 del servidor) o HISTÓRICO DEL CONTROL (antes de las validaciones disponibles).',
    'ARCHIVO DE ORIGEN': 'Carpeta y archivo del que se tomó el pago.', 'CÓMO SE LIGÓ A LA VENTA': 'Regla con que se ligó el pago a la venta.',
    'FUENTE DE LA FECHA': 'De dónde salió la fecha del pago.', 'COLUMNA DEL MONTO': 'Columna del archivo de validación usada como monto.'}

# ---------------------------------------------------------------- hoja por hoja
# Todas las hojas de reporte dejan libres los renglones 1 a 11: ahí Excel pone el encabezado con los logos (1-4),
# el título (6) y el párrafo de explicación (8-10). Las tablas empiezan en el renglón 12.
FILA_TABLA = 12

def reservar(ws, n=FILA_TABLA - 1):
    for _ in range(n): ws.append([None])

def fecha_larga(d): return f'{d.day:02d} de {MESES[d.month - 1]} de {d.year}'

def hoja_info(wb, nombre, corte):
    """Hoja de reporte vacía: Excel le pone encabezado, párrafo, segmentadores, tarjetas, tablas dinámicas y gráficas."""
    ws = wb.create_sheet(nombre); ws.sheet_view.showGridLines = False; ws.sheet_properties.tabColor = TABC
    ws.sheet_view.zoomScale = 90
    ws.column_dimensions['A'].width = 2
    ws.append([None])
    pie(ws, corte)
    return ws

def hoja_desarrollos(wb, D, corte):
    ws = wb.create_sheet('INFO DESARROLLOS'); ws.sheet_properties.tabColor = TABC; ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 90
    ws.column_dimensions['A'].width = 2
    an = anchos(D)
    for i, w in enumerate(an, 2): ws.column_dimensions[L(i)].width = max(w, 16 if i == 2 else 13)
    reservar(ws)
    cols = list(D.columns); fmts = [formato(h, D[h]) for h in cols]
    hdr = [None] + [celda(ws, h, fnt(9, True, 'FFFFFF'), fill(NAVY), CENTRO, border=Border(left=Side(style='thin', color='FFFFFF'), right=Side(style='thin', color='FFFFFF'))) for h in cols]
    ws.row_dimensions[FILA_TABLA].height = 36
    ws.append(hdr)
    for r in D.itertuples(index=False):
        fila = [None]
        for v, f, h in zip(r, fmts, cols):
            fila.append(celda(ws, limpio(v), fnt(9), None, IZQ if h == 'CONTROL DEL ESPECIALISTA' else None, f, Border(bottom=DELG)))
        ws.append(fila)
    ult = FILA_TABLA + len(D)
    tot = [None, celda(ws, 'TOTAL GENERAL', fnt(9, True, 'FFFFFF'), fill(TOTC), IZQ)]
    for j, h in enumerate(cols[1:], 3):
        f = formato(h, D[h]); col = L(j)
        sumable = h in DINERO or h in ENTEROS
        v = f'=SUBTOTAL(109,{col}{FILA_TABLA + 1}:{col}{ult})' if sumable else None
        if h == '% PAGADO':
            a = L(cols.index('PAGADO CRM') + 2); b = L(cols.index('COMISIÓN TOTAL CRM') + 2)
            v = f'=IFERROR(SUBTOTAL(109,{a}{FILA_TABLA + 1}:{a}{ult})/SUBTOTAL(109,{b}{FILA_TABLA + 1}:{b}{ult}),0)'
        tot.append(celda(ws, v, fnt(9, True, 'FFFFFF'), fill(TOTC), None, f))
    ws.append(tot)
    ws.auto_filter.ref = f'B{FILA_TABLA}:{L(len(cols) + 1)}{ult}'
    pie(ws, corte)

def hoja_base(wb, nombre, df, tnombre, corte, etapas=None):
    """Hojas BD: tabla con encabezado oscuro, filtros y paneles inmovilizados (como las bases del modelo)."""
    ws = wb.create_sheet(nombre); ws.sheet_properties.tabColor = NAVY
    for i, w in enumerate(anchos(df), 1): ws.column_dimensions[L(i)].width = w
    for h, w in (('DETALLE DEL SEMÁFORO', 34), ('CRITERIO DEL CONTEO', 34), ('ARCHIVO DE ORIGEN', 40)):
        if h in df: ws.column_dimensions[L(list(df.columns).index(h) + 1)].width = w
    fila0 = 1
    if etapas:
        banda1 = []; tramos = []
        for j, e in enumerate(etapas, 1):
            if not tramos or tramos[-1][0] != e: tramos.append([e, j, j])
            else: tramos[-1][2] = j
        for e, a, b in tramos:
            txt, col = ETAPAS[e]
            for j in range(a, b + 1): banda1.append(celda(ws, txt if j == a else None, fnt(10, True, 'FFFFFF'), fill(col), IZQ))
        ws.row_dimensions[1].height = 22
        ws.append(banda1)
        for e, a, b in tramos:
            if b > a: ws.merged_cells.add(f'{L(a)}1:{L(b)}1')
        fila0 = 2
    colores = {h: ETAPAS[e][1] for e, h in zip(etapas, df.columns)} if etapas else None
    ult = tabla(ws, df, tnombre, fila0, hdr_colores=colores)
    ws.freeze_panes = f'C{fila0 + 1}'
    ws.print_title_rows = f'1:{fila0}'
    if 'SEMÁFORO' in df:
        c = L(list(df.columns).index('SEMÁFORO') + 1); semaforo_cf(ws, c, fila0 + 1, ult)
    if 'ESTATUS' in df:
        c = L(list(df.columns).index('ESTATUS') + 1)
        ws.conditional_formatting.add(f'{c}{fila0 + 1}:{c}{ult}', CellIsRule(operator='equal', formula=['"CANCELADA"'], font=Font(bold=True, color=RED)))
    if 'CONTRATADA EN EL MES DE CORTE' in df:
        c = L(list(df.columns).index('CONTRATADA EN EL MES DE CORTE') + 1)
        ws.conditional_formatting.add(f'{c}{fila0 + 1}:{c}{ult}', CellIsRule(operator='equal', formula=['"SÍ"'], fill=fill('DDEBF7'), font=Font(bold=True, color=NAVY)))
    pie(ws, corte)

def hoja_tabla(wb, nombre, df, tnombre, corte, color=TABC, wrap=None, anchos_fijos=None):
    """Hoja con encabezado de reporte (logos, título y párrafo los pone Excel) y una tabla desde el renglón 12."""
    ws = wb.create_sheet(nombre); ws.sheet_properties.tabColor = color; ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 90
    # la tabla empieza en la columna B (la A es margen), igual que en las hojas INFO
    df2 = df.copy(); df2.insert(0, ' ', None)
    an = anchos(df2)
    for i, w in enumerate(an, 1): ws.column_dimensions[L(i)].width = w
    ws.column_dimensions['A'].width = 2
    for k, w in (anchos_fijos or {}).items(): ws.column_dimensions[L(list(df.columns).index(k) + 2)].width = w
    reservar(ws)
    cols = list(df.columns); fmts = [formato(h, df[h]) for h in cols]; envolver = set(wrap or [])
    ws.row_dimensions[FILA_TABLA].height = 30
    ws.append([None] + [celda(ws, h, fnt(9, True, 'FFFFFF'), fill(NAVY), CENTRO) for h in cols])
    datos = [valores(df[h]) for h in cols]
    for i in range(len(df)):
        ws.append([None] + [celda(ws, datos[j][i], fnt(9), None, IZQ if cols[j] in envolver else Alignment(vertical='center'), fmts[j], Border(bottom=DELG)) for j in range(len(cols))])
    ws.auto_filter.ref = f'B{FILA_TABLA}:{L(len(cols) + 1)}{FILA_TABLA + max(len(df), 1)}'
    pie(ws, corte)
    return ws

def hoja_acerca(wb, meta, RES, corte, n_ven, n_pag):
    ws = wb.create_sheet('ACERCA DEL REPORTE'); ws.sheet_view.showGridLines = False; ws.sheet_properties.tabColor = TABC; ws.sheet_view.zoomScale = 90
    for c, w in zip('ABCDEFGH', (2, 30, 22, 22, 22, 22, 22, 22)): ws.column_dimensions[c].width = w
    reservar(ws)
    filas = []; merges = []
    def fila(vals, alto=None, unir=()):
        filas.append((vals, alto))
        n = FILA_TABLA - 1 + len(filas)
        for a, b in unir: merges.append(f'{a}{n}:{b}{n}')
    sub = lambda t: celda(ws, t, Font(name='Century Gothic', size=9, bold=True, underline='single', color=NAVY))
    hdr = lambda t: celda(ws, t, fnt(9, True, 'FFFFFF'), fill(NAVY), CENTRO)
    caja = lambda t=None, f=None, b=False, al=IZQ: celda(ws, t, f or fnt(9, b), None, al, border=Border(bottom=DELG, top=DELG, left=DELG, right=DELG))
    des = meta['desarrollos']
    fila([None, sub('DATOS DEL REPORTE')], 18)
    datos = [('Solicitado por', 'Lic. Mariela Sánchez · Dirección de Contraloría'),
             ('Elaborado por', 'Control Interno · Análisis de Datos'),
             ('Área', 'Contraloría · Comisiones'),
             ('Fecha de corte', f'{fecha_larga(corte)} (fecha de la descarga de comisiones del CRM más reciente)'),
             ('Mes de corte para "contratadas del mes"', meta['mes_corte_txt'] + ' (se cuenta por la FIRMA DEL CLIENTE)'),
             ('Desarrollos incluidos', f'{len(des)}: ' + ', '.join(des)),
             ('Contenido', f'{n_ven:,} ventas (una fila por venta) y {n_pag:,} pagos de comisiones'),
             ('Generado', f'{dt.datetime.now():%d/%m/%Y %H:%M} con el programa "Master General de Controles"')]
    for k, v in datos:
        fila([None, celda(ws, k, fnt(9, True, 'FFFFFF'), fill(NAVY), IZQ), caja(v)] + [caja() for _ in range(5)], 30 if len(v) > 110 else 18, [('C', 'H')])
    fila([None]); fila([None, sub('FUENTES DE INFORMACIÓN')], 18)
    fila([None, hdr('Fuente'), hdr('Qué aporta'), hdr(None), hdr(None), hdr('Fecha / rango'), hdr(None), hdr(None)], 18, [('C', 'E'), ('F', 'H')])
    info = meta['info_crm']
    def fuente(tipo, nombre, aporta):
        i = info.get(tipo, {})
        if not i: return (nombre, aporta, 'No se cargó')
        txt = f'Descargado {i.get("descargado", "")} · {i.get("filas", 0):,} renglones'
        if tipo == 'LOTES_CONTRATADOS': txt = f'Contratados del {i.get("fecha_contratado_min", "")} al {i.get("fecha_contratado_max", "")} · {i.get("filas", 0):,} renglones'
        return (nombre, aporta, txt)
    fuentes = [fuente('COMISIONES_ACTIVAS', 'CRM · Comisiones activas', 'Ventas vigentes con comisión: precio, % comisión, comisión total, pagado, pendiente, tipo de contrato.'),
               fuente('COMISIONES_LIQUIDADAS', 'CRM · Comisiones liquidadas', 'Ventas con comisión ya pagada completa; ID ÚNICO del cliente.'),
               fuente('COMISIONES_CANCELADAS', 'CRM · Comisiones canceladas', 'Ventas canceladas: fecha de apartado, ID ÚNICO, referencia, lo pagado.'),
               fuente('LOTES_CONTRATADOS', 'CRM · Lotes contratados', 'Fecha de contratado (finalización), tipo de contrato, enganche, plazo, MSI, asesor, gerente y sede.'),
               fuente('ESTATUS_9', 'CRM · Estatus 9 (opcional)', 'Fecha de envío a firma del representante legal.'),
               ('Validaciones de comisiones (servidor de Contraloría)', 'Cada pago de comisión desde el primer mes disponible (terrenos, Upgrade y Casas Premium).',
                f'{meta["validaciones"][0]:%d/%m/%Y} al {meta["validaciones"][1]:%d/%m/%Y}' if pd.notna(meta['validaciones'][0]) else 'Sin validaciones'),
               ('Controles de los especialistas', 'Firma del cliente (Fecha de contrato), superficie, mensualidades e histórico de pagos anterior a las validaciones.',
                '; '.join(f'{r.DESARROLLO}: {r.CONTROL}' for r in RES.itertuples()))]
    for a, b, c in fuentes:
        alto = max(30, 12 * (1 + len(c) // 60))
        fila([None, caja(a, b=True), caja(b), caja(), caja(), caja(c, fnt(9, color=GRAY)), caja(), caja()], min(alto, 120), [('C', 'E'), ('F', 'H')])
    fila([None]); fila([None, sub('QUÉ CONTIENE CADA HOJA')], 18)
    fila([None, hdr('Hoja'), hdr('Qué contiene'), hdr(None), hdr(None), hdr(None), hdr(None), hdr(None)], 18, [('C', 'H')])
    for h, d in HOJAS:
        fila([None, caja(h, b=True), caja(d)] + [caja() for _ in range(5)], 30, [('C', 'H')])
    fila([None]); fila([None, sub('CÓMO LEER EL SEMÁFORO')], 18)
    for k, d, bg, fg in SEMAFORO_TXT:
        fila([None, celda(ws, k, fnt(9, True, fg), fill(bg), CENTRO, border=Border(bottom=DELG)), caja(d)] + [caja() for _ in range(5)], 24, [('C', 'H')])
    fila([None])
    fila([None, celda(ws, 'Este archivo lo genera el programa con información del CRM, las validaciones y los controles. No se captura a mano: para actualizarlo, se vuelve a generar. '
                          'El servidor y el CRM solo se leen; el programa no escribe ni borra nada ahí.', fnt(8, False, GRAY, italic=True), None, IZQ)], 26, [('B', 'H')])
    for i, (vals, alto) in enumerate(filas, FILA_TABLA):
        if alto: ws.row_dimensions[i].height = alto
    for vals, _ in filas: ws.append(vals)
    for m in merges: ws.merged_cells.add(m)
    pie(ws, corte, horizontal=False)

# ---------------------------------------------------------------- textos de las hojas de reporte (los pone Excel con negritas)
def textos(meta, corte, VEN, PAG, D):
    des = meta['desarrollos']; n = len(des)
    lista = ', '.join(des) if n <= 8 else f'{n} desarrollos (ver INFO DESARROLLOS)'
    f = fecha_larga(corte); mes = meta['mes_corte_txt'].lower()
    vmin, vmax = meta['validaciones']
    rango = f'del **{vmin:%d/%m/%Y}** al **{vmax:%d/%m/%Y}**' if pd.notna(vmin) else ''
    return {
        'FECHA_CORTE': f, 'MES_CORTE': meta['mes_corte_txt'],
        'GENERAL_T': 'Master General de Controles · Resumen ejecutivo',
        'GENERAL_P': f'De acuerdo con la información descargada del **CRM** el día **{f}**, los **archivos de validación de comisiones** y los **controles de los especialistas**, '
                     f'la siguiente información muestra las **ventas** (activas y canceladas), las **contratadas en {mes}** por firma del cliente y el estado de las **comisiones** '
                     f'(total, pagado y pendiente) de **{n} desarrollo(s)**: {lista}.',
        'GENERAL_N': '**Nota:** las tarjetas, gráficas y tablas responden a los **segmentadores** y a la **escala de tiempo**. Para quitar un filtro use el embudo con la X del segmentador.',
        'DESARROLLOS_T': 'Totales por desarrollo',
        'DESARROLLOS_P': f'La siguiente tabla muestra, con fecha de corte al **{f}**, una línea por desarrollo con sus **ventas**, las **contratadas en {mes}**, la **comisión total, pagada y pendiente** según el CRM, '
                         f'lo pagado según la **base de pagos** y cuántas ventas quedan en cada color del **semáforo**.',
        'DESARROLLOS_N': '**Nota:** «Pagado a lotes sin venta en el CRM» son pagos de ventas anteriores al CRM (2018 a 2020) que están en los controles pero ya no tienen venta en el sistema; no entran al semáforo.',
        'CONTRATADOS_T': 'Ventas contratadas por mes',
        'CONTRATADOS_P': f'La siguiente información muestra las **ventas contratadas** de cada mes y de cada desarrollo. Una venta se cuenta en el mes de la **firma del cliente** capturada en el control del especialista; '
                         f'si todavía no tiene firma, se cuenta de forma **provisional** por la fecha de **finalización** del CRM. Solo se cuentan ventas **activas**. Fecha de corte: **{f}**.',
        'CONTRATADOS_N': '**Nota:** si el mes más reciente sale bajo, revise en **CALIDAD DE DATOS** la «Firma del cliente más reciente capturada en el control»: indica hasta qué fecha está al día cada control.',
        'COMISIONES_T': 'Pagos de comisiones',
        'COMISIONES_P': f'La siguiente información muestra los **pagos de comisiones** registrados en la base de pagos ({len(PAG):,} pagos): por **mes de pago**, por **tipo de validación** y por **puesto** del comisionista. '
                        f'Los pagos vienen de los **archivos de validación** {rango} y, antes de esas fechas, del **histórico de los controles**.',
        'COMISIONES_N': '**Nota:** «Sin desglose (total del lote)» son pagos del histórico del control capturados como total por corte, sin separar por puesto.',
        'SEMAFORO_T': 'Semáforo de comisiones',
        'SEMAFORO_P': 'La siguiente información compara, venta por venta, lo **pagado según la base de pagos** (validaciones e histórico de los controles) contra lo **pagado según el CRM**. '
                      'Cada venta queda en un color: **VERDE** cuadra, **AMARILLO** diferencia menor (hasta 2%), **ROJO** diferencia mayor y **GRIS** no se compara.',
        'SEMAFORO_N': '**Nota:** para ver cada venta en ROJO, filtre la hoja **BD VENTAS** por la columna SEMÁFORO; la columna «DETALLE DEL SEMÁFORO» explica la diferencia.',
        'CALIDAD_T': 'Calidad de datos',
        'CALIDAD_P': 'La siguiente tabla muestra **qué tan completa viene la información** de cada desarrollo y **qué conviene revisar** antes de compartir cifras: '
                     '**fechas mal capturadas** (con el lote, el archivo y el renglón), **firmas faltantes**, **pagos sin venta** y la **firma más reciente** capturada en cada control.',
        'CALIDAD_N': '**Nota:** las correcciones se hacen en el control del especialista o en el CRM; al volver a generar el reporte, esta hoja se actualiza.',
        'ACERCA_T': 'Acerca del reporte',
        'ACERCA_P': f'El **Master General de Controles** junta en un solo archivo las ventas y los pagos de comisión de **{n} desarrollo(s)**, tomando la información del **CRM**, de los **archivos de validación** '
                    f'y de los **controles de los especialistas**. Fecha de corte: **{f}**.',
        'ACERCA_N': '',
        'BITACORA_T': 'Bitácora de archivos de validación',
        'BITACORA_P': 'La siguiente tabla muestra los **archivos de validación** que se leyeron del servidor de Contraloría y su **estatus** (leído, excluido u omitido y por qué).',
        'BITACORA_N': '',
        'GLOSARIO_T': 'Glosario de columnas',
        'GLOSARIO_P': 'La siguiente tabla explica **qué significa cada columna** de las hojas **BD VENTAS** y **BD PAGOS** y **de dónde sale el dato**.',
        'GLOSARIO_N': '',
    }

# ---------------------------------------------------------------- principal
def escribir(VEN, PAG, RES, CAL, B, meta, salida):
    os.makedirs(salida, exist_ok=True)
    corte = pd.Timestamp(meta['fecha_corte'])
    mc = meta['mes_corte']
    meta['mes_corte_txt'] = f'{MESES[mc.month - 1].capitalize()} {mc.year}'
    cm = VEN['CONTRATADA EN EL MES DE CORTE'] == 'SÍ'
    # tabla por desarrollo
    g = VEN.groupby('DESARROLLO')
    sem = pd.crosstab(VEN['DESARROLLO'], VEN['SEMÁFORO'])
    D = pd.DataFrame({'DESARROLLO': RES['DESARROLLO']}).set_index('DESARROLLO', drop=False)
    R = RES.set_index('DESARROLLO')
    D['CONTROL DEL ESPECIALISTA'] = R['CONTROL']; D['PAGOS DESDE VALIDACIONES'] = R['PAGOS DESDE VALIDACIONES']
    D['VENTAS'] = g.size(); D['ACTIVAS'] = g['ESTATUS'].apply(lambda s: (s == 'ACTIVA').sum()); D['CANCELADAS'] = D['VENTAS'] - D['ACTIVAS']
    D['CONTRATADAS EN EL MES DE CORTE'] = VEN[cm].groupby('DESARROLLO').size().reindex(D.index).fillna(0).astype(int)
    D['POR FIRMA DEL CLIENTE'] = VEN[cm & (VEN['CRITERIO DEL CONTEO'] == 'Firma del cliente')].groupby('DESARROLLO').size().reindex(D.index).fillna(0).astype(int)
    D['PROVISIONALES (FINALIZACIÓN)'] = D['CONTRATADAS EN EL MES DE CORTE'] - D['POR FIRMA DEL CLIENTE']
    D['COMISIÓN TOTAL CRM'] = g['COMISIÓN TOTAL (CRM)'].sum(); D['PAGADO CRM'] = g['PAGADO (CRM)'].sum(); D['PENDIENTE CRM'] = g['PENDIENTE (CRM)'].sum()
    D['% PAGADO'] = (D['PAGADO CRM'] / D['COMISIÓN TOTAL CRM'].replace(0, np.nan)).fillna(0)
    D['PAGOS EN LA BASE'] = R['PAGOS EN LA BASE']; D['PAGADO SEGÚN BASE'] = R['PAGADO SEGÚN BASE']
    sv = PAG[PAG['ESTATUS DE LA VENTA'] == 'SIN VENTA EN EL CRM'].groupby('DESARROLLO')['MONTO'].sum()
    D['PAGADO A LOTES SIN VENTA EN EL CRM'] = sv.reindex(D.index).fillna(0).round(2)
    for k in ('VERDE', 'AMARILLO', 'ROJO', 'GRIS'): D[k] = sem[k].reindex(D.index).fillna(0).astype(int) if k in sem else 0
    D = D.reset_index(drop=True)
    for c in D.columns:
        if c in ENTEROS: D[c] = pd.to_numeric(D[c], errors='coerce').fillna(0).astype(int)
    # glosario
    GL = pd.DataFrame([('BD VENTAS', ETAPAS[e][0], h, *GLOSARIO.get(h, ('', ''))) for e, h in zip(meta['etapas'], VEN.columns)] +
                      [('BD PAGOS', 'BASE DE DETALLE', h, GLOSARIO_PAGOS.get(h, GLOSARIO.get(h, ('',))[0]), '') for h in PAG.columns],
                      columns=['HOJA', 'ETAPA', 'COLUMNA', 'QUÉ SIGNIFICA', 'DE DÓNDE SALE'])
    notas = [('TODOS', 'Fuentes', 'La firma del cliente no viene en las descargas masivas del CRM: se toma del control del especialista (columna "Fecha de contrato").', 'Si falta, la venta se cuenta provisionalmente por la finalización'),
             ('TODOS', 'Fuentes', 'Descuento, superficie y desglose de mensualidades no vienen en las descargas de comisiones del CRM.', 'Se toman del control cuando existen'),
             ('TODOS', 'Fuentes', 'El envío a representante legal (Estatus 9) solo aparece si se carga la descarga opcional de Estatus 9.', 'Descarga opcional'),
             ('TODOS', 'Pagos', 'Los pagos se toman de las validaciones desde el primer mes disponible; antes de eso, del histórico del control.', 'No se cuentan dos veces'),
             ('TODOS', 'Pagos', 'Los pagos de lotes sin venta con comisión en el CRM (sobre todo ventas anteriores al CRM, 2018-2020) se conservan en BD PAGOS con estatus "SIN VENTA EN EL CRM"; no entran al semáforo.', 'Ver INFO DESARROLLOS'),
             ('TODOS', 'Semáforo', 'ROJO casi siempre es "base menor que el CRM": pagos que no se pasaron al control (resguardos, Empresa, cortes faltantes) antes de las validaciones disponibles.', 'Revisar con el especialista')]
    CAL2 = pd.concat([pd.DataFrame(notas, columns=CAL.columns), CAL], ignore_index=True)
    BB = B.copy(); BB.columns = [str(c).replace('_', ' ').upper() for c in BB.columns]
    BB = BB.loc[:, ~BB.columns.duplicated()]
    T = textos(meta, corte, VEN, PAG, D)

    wb = Workbook(write_only=True)
    wb.loaded_theme = tema()
    hoja_info(wb, 'INFO GENERAL', corte)
    hoja_desarrollos(wb, D, corte)
    hoja_info(wb, 'INFO CONTRATADOS', corte)
    hoja_info(wb, 'INFO COMISIONES', corte)
    hoja_info(wb, 'INFO SEMÁFORO', corte)
    hoja_tabla(wb, 'CALIDAD DE DATOS', CAL2, 'tCalidad', corte, wrap=['CONCEPTO', 'VALOR'],
               anchos_fijos={'CONCEPTO': 80, 'VALOR': 44, 'TEMA': 12, 'DESARROLLO': 13})
    hoja_acerca(wb, meta, RES, corte, len(VEN), len(PAG))
    hoja_base(wb, 'BD VENTAS', VEN, 'tVentas', corte, meta['etapas'])
    hoja_base(wb, 'BD PAGOS', PAG, 'tPagos', corte)
    hoja_tabla(wb, 'BITÁCORA', BB, 'tBitacora', corte, color=GRAY)
    hoja_tabla(wb, 'GLOSARIO', GL, 'tGlosario', corte, color=GRAY, wrap=['QUÉ SIGNIFICA', 'DE DÓNDE SALE'],
               anchos_fijos={'QUÉ SIGNIFICA': 70, 'DE DÓNDE SALE': 45, 'ETAPA': 34, 'COLUMNA': 30, 'HOJA': 11})
    ws = wb.create_sheet('TD'); ws.sheet_state = 'hidden'
    ws.append(['Textos y tablas de apoyo de las hojas INFO (no modificar)'])
    ws.append(['CLAVE', 'TEXTO'])
    for k, v in T.items(): ws.append([k, v])

    nombre = f'{TITULO} (corte {corte:%d-%m-%Y}).xlsx'
    out = os.path.join(salida, nombre)
    try:
        wb.save(out)
    except PermissionError:
        out = os.path.join(salida, f'{TITULO} (corte {corte:%d-%m-%Y}) {dt.datetime.now():%H%M}.xlsx'); wb.save(out)
    return out
