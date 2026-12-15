# MASTER GENERAL DE CONTROLES (lo que pidió la Lic. Mariela Sánchez, Dirección de Contraloría):
# UN SOLO CONTROL para todos los desarrollos, con información tomada del sistema y no capturada a mano.
#   A) Datos generales de la venta  B) Estatus y tres fechas  C) Comisiones (detalle por pago + resumen por venta)  D) Cancelaciones (ID ÚNICO)
#   python master_general.py TODOS  <carpeta de salida>
#   python master_general.py CDMAGS,CMCQRO,CPCQRO  <carpeta de salida>
import sys, os, re, json, warnings
warnings.filterwarnings('ignore')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rutas
import pandas as pd, numpy as np
import crm_descargas, leer_control
from utilidades import norm, uso_de_lote, limpia_sede, mes_en_texto, puesto, texto_mes, MESES, MES3

def log(m): print(m, flush=True)

# ------------------------------------------------------------------ pagos de las validaciones (carpeta 26)
def tipo_validacion(t, grupo):
    t = str(t)
    if 'RESGUARDO' in t: return 'RESGUARDOS CASAS' if grupo == 'CASAS' else 'RESGUARDOS TERRENOS'
    return t.replace(' EXTEMPORANEA', '')

def pagos_validaciones(P):
    """Todas las validaciones leídas, con fecha de pago, tipo y puesto estándar. Un archivo copiado en dos carpetas se cuenta una vez."""
    a = P.copy()
    a['PROYECTO'] = a.PROYECTO.astype(str).str.strip().str.upper()
    fc = pd.to_datetime(a.FECHA_CORTE, errors='coerce') if 'FECHA_CORTE' in a else pd.Series(pd.NaT, index=a.index)
    def fin_mes(txt):
        m, y = mes_en_texto(txt)
        return pd.Timestamp(y, m, 1) + pd.offsets.MonthEnd(0) if m and y else pd.NaT
    fm_arch = a.ARCHIVO.map(dict((x, fin_mes(x)) for x in a.ARCHIVO.unique()))
    fm_carp = a.CARPETA.map(dict((x, fin_mes(x)) for x in a.CARPETA.unique()))
    a['FECHA_PAGO'] = a.FECHA_ARCHIVO.fillna(fc).fillna(fm_arch).fillna(fm_carp)
    a['FUENTE_FECHA'] = np.where(a.FECHA_ARCHIVO.notna(), 'fecha del corte en el nombre del archivo',
                         np.where(fc.notna(), 'fecha de corte dentro del archivo', 'mes en el nombre del archivo o carpeta (fin de mes)'))
    a['YM'] = a.FECHA_PAGO.dt.to_period('M')
    # un mismo archivo puede estar copiado en dos carpetas del mismo mes: se cuenta solo en la carpeta que corresponde a su fecha
    g = a[['GRUPO', 'ARCHIVO', 'YM', 'CARPETA', 'FECHA_ARCHIVO']].drop_duplicates(['GRUPO', 'ARCHIVO', 'YM', 'CARPETA'])
    elegida = {}
    for (gr, ar, ym), x in g.groupby(['GRUPO', 'ARCHIVO', 'YM'], dropna=False):
        cs = list(x.CARPETA); f = x.FECHA_ARCHIVO.iloc[0]
        ok = [c for c in cs if pd.notna(f) and MESES[f.month - 1][:3] in norm(c) and str(f.day) in re.findall(r'\d+', norm(c))]
        elegida[(gr, ar, ym)] = ok[0] if ok else sorted(cs)[-1]
    k = list(zip(a.GRUPO, a.ARCHIVO, a.YM))
    a = a[[elegida.get(x) == c for x, c in zip(k, a.CARPETA)]].copy()
    a['TIPO'] = [tipo_validacion(t, g) for t, g in zip(a.TIPO_VALIDACION, a.GRUPO)]
    a['LOTE_L'] = a.LOTE.astype(str).str.strip().str.upper().str.split(r'\s|\(').str[0]
    a['MONTO'] = pd.to_numeric(a.MONTO_PAGADO, errors='coerce').round(2)
    pmap = {p: puesto(p) for p in a.PUESTO.astype(str).unique()}
    a['PUESTO_STD'] = a.PUESTO.astype(str).map(pmap)
    return a[a.MONTO.fillna(0) != 0]

# ------------------------------------------------------------------ un desarrollo
def armar_desarrollo(des, PV_all, notas_globales, hoy=None):
    hoy = pd.Timestamp(hoy) if hoy is not None and pd.notna(hoy) else pd.Timestamp.now()
    cal = []                       # calidad de datos / notas
    # -------- VENTAS del CRM
    V, LC = crm_descargas.ventas(des)
    if V.empty:
        log(f'   ⚠ {des}: no aparece en las descargas de comisiones del CRM; se omite.'); return None
    # -------- CONTROL (opcional)
    ctl_files = rutas.controles(des); D_ctl, P_hist, infos = [], [], []
    for f in ctl_files:
        try:
            d, p, info = leer_control.leer(f, rutas.TRABAJO)
            d = d.assign(ARCHIVO_CONTROL=os.path.basename(f)); D_ctl.append(d); P_hist.append(p); infos.append(info)
            log(f'   Control: {info["archivo"]} · {info["formato"]} · {len(d):,} renglones · {len(p):,} pagos históricos')
            for n in info['notas']: cal.append((des, 'Control', n, ''))
        except Exception as e:
            log(f'   ⚠ No pude leer el control {os.path.basename(f)}: {e}'); cal.append((des, 'Control', f'No se pudo leer {os.path.basename(f)}', str(e)))
    D_ctl = pd.concat(D_ctl, ignore_index=True) if D_ctl else pd.DataFrame()
    P_hist = pd.concat(P_hist, ignore_index=True) if P_hist else pd.DataFrame()
    # -------- PAGOS: validaciones desde el primer mes leído; antes de eso, histórico del control
    pv = PV_all[PV_all.PROYECTO == des].copy()
    meses = sorted(pv.YM.dropna().unique())
    corte = meses[0].to_timestamp() if meses else pd.Timestamp('2100-01-01')
    H = pd.DataFrame()
    if len(P_hist):
        sin_fecha = P_hist.FECHA_PAGO.isna()
        if sin_fecha.any(): cal.append((des, 'Control', f'{int(sin_fecha.sum())} pagos del control sin fecha identificable (no se cuentan)', f'{P_hist[sin_fecha].MONTO.sum():,.2f}'))
        posteriores = P_hist[P_hist.FECHA_PAGO >= corte]
        if len(posteriores): cal.append((des, 'Control', f'Pagos del control desde {corte:%m/%Y} que se toman de las validaciones (no se cuentan dos veces)', f'{len(posteriores):,} pagos · {posteriores.MONTO.sum():,.2f}'))
        H = P_hist[P_hist.FECHA_PAGO < corte].copy()
    PH = pd.DataFrame({'FECHA_PAGO': H.get('FECHA_PAGO'), 'TIPO_VALIDACION': H.get('TIPO_VALIDACION'), 'VALIDACION_ORIGINAL': H.get('VALIDACION_ORIGINAL'),
                       'LOTE': H.get('LOTE'), 'CLIENTE': H.get('CLIENTE'), 'REFERENCIA': H.get('REFERENCIA'), 'SEDE_PAGO': H.get('SEDE'),
                       'PUESTO': H.get('PUESTO'), 'COMISIONISTA': None, 'MONTO': H.get('MONTO'), 'COLUMNA_MONTO': 'Captura del control',
                       'ORIGEN': H.get('ORIGEN'), 'ARCHIVO_ORIGEN': H.get('ARCHIVO_ORIGEN'), 'FUENTE_FECHA': H.get('FUENTE_FECHA'), 'ID_UNICO': None}) if len(H) else pd.DataFrame()
    PVd = pd.DataFrame({'FECHA_PAGO': pv.FECHA_PAGO, 'TIPO_VALIDACION': pv.TIPO, 'VALIDACION_ORIGINAL': pv.ARCHIVO.str.replace(r'\.xls[xmb]?$', '', regex=True),
                        'LOTE': pv.LOTE_L, 'CLIENTE': pv.CLIENTE, 'REFERENCIA': pv.REFERENCIA, 'SEDE_PAGO': pv.SEDE.map(limpia_sede) if len(pv) else None,
                        'PUESTO': pv.PUESTO_STD, 'COMISIONISTA': pv.USUARIO, 'MONTO': pv.MONTO, 'COLUMNA_MONTO': pv.COLUMNA_MONTO,
                        'ORIGEN': 'VALIDACIÓN ' + pv.GRUPO.astype(str).str.title(), 'ARCHIVO_ORIGEN': pv.CARPETA.astype(str) + ' \\ ' + pv.ARCHIVO.astype(str),
                        'FUENTE_FECHA': pv.FUENTE_FECHA, 'ID_UNICO': pv.ID_UNICO})
    M = pd.concat([x for x in (PH, PVd) if len(x)], ignore_index=True) if (len(PH) or len(PVd)) else pd.DataFrame(columns=PVd.columns)
    M = M[pd.to_numeric(M.MONTO, errors='coerce').fillna(0) != 0].copy()
    M['MONTO'] = pd.to_numeric(M.MONTO, errors='coerce').round(2)
    M['LOTE'] = M.LOTE.astype(str).str.strip().str.upper()
    # -------- ID ÚNICO faltante (Activas no trae el cliente): de las validaciones del lote
    canc_ids = set(V.loc[V.ESTATUS == 'CANCELADA', 'ID_UNICO'].dropna())
    idv = M.dropna(subset=['ID_UNICO']); idv = idv[~idv.ID_UNICO.isin(canc_ids)]
    if len(idv):
        idv = idv.assign(IL=idv.ID_UNICO.astype(str).str.split('-').str[0]).sort_values('FECHA_PAGO').drop_duplicates('IL', keep='last').set_index('IL').ID_UNICO
        falta = V.ID_UNICO.isna(); V.loc[falta, 'ID_UNICO'] = V.loc[falta, 'ID_LOTE'].map(idv)
        V.loc[falta & V.ID_UNICO.notna(), 'FUENTE_ID_UNICO'] = 'Validaciones de comisiones'
    falta = V.ID_UNICO.isna(); V.loc[falta, 'ID_UNICO'] = V.loc[falta, 'ID_LOTE'].astype(str) + '-SIN CLIENTE'
    # -------- datos del control para la venta ACTIVA del lote (el renglón vigente; los "-C" son de ventas canceladas)
    if len(D_ctl):
        vig = D_ctl[~D_ctl.CANCELADO_EN_CONTROL].sort_values('FILA_CONTROL').drop_duplicates('LOTE', keep='last').set_index('LOTE')
    else: vig = pd.DataFrame()
    act = V.ESTATUS == 'ACTIVA'
    def de_ctl(c):
        s = pd.Series(np.nan, index=V.index, dtype=object)
        if len(vig) and c in vig: s[act] = V.loc[act, 'LOTE'].map(vig[c])
        return s
    # -------- fecha de apartado (para ligar pagos a la venta): CRM > Lotes contratados > control
    lc = lambda c: V['LC · ' + c] if 'LC · ' + c in V else pd.Series(np.nan, index=V.index)
    V['FECHA_APARTADO'] = pd.to_datetime(V.FECHA_APARTADO_CRM, errors='coerce').combine_first(pd.to_datetime(lc('FECHA DE APARTADO'), errors='coerce')) \
                           .combine_first(pd.to_datetime(de_ctl('PRIMER_APARTADO_CONTROL'), errors='coerce'))
    V = V.sort_values(['LOTE', 'FECHA_APARTADO']).drop_duplicates('ID_UNICO', keep='last').reset_index(drop=True)
    act = V.ESTATUS == 'ACTIVA'
    # para ligar pagos: la venta activa es la más reciente del lote; si no tiene fecha, se pone después de la última cancelada
    ult_c = V[~act].groupby('LOTE').FECHA_APARTADO.max()
    V['APARTADO_ORDEN'] = V.FECHA_APARTADO
    sinf = act & V.FECHA_APARTADO.isna() & V.LOTE.isin(ult_c.dropna().index)
    V.loc[sinf, 'APARTADO_ORDEN'] = V.loc[sinf, 'LOTE'].map(ult_c) + pd.Timedelta(days=1)
    V['_ORD'] = np.where(act, 1, 0)
    V = V.sort_values(['LOTE', 'APARTADO_ORDEN', '_ORD'], na_position='first').reset_index(drop=True)
    act = V.ESTATUS == 'ACTIVA'
    V['SIG_APARTADO'] = V.groupby('LOTE').APARTADO_ORDEN.shift(-1)
    V['VENTAS_DEL_LOTE'] = V.groupby('LOTE').ID_UNICO.transform('count')
    # -------- ligar cada pago a su venta (cliente), no al lote
    grp = {l: g for l, g in V.groupby('LOTE')}
    ids_lote = {l: set(g.ID_UNICO) for l, g in grp.items()}
    asig, como = [], []
    for l, f, idu in zip(M.LOTE, M.FECHA_PAGO, M.ID_UNICO):
        g = grp.get(l)
        if g is None: asig.append(None); como.append('Lote sin venta con comisión en el CRM'); continue
        if isinstance(idu, str) and idu in ids_lote[l]: asig.append(idu); como.append('ID ÚNICO de la validación'); continue
        prim = g.APARTADO_ORDEN.min()
        if pd.notna(prim) and pd.notna(f) and f < prim - pd.Timedelta(days=31):
            asig.append(None); como.append('Pago de una venta anterior que no está en el CRM'); continue
        if len(g) == 1: asig.append(g.ID_UNICO.iloc[0]); como.append('Única venta del lote'); continue
        ok = g[(g.APARTADO_ORDEN <= f) & (g.SIG_APARTADO.isna() | (f < g.SIG_APARTADO))]
        if len(ok) == 1: asig.append(ok.ID_UNICO.iloc[0]); como.append('Por fecha (venta vigente en esa fecha)')
        else:
            a_ = g[g.ESTATUS == 'ACTIVA']; asig.append((a_ if len(a_) else g).ID_UNICO.iloc[-1]); como.append('REVISAR: fecha fuera de rango; se ligó a la venta activa')
    M['ID_UNICO_VENTA'] = asig; M['COMO_SE_LIGO'] = como
    est = V.set_index('ID_UNICO').ESTATUS
    M['ESTATUS_VENTA'] = M.ID_UNICO_VENTA.map(est).fillna('SIN VENTA EN EL CRM')
    # -------- sede de la venta: control > CRM (Lotes contratados) > sede del asesor en las validaciones
    sede_ctl = de_ctl('SEDE_CONTROL').map(limpia_sede)
    sede_lc = lc('SEDE').map(limpia_sede)
    ase = M[M.PUESTO.astype(str).eq('Asesor') & M.SEDE_PAGO.notna()]
    s_ase = ase.groupby(['ID_UNICO_VENTA', 'SEDE_PAGO']).MONTO.sum().reset_index().sort_values('MONTO').drop_duplicates('ID_UNICO_VENTA', keep='last').set_index('ID_UNICO_VENTA').SEDE_PAGO
    s_cualq = M[M.SEDE_PAGO.notna()].groupby('ID_UNICO_VENTA').SEDE_PAGO.agg(lambda x: x.value_counts().index[0])
    V['SEDE'] = sede_ctl.combine_first(sede_lc).combine_first(V.ID_UNICO.map(s_ase)).combine_first(V.ID_UNICO.map(s_cualq)).fillna('SIN ESPECIFICAR')
    V['FUENTE_SEDE'] = np.select([sede_ctl.notna(), sede_lc.notna(), V.ID_UNICO.map(s_ase).notna() | V.ID_UNICO.map(s_cualq).notna()],
                                 ['Control del especialista', 'CRM · Lotes contratados', 'Validaciones (sede del asesor)'], 'Sin dato')
    M['SEDE'] = M.ID_UNICO_VENTA.map(V.set_index('ID_UNICO').SEDE).fillna(M.SEDE_PAGO).fillna('SIN ESPECIFICAR')
    # -------- comisionistas de la venta: validaciones (nombre que más se repite por puesto) > Lotes contratados > control
    def nombres(p):
        x = M[(M.PUESTO == p) & M.COMISIONISTA.notna() & M.ID_UNICO_VENTA.notna()]
        return x.groupby('ID_UNICO_VENTA').COMISIONISTA.agg(lambda s: ', '.join(s.astype(str).str.strip().value_counts().index[:2]))
    texto = lambda s: s.where(s.map(lambda v: isinstance(v, str) and bool(re.search('[A-Za-z]{3}', v))))
    V['ASESOR'] = V.ID_UNICO.map(nombres('Asesor')).combine_first(lc('ASESOR(ES)')).combine_first(texto(de_ctl('ASESOR_CONTROL')))
    V['COORDINADOR'] = V.ID_UNICO.map(nombres('Coordinador')).combine_first(texto(de_ctl('COORDINADOR_CONTROL')))
    V['GERENTE'] = V.ID_UNICO.map(nombres('Gerente')).combine_first(lc('GERENTE')).combine_first(texto(de_ctl('GERENTE_CONTROL')))
    V['SUBDIRECTOR'] = V.ID_UNICO.map(nombres('Subdirector')).combine_first(texto(de_ctl('SUBDIRECTOR_CONTROL')))
    V['DIRECTOR'] = V.ID_UNICO.map(nombres('Director'))
    # -------- etapa A: datos generales
    V['SUPERFICIE'] = pd.to_numeric(de_ctl('SUPERFICIE'), errors='coerce')
    V['PRECIO_M2'] = np.where(V.SUPERFICIE > 0, (V.PRECIO / V.SUPERFICIE).round(2), pd.to_numeric(de_ctl('PRECIO_M2_CONTROL'), errors='coerce'))
    V['TIPO_CONTRATO'] = lc('TIPO CONTRATO').combine_first(V.TIPO_CONTRATO_CRM).combine_first(de_ctl('TIPO_CONTRATO_CONTROL').map(lambda x: str(x).strip().title() if pd.notna(x) else None))
    V['REFERENCIA'] = pd.to_numeric((V['REFERENCIA'] if 'REFERENCIA' in V else pd.Series(np.nan, index=V.index)).combine_first(lc('REFERENCIA')).combine_first(de_ctl('REFERENCIA_CONTROL')), errors='coerce')
    V['ID_CLIENTE'] = V.ID_UNICO.astype(str).str.split('-').str[1].where(~V.ID_UNICO.astype(str).str.endswith('SIN CLIENTE'))
    V['CLIENTE'] = V['CLIENTE'].combine_first(lc('CLIENTE')) if 'CLIENTE' in V else lc('CLIENTE')
    eng = pd.to_numeric(lc('PORCENTAJE ENGANCHE'), errors='coerce').combine_first(pd.to_numeric(de_ctl('PCT_ENGANCHE_CONTROL'), errors='coerce'))
    V['PCT_ENGANCHE'] = eng.where(eng <= 1, eng / 100).round(4)       # siempre como fracción (0.10 = 10%)
    V['PLAZO'] = pd.to_numeric(lc('TOTAL DEL PLAZO'), errors='coerce').combine_first(pd.to_numeric(de_ctl('PLAZO_CONTROL'), errors='coerce'))
    V['MSI'] = pd.to_numeric(lc('NÚMERO DE MSI'), errors='coerce')
    V['MSI_ENG_DIFERIDO'] = pd.to_numeric(lc('MSI ENGANCHE DIFERIDO'), errors='coerce')
    V['PRIMERA_MENSUALIDAD'] = pd.to_datetime(lc('FECHA PRIMER MENSUALIDAD'), errors='coerce', dayfirst=True).combine_first(pd.to_datetime(de_ctl('INICIO_MENSUALIDAD_CONTROL'), errors='coerce'))
    for c in ('MENSUALIDAD_MSI', 'MENSUALIDAD_1', 'MENSUALIDAD_1_25', 'MENSUALIDAD_1_50', 'MENSUALIDAD_ENG_DIFERIDO'): V[c] = pd.to_numeric(de_ctl(c), errors='coerce')
    V['REUBICACION'] = lc('REUBICACIÓN').where(lc('REUBICACIÓN').notna(), V.VIENE_DE_REUBICACION.map({'SÍ': 'REUBICADO', 'NO': None}))
    V['TIPO_VENTA'] = V['TIPO DE VENTA'] if 'TIPO DE VENTA' in V else None
    V['USO'] = V.LOTE.map(uso_de_lote)
    V['PROYECTO'] = des
    # -------- etapa B: estatus y tres fechas
    # fechas del control con año imposible (2125, 2031, 2002…) o posteriores a la descarga: son errores de captura; no se cuentan
    def valida(c):
        f = pd.to_datetime(de_ctl(c), errors='coerce')
        mala = f.notna() & ((f < pd.Timestamp('2015-01-01')) | (f > hoy + pd.Timedelta(days=1)))
        return f.where(~mala), f.where(mala)
    V['FIRMA_CLIENTE'], firma_mala = valida('FIRMA_CLIENTE_CONTROL')
    fin_ctl, fin_mala = valida('FECHA_ESTATUS15_CONTROL')
    fila_ctl = de_ctl('FILA_CONTROL'); arch_ctl = de_ctl('ARCHIVO_CONTROL')
    for etiqueta, malas in (('firma del cliente ("Fecha de contrato")', firma_mala), ('contratación en sistema (Estatus 15)', fin_mala)):
        for i in malas[malas.notna() & act].index:
            cal.append((des, 'Fecha mal capturada', f'Lote {V.at[i, "LOTE"]}: fecha de {etiqueta} = {malas[i]:%d/%m/%Y} '
                        f'({arch_ctl[i]}, fila {int(fila_ctl[i]) if pd.notna(fila_ctl[i]) else "?"})',
                        'No se usa para contar la venta. Corregir en el control del especialista.'))
    if len(D_ctl):
        fv = pd.to_datetime(D_ctl.FIRMA_CLIENTE_CONTROL, errors='coerce'); fv = fv[(fv >= pd.Timestamp('2015-01-01')) & (fv <= hoy + pd.Timedelta(days=1))]
        if fv.notna().any():
            cal.append((des, 'Fechas', f'Firma del cliente más reciente capturada en el control: {fv.max():%d/%m/%Y}',
                        'Las ventas firmadas después todavía no están en el control: se cuentan provisionalmente por la finalización del CRM '
                        '(solo si vienen en la descarga Lotes contratados) hasta que el especialista actualice su control.'))
    e9 = crm_descargas.estatus9(des)
    V['ENVIO_RL'] = V.ID_UNICO.map(e9) if len(e9) else pd.NaT
    fin_crm = pd.to_datetime(lc('FECHA DE CONTRATADO'), errors='coerce')
    V['FINALIZACION'] = fin_crm.combine_first(fin_ctl)
    V.loc[~act, ['FIRMA_CLIENTE', 'ENVIO_RL', 'FINALIZACION']] = pd.NaT
    V['FUENTE_FIRMA'] = np.select([V.FIRMA_CLIENTE.notna(), firma_mala.notna() & act], ['Control del especialista (Fecha de contrato)',
                                  'Fecha mal capturada en el control (' + firma_mala.dt.strftime('%d/%m/%Y').fillna('') + '): no se cuenta'], 'Sin dato en el control')
    V['FUENTE_FINALIZACION'] = np.select([fin_crm.notna() & act, fin_ctl.notna() & act], ['CRM · Lotes contratados (fecha de contratado)', 'Control (Fecha contratación sistema, Estatus 15)'], 'Sin dato')
    V['FECHA_CONTRATACION'] = V.FIRMA_CLIENTE.combine_first(V.FINALIZACION)
    V['CRITERIO_CONTEO'] = np.select([V.FIRMA_CLIENTE.notna(), V.FINALIZACION.notna()], ['Firma del cliente', 'Provisional: fecha de finalización (falta firma del cliente)'], 'Sin fecha de contratación')
    V.loc[~act, 'CRITERIO_CONTEO'] = 'Venta cancelada'
    V['AÑO_CONTRATACION'] = V.FECHA_CONTRATACION.dt.year
    V['MES_CONTRATACION'] = V.FECHA_CONTRATACION.map(texto_mes)
    V['ESTATUS_CONTRATACION'] = np.select([~act, V.FINALIZACION.notna(), V.FIRMA_CLIENTE.notna()], ['CANCELADA', 'CONTRATADA (finalizada)', 'FIRMADA POR EL CLIENTE (en proceso)'], 'SIN FECHA EN SISTEMA')
    # -------- etapa C: comisiones
    casas = M.TIPO_VALIDACION.astype(str).str.contains('CASAS')
    pag = M[~casas].groupby('ID_UNICO_VENTA').MONTO.sum(); pag_c = M[casas].groupby('ID_UNICO_VENTA').MONTO.sum()
    n_pag = M.groupby('ID_UNICO_VENTA').MONTO.size(); ult = M.groupby('ID_UNICO_VENTA').FECHA_PAGO.max()
    V['PAGADO_BASE'] = V.ID_UNICO.map(pag).fillna(0).round(2)
    V['PAGADO_BASE_CASAS'] = V.ID_UNICO.map(pag_c).fillna(0).round(2)
    V['NUM_PAGOS'] = V.ID_UNICO.map(n_pag).fillna(0).astype(int)
    V['ULTIMO_PAGO'] = V.ID_UNICO.map(ult)
    multi = V.VENTAS_DEL_LOTE > 1; canc = ~act
    pag_lote = M[~casas & M.ID_UNICO_VENTA.notna()].groupby('LOTE').MONTO.sum()
    V['PAGADO_CRM_COMPARABLE'] = np.where(multi, V.LOTE.map(V.groupby('LOTE').PAGADO_CRM.sum()), V.PAGADO_CRM).astype(float).round(2)
    V['PAGADO_BASE_COMPARADO'] = np.where(multi, V.LOTE.map(pag_lote).fillna(0), V.PAGADO_BASE).astype(float).round(2)
    V.loc[canc & multi, ['PAGADO_BASE_COMPARADO', 'PAGADO_CRM_COMPARABLE']] = np.nan
    V['DIFERENCIA'] = (V.PAGADO_BASE_COMPARADO - V.PAGADO_CRM_COMPARABLE.fillna(0)).round(2)
    pct = V.PORCENTAJE_COMISION
    sin_emp = pd.Series(np.where(pct > 0.01, V.PAGADO_CRM * (pct - 0.01) / pct, V.PAGADO_CRM), index=V.index)
    V['PAGADO_CRM_SIN_EMPRESA'] = np.where(multi, V.LOTE.map(sin_emp.groupby(V.LOTE).sum()), sin_emp).astype(float).round(2)
    tiene_hist = len(P_hist) > 0
    def semaforo(r):
        if r.ESTATUS == 'CANCELADA' and r.VENTAS_DEL_LOTE > 1: return ('GRIS', 'Venta cancelada: se compara en la venta activa del lote')
        if not tiene_hist and (pd.isna(r.FECHA_APARTADO) or r.FECHA_APARTADO < corte):
            return ('GRIS', f'Sin control histórico: solo hay pagos desde {corte:%m/%Y}; no se compara')
        if pd.isna(r.PAGADO_CRM_COMPARABLE) or (r.PAGADO_CRM_COMPARABLE == 0 and r.PAGADO_BASE_COMPARADO > 0): return ('GRIS', 'Sin dato de pagado en el CRM')
        d = r.DIFERENCIA
        if abs(d) < 1: return ('VERDE', 'Cuadra')
        if abs(r.PAGADO_BASE_COMPARADO - r.PAGADO_CRM_SIN_EMPRESA) < 1: return ('VERDE', 'Cuadra sin la parte de Empresa (1%)')
        if abs(d) <= 0.02 * max(abs(r.PAGADO_CRM_COMPARABLE), 1): return ('AMARILLO', 'Diferencia menor (hasta 2%)')
        return ('ROJO', 'Base menor que el CRM' if d < 0 else 'Base mayor que el CRM')
    s = [semaforo(r) for r in V.itertuples()]
    V['SEMAFORO'] = [x[0] for x in s]; V['DETALLE_SEMAFORO'] = [x[1] for x in s]
    V['LOTE_CON_VARIAS_VENTAS'] = np.where(multi, 'SÍ', 'NO')
    # -------- calidad de datos del desarrollo
    sin_venta = M.COMO_SE_LIGO == 'Lote sin venta con comisión en el CRM'
    ant = M.COMO_SE_LIGO == 'Pago de una venta anterior que no está en el CRM'
    rev = M.COMO_SE_LIGO.astype(str).str.startswith('REVISAR')
    cal += [(des, 'Ventas', 'Ventas en el CRM (activas + canceladas)', f'{len(V):,} ({int(act.sum()):,} activas, {int((~act).sum()):,} canceladas)'),
            (des, 'Ventas', 'Ventas activas sin cliente en la descarga (ID ÚNICO tomado de Lotes contratados o validaciones)', f'{int((act & (V.FUENTE_ID_UNICO != "Descarga de comisiones")).sum()):,}'),
            (des, 'Ventas', 'Ventas sin ID ÚNICO (se identifican como ID LOTE-SIN CLIENTE)', f'{int(V.ID_UNICO.str.endswith("SIN CLIENTE").sum()):,}'),
            (des, 'Fechas', 'Ventas activas con firma del cliente (del control)', f'{int((act & V.FIRMA_CLIENTE.notna()).sum()):,} de {int(act.sum()):,}'),
            (des, 'Fechas', 'Ventas activas con fecha de firma mal capturada en el control (no se cuentan por firma)', f'{int((act & firma_mala.notna()).sum()):,}'),
            (des, 'Fechas', 'Ventas activas con fecha de finalización (CRM o control)', f'{int((act & V.FINALIZACION.notna()).sum()):,} de {int(act.sum()):,}'),
            (des, 'Fechas', 'Ventas activas con envío a RL (descarga Estatus 9)', f'{int((act & V.ENVIO_RL.notna()).sum()):,} de {int(act.sum()):,}' if len(e9) else 'No se cargó la descarga Estatus 9'),
            (des, 'Pagos', 'Pagos en la base de detalle', f'{len(M):,} · {M.MONTO.sum():,.2f}'),
            (des, 'Pagos', 'Tomados del control (histórico)', f'{int(M.ORIGEN.astype(str).str.startswith("HISTÓRICO").sum()):,} hasta {corte - pd.Timedelta(days=1):%d/%m/%Y}' if tiene_hist else 'Sin control histórico copiado'),
            (des, 'Pagos', 'Tomados de los archivos de validación', f'{int(M.ORIGEN.astype(str).str.startswith("VALIDACIÓN").sum()):,} desde {corte:%d/%m/%Y}' if meses else 'Sin validaciones de este desarrollo'),
            (des, 'Pagos', 'Pagos de lotes sin venta con comisión en el CRM', f'{int(sin_venta.sum()):,} · {M[sin_venta].MONTO.sum():,.2f}'),
            (des, 'Pagos', 'Pagos de una venta anterior que ya no está en el CRM', f'{int(ant.sum()):,} · {M[ant].MONTO.sum():,.2f}'),
            (des, 'Pagos', 'Pagos ligados a la venta activa por estar fuera de rango de fechas (revisar)', f'{int(rev.sum()):,} · {M[rev].MONTO.sum():,.2f}')]
    for k, v in V.SEMAFORO.value_counts().items(): cal.append((des, 'Semáforo', f'Ventas en {k}', f'{v:,}'))
    resumen = {'DESARROLLO': des, 'CONTROL': ' · '.join(i['archivo'] for i in infos) or 'Sin control copiado',
               'FORMATO DEL CONTROL': ' · '.join(sorted({i['formato'] for i in infos})) or '—',
               'PAGOS DESDE VALIDACIONES': f'{corte:%m/%Y}' if meses else '—', 'VENTAS': len(V), 'ACTIVAS': int(act.sum()), 'CANCELADAS': int((~act).sum()),
               'PAGOS EN LA BASE': len(M), 'PAGADO SEGÚN BASE': round(M.MONTO.sum(), 2), 'COMISIÓN TOTAL CRM': round(V.COMISION_TOTAL_CRM.sum(), 2),
               'PAGADO CRM': round(V.PAGADO_CRM.sum(), 2), 'PENDIENTE CRM': round(V.PENDIENTE_CRM.sum(), 2)}
    return V, M, cal, resumen

# ------------------------------------------------------------------ columnas finales
COL_VENTAS = [  # (etapa, columna interna, encabezado)
    ('A', 'PROYECTO', 'DESARROLLO'), ('A', 'ID_UNICO', 'ID ÚNICO'), ('A', 'ESTATUS', 'ESTATUS'), ('A', 'ID_LOTE', 'ID LOTE'), ('A', 'ID_CLIENTE', 'ID CLIENTE'),
    ('A', 'CONDOMINIO', 'CONDOMINIO'), ('A', 'LOTE', 'LOTE'), ('A', 'USO', 'USO'), ('A', 'REFERENCIA', 'REFERENCIA'), ('A', 'CLIENTE', 'CLIENTE'),
    ('A', 'SEDE', 'SEDE'), ('A', 'SUPERFICIE', 'SUPERFICIE (m²)'), ('A', 'PRECIO', 'PRECIO FINAL'), ('A', 'PRECIO_M2', 'PRECIO POR m²'),
    ('A', 'TIPO_CONTRATO', 'TIPO DE CONTRATO'), ('A', 'TIPO_VENTA', 'TIPO DE VENTA'), ('A', 'PLAN', 'PLAN DE VENTA'), ('A', 'PORCENTAJE_COMISION', '% COMISIÓN'),
    ('A', 'FECHA_APARTADO', 'FECHA DE APARTADO'), ('A', 'PCT_ENGANCHE', 'ENGANCHE'), ('A', 'PLAZO', 'PLAZO (MESES)'), ('A', 'MSI', 'MSI'),
    ('A', 'MSI_ENG_DIFERIDO', 'MSI ENGANCHE DIFERIDO'), ('A', 'PRIMERA_MENSUALIDAD', 'PRIMERA MENSUALIDAD'), ('A', 'MENSUALIDAD_MSI', 'MENSUALIDAD MSI'),
    ('A', 'MENSUALIDAD_1', 'MENSUALIDAD 1%'), ('A', 'ASESOR', 'ASESOR'), ('A', 'COORDINADOR', 'COORDINADOR'), ('A', 'GERENTE', 'GERENTE'),
    ('A', 'SUBDIRECTOR', 'SUBDIRECTOR'), ('A', 'DIRECTOR', 'DIRECTOR'), ('A', 'REUBICACION', 'REUBICACIÓN'),
    ('B', 'ESTATUS_CONTRATACION', 'ESTATUS DE CONTRATACIÓN'), ('B', 'FIRMA_CLIENTE', 'FIRMA DEL CLIENTE'), ('B', 'ENVIO_RL', 'ENVÍO A REPRESENTANTE LEGAL'),
    ('B', 'FINALIZACION', 'FINALIZACIÓN'), ('B', 'FECHA_CONTRATACION', 'FECHA PARA CONTAR LA VENTA'), ('B', 'AÑO_CONTRATACION', 'AÑO DE CONTRATACIÓN'),
    ('B', 'MES_CONTRATACION', 'MES DE CONTRATACIÓN'), ('B', 'CONTRATADA_MES_CORTE', 'CONTRATADA EN EL MES DE CORTE'), ('B', 'CRITERIO_CONTEO', 'CRITERIO DEL CONTEO'),
    ('B', 'FUENTE_FIRMA', 'FUENTE FIRMA DEL CLIENTE'), ('B', 'FUENTE_FINALIZACION', 'FUENTE FINALIZACIÓN'),
    ('C', 'COMISION_TOTAL_CRM', 'COMISIÓN TOTAL (CRM)'), ('C', 'PAGADO_CRM', 'PAGADO (CRM)'), ('C', 'PENDIENTE_CRM', 'PENDIENTE (CRM)'),
    ('C', 'PAGADO_BASE', 'PAGADO SEGÚN BASE DE PAGOS'), ('C', 'PAGADO_BASE_CASAS', 'PAGADO CASAS PREMIUM (BASE)'), ('C', 'NUM_PAGOS', 'NÚM. DE PAGOS'),
    ('C', 'ULTIMO_PAGO', 'ÚLTIMO PAGO'), ('C', 'PAGADO_CRM_COMPARABLE', 'PAGADO CRM COMPARADO'), ('C', 'PAGADO_BASE_COMPARADO', 'PAGADO BASE COMPARADO'),
    ('C', 'DIFERENCIA', 'DIFERENCIA BASE VS CRM'), ('C', 'SEMAFORO', 'SEMÁFORO'), ('C', 'DETALLE_SEMAFORO', 'DETALLE DEL SEMÁFORO'),
    ('D', 'VENTAS_DEL_LOTE', 'VENTAS EN EL LOTE'), ('D', 'LOTE_CON_VARIAS_VENTAS', 'LOTE CON VARIAS VENTAS'), ('D', 'MODULO_CRM', 'MÓDULO DEL CRM'),
    ('D', 'LOTE_EN_EL_CRM', 'LOTE COMO VIENE EN EL CRM'), ('D', 'FUENTE_ID_UNICO', 'FUENTE DEL ID ÚNICO'), ('D', 'FUENTE_SEDE', 'FUENTE DE LA SEDE')]
COL_PAGOS = [('PROYECTO', 'DESARROLLO'), ('ID_UNICO_VENTA', 'ID ÚNICO DE LA VENTA'), ('ESTATUS_VENTA', 'ESTATUS DE LA VENTA'), ('FECHA_PAGO', 'FECHA DE PAGO'),
             ('AÑO', 'AÑO'), ('MES', 'MES'), ('PERIODO', 'PERIODO'), ('TIPO_VALIDACION', 'TIPO DE VALIDACIÓN'), ('VALIDACION_ORIGINAL', 'VALIDACIÓN (COMO VIENE)'),
             ('LOTE', 'LOTE'), ('CLIENTE', 'CLIENTE'), ('SEDE', 'SEDE'), ('USO', 'USO'), ('PUESTO', 'PUESTO'), ('COMISIONISTA', 'COMISIONISTA'), ('MONTO', 'MONTO'),
             ('ORIGEN', 'ORIGEN'), ('ARCHIVO_ORIGEN', 'ARCHIVO DE ORIGEN'), ('COMO_SE_LIGO', 'CÓMO SE LIGÓ A LA VENTA'), ('FUENTE_FECHA', 'FUENTE DE LA FECHA'),
             ('COLUMNA_MONTO', 'COLUMNA DEL MONTO')]

def armar(lista):
    import leer_validaciones
    log('1 de 4 · Leyendo las validaciones de comisiones (solo las carpetas nuevas o con cambios)...')
    leer_validaciones.validaciones()
    P = pd.read_pickle(rutas.t('pagos_todos.pkl')); B = pd.read_pickle(rutas.t('bitacora_todos.pkl'))
    PV_all = pagos_validaciones(P)
    disponibles = sorted(set(crm_descargas.cargar('COMISIONES_ACTIVAS').PROYECTO.astype(str).str.strip().str.upper()) |
                         set(crm_descargas.cargar('COMISIONES_LIQUIDADAS').PROYECTO.astype(str).str.strip().str.upper()) |
                         set(crm_descargas.cargar('COMISIONES_CANCELADAS').PROYECTO.astype(str).str.strip().str.upper()))
    disponibles = [d for d in disponibles if re.match(r'^[A-Z0-9]{4,8}$', d)]
    des = disponibles if lista == ['TODOS'] else [d for d in lista if d]
    faltan = [d for d in des if d not in disponibles]
    if faltan: log('   ⚠ No aparecen en las descargas del CRM (se omiten): ' + ', '.join(faltan))
    des = [d for d in des if d in disponibles]
    if not des: raise SystemExit('Ninguno de los desarrollos elegidos aparece en las descargas del CRM.')
    fdesc = pd.to_datetime(max([crm_descargas.descargado(t) for t in ('COMISIONES_ACTIVAS', 'COMISIONES_LIQUIDADAS', 'COMISIONES_CANCELADAS')]), errors='coerce')
    if pd.isna(fdesc): fdesc = pd.Timestamp.now()
    log(f'2 de 4 · Armando el control de {len(des)} desarrollo(s)...')
    VV, MM, CAL, RES = [], [], [], []
    for i, d in enumerate(des, 1):
        log(f' · {d} ({i} de {len(des)})')
        r = armar_desarrollo(d, PV_all, CAL, fdesc)
        if r is None: continue
        V, M, cal, res = r
        M['PROYECTO'] = d; VV.append(V); MM.append(M); CAL += cal; RES.append(res)
        log(f'   {res["VENTAS"]:,} ventas ({res["ACTIVAS"]:,} activas, {res["CANCELADAS"]:,} canceladas) · {res["PAGOS EN LA BASE"]:,} pagos · pagado CRM {res["PAGADO CRM"]:,.2f}')
    V = pd.concat(VV, ignore_index=True); M = pd.concat(MM, ignore_index=True)
    lcd = crm_descargas.cargar('LOTES_CONTRATADOS')
    if len(lcd):
        fa = crm_descargas._fechas(lcd['FECHA DE APARTADO']); fcn = crm_descargas._fechas(lcd['FECHA DE CONTRATADO'])
        if fa.notna().any() and fcn.notna().any():
            CAL.append(('TODOS', 'Fuentes', f'La descarga «Lotes contratados» que se cargó trae ventas apartadas del {fa.min():%d/%m/%Y} al {fa.max():%d/%m/%Y} '
                        f'y contratadas del {fcn.min():%d/%m/%Y} al {fcn.max():%d/%m/%Y}.',
                        'Las ventas sin firma en el control solo se cuentan si vienen aquí: descargue el reporte con un rango de fechas amplio.'))
    # mes de corte: el último mes completo antes de la descarga más reciente de comisiones
    mes_corte = (fdesc.replace(day=1) - pd.Timedelta(days=1)).to_period('M')
    V['CONTRATADA_MES_CORTE'] = np.where(V.FECHA_CONTRATACION.dt.to_period('M') == mes_corte, 'SÍ', 'NO')
    M['AÑO'] = M.FECHA_PAGO.dt.year; M['MES'] = M.FECHA_PAGO.map(texto_mes); M['PERIODO'] = M.FECHA_PAGO.dt.strftime('%Y-%m'); M['USO'] = M.LOTE.map(uso_de_lote)
    M = M.sort_values(['PROYECTO', 'FECHA_PAGO', 'LOTE', 'PUESTO']).reset_index(drop=True)
    V = V.sort_values(['PROYECTO', 'LOTE', 'APARTADO_ORDEN'], na_position='first').reset_index(drop=True)
    VEN = pd.DataFrame({h: (V[c] if c in V else None) for _, c, h in COL_VENTAS})
    PAG = pd.DataFrame({h: (M[c] if c in M else None) for c, h in COL_PAGOS})
    etapas = [e for e, _, _ in COL_VENTAS]
    meta = {'fecha_corte': fdesc, 'mes_corte': mes_corte, 'desarrollos': des, 'etapas': etapas,
            'descargas': {t: crm_descargas.descargado(t) for t in crm_descargas.TIPOS}, 'info_crm': crm_descargas._info(),
            'lc_rango': (crm_descargas._info().get('LOTES_CONTRATADOS', {}).get('fecha_contratado_min', ''), crm_descargas._info().get('LOTES_CONTRATADOS', {}).get('fecha_contratado_max', '')),
            'validaciones': (PV_all.FECHA_PAGO.min(), PV_all.FECHA_PAGO.max())}
    B = B.copy(); B['GRUPO'] = B.GRUPO.str.title()
    return VEN, PAG, pd.DataFrame(RES), pd.DataFrame(CAL, columns=['DESARROLLO', 'TEMA', 'CONCEPTO', 'VALOR']), B, meta

if __name__ == '__main__':
    lista = [x.strip().upper() for x in (sys.argv[1] if len(sys.argv) > 1 else 'TODOS').split(',')]
    salida = sys.argv[2] if len(sys.argv) > 2 and sys.argv[2].strip() else rutas.SALIDA
    VEN, PAG, RES, CAL, B, meta = armar(lista)
    pd.to_pickle((VEN, PAG, RES, CAL, B, meta), rutas.t('ultimo_master.pkl'))
    import escribir_excel
    log('3 de 4 · Escribiendo el Excel con formato (hojas INFO, calidad de datos y bases BD VENTAS / BD PAGOS)...')
    out = escribir_excel.escribir(VEN, PAG, RES, CAL, B, meta, salida)
    log('@@ARCHIVO=' + out)
    act = VEN['ESTATUS'] == 'ACTIVA'
    log(f'   Ventas: {len(VEN):,} ({int(act.sum()):,} activas · {int((~act).sum()):,} canceladas) · Pagos: {len(PAG):,} por {PAG["MONTO"].sum():,.2f}')
    log(f'   Comisión total CRM {VEN["COMISIÓN TOTAL (CRM)"].sum():,.2f} · pagado CRM {VEN["PAGADO (CRM)"].sum():,.2f} · pendiente CRM {VEN["PENDIENTE (CRM)"].sum():,.2f}')
    log('   Semáforo: ' + ', '.join(f'{k} {v:,}' for k, v in VEN['SEMÁFORO'].value_counts().items()))
