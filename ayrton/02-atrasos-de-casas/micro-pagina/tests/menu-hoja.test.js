/**
 * Menú «Atrasos» de la hoja de Silvia (menu-hoja/src/Menu.gs): el asunto y la tabla de cada borrador.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const M = require('../menu-hoja/src/Menu.gs');

test('asunto del correo: igual que el de Silvia, con meses cruzados y sin acentos en el área', () => {
  assert.equal(M.asunto_('2026-11-09', 'JURÍDICO'), 'ATRASOS CASAS PREMIUM | JURIDICO | DEL 09 AL 13 DE NOVIEMBRE 2026');
  assert.equal(M.rango_('2026-11-30'), 'DEL 30 DE NOVIEMBRE AL 04 DE DICIEMBRE 2026');
  assert.equal(M.asunto_('2026-12-07', 'ADMINISTRACIÓN'), 'ATRASOS CASAS PREMIUM | ADMINISTRACION | DEL 07 AL 11 DE DICIEMBRE 2026');
});

test('borradores: un grupo por semana y área, solo lotes «Por avisar», montos por puesto', () => {
  const tar = [{ linea: 'Casas Premium', puesto: 'Director', monto: 100 }, { linea: 'Casas Premium', puesto: 'Ejecutivo', monto: 600 }];
  const base = { Semana: '2026-11-30', 'Área': 'JURÍDICO', 'Estatus CRM': 'VALIDACION', 'Entrada al estatus': '2026-11-25',
                 'Días de atraso': 3, 'Línea de negocio': 'Casas Premium', Tipo: 'Atraso', Contrato: 'Compraventa',
                 Director: 'DIRECTORA X', 'Responsable (ejecutivo)': 'EJECUTIVO Y' };
  const filas = [
    Object.assign({}, base, { Lote: 'B-002', Estado: 'Por avisar' }),
    Object.assign({}, base, { Lote: 'A-001', Estado: 'Por avisar' }),
    Object.assign({}, base, { Lote: 'F-006', Estado: 'Revisa: primero pon la fecha en "Avisé el"' }),
    Object.assign({}, base, { Lote: 'G-007', Estado: 'Revisa: falta la justificación' }),
    Object.assign({}, base, { Lote: 'C-003', Estado: 'Esperando · vence 02/12' }),
    Object.assign({}, base, { Lote: 'D-004', Estado: 'Por avisar', 'Área': 'PROYECTOS', Contrato: 'Obra' }),
  ];
  const g = M.grupos_(filas, tar);
  assert.equal(g.length, 2);
  const jur = g.find((x) => x.area === 'JURÍDICO');
  assert.deepEqual(jur.lotes.map((l) => l.l), ['A-001', 'B-002', 'F-006']);   // sin avisar aunque ya tenga algo
  const p = jur.lotes[0].p;
  assert.deepEqual(p.find((x) => x[0] === 'DIRECTOR'), ['DIRECTOR', 'DIRECTORA X', 300]);
  assert.deepEqual(p.find((x) => x[0] === 'EJECUTIVO'), ['EJECUTIVO', 'EJECUTIVO Y', 1800]);
  assert.deepEqual(p.find((x) => x[0] === 'GERENTE'), ['GERENTE', '(por confirmar)', null]);
  // incidencia: 1 día
  const inc = M.grupos_([Object.assign({}, base, { Lote: 'E-005', Estado: 'Por avisar', Tipo: 'Incidencia' })], tar)[0].lotes[0];
  assert.equal(inc.n, 'Incidencia');
  assert.deepEqual(inc.p.find((x) => x[0] === 'DIRECTOR'), ['DIRECTOR', 'DIRECTORA X', 100]);
  // contrato de obra: solo el Director
  assert.deepEqual(g.find((x) => x.area === 'PROYECTOS').lotes[0].p.map((x) => x[0]), ['DIRECTOR']);
});

test('Mandar a CH: solo lo que falta (misma persona + lote + asunto no se repite) y avisa si falta el depto', () => {
  const r = (nombre, lote, depto) => ({ PROYECTO: 'CASAS PREMIUM', NOMBRE: nombre, DEPTO: depto, MONTO: 100,
    OBSERVACIONES: 'ATRASO EN PROCESO DE CASAS PREMIUM (' + lote + ')', 'LINK CORREO': 'ATRASOS CASAS PREMIUM | JURIDICO | DEL 30 DE NOVIEMBRE AL 04 DE DICIEMBRE 2026' });
  const existentes = [r('José Pérez', 'A-001', 'X')];
  const x = M.nuevosCH_([r('JOSE PEREZ', 'A-001', 'X'), r('ANA LUZ', 'A-001', 'Y'), r('ANA LUZ', 'A-001', 'Y'), r('SIN DEPTO', 'B-002', ''),
                         { PROYECTO: 'Nada pendiente para CH' }], existentes);
  assert.equal(x.repetidos, 2, 'la que ya estaba (sin acentos) y la repetida en la misma tanda');
  assert.deepEqual(x.nuevos.map((f) => f.NOMBRE), ['ANA LUZ', 'SIN DEPTO']);
  assert.deepEqual(x.sinDepto, ['SIN DEPTO']);
});

test('candado: justificación solo con No / Una parte; días que perdono solo con Una parte', () => {
  const r = M.limpiarIncoherentes_([['Sí'], ['No'], ['Una parte'], [''], ['No']],
                                   [['J-01'], ['J-01'], ['J-02'], ['J-03'], ['']],
                                   [[''], ['2'], ['1'], [''], ['']]);
  assert.deepEqual(r.j.map((x) => x[0]), ['', 'J-01', 'J-02', '', '']);
  assert.deepEqual(r.p.map((x) => x[0]), ['', '', '1', '', '']);
  assert.equal(r.quitadosJ, 2);
  assert.equal(r.quitadosP, 1);
});

test('lotes de «Para CH»: el lote entre paréntesis al final de OBSERVACIONES', () => {
  const o = M.lotesDe_([{ OBSERVACIONES: 'ATRASO EN PROCESO DE CASAS PREMIUM (CMP-12)' },
                        { OBSERVACIONES: 'INCIDENCIA EN PROCESO DE CASAS PREMIUM (CMP-7) ' }, { OBSERVACIONES: '' }]);
  assert.deepEqual(Object.keys(o).sort(), ['CMP-12', 'CMP-7']);
});

test('aviso del candado: claro y con comillas normales', () => {
  const a = M.avisoCandado_(false, true, false);
  assert.equal(a.titulo, 'No se guardó');
  assert.match(a.texto, /^Primero elige "No" o "Una parte" en "¿Se multa\?"/);
  const b = M.avisoCandado_(true, true, true);
  assert.equal(b.titulo, 'Se borró "Justificación" y "Días que perdono"');
  for (const x of [a, b, M.avisoCandado_(false, false, true)]) assert.doesNotMatch(x.titulo + x.texto, /[«»]/);
});

test('agregar incidencia: áreas de «Línea por área», sin repetir y en su orden', () => {
  const areas = M.areasDe_([['CONTRALORÍA'], ['CONTRALORÍA'], ['JURÍDICO'], [''], [null], ['ADMINISTRACIÓN'], ['JURÍDICO']]);
  assert.deepEqual(areas, ['CONTRALORÍA', 'JURÍDICO', 'ADMINISTRACIÓN']);
});

test('agregar incidencia: el área por número, por nombre sin acentos o por el inicio', () => {
  const areas = ['CONTRALORÍA', 'ADMINISTRACIÓN', 'PROYECTOS', 'JURÍDICO'];
  assert.equal(M.elegirArea_('4', areas), 'JURÍDICO');
  assert.equal(M.elegirArea_(' juridico ', areas), 'JURÍDICO');
  assert.equal(M.elegirArea_('admin', areas), 'ADMINISTRACIÓN');
  assert.equal(M.elegirArea_('9', areas), null);
  assert.equal(M.elegirArea_('0', areas), null);
  assert.equal(M.elegirArea_('Sistemas', areas), null);
  assert.equal(M.elegirArea_('', areas), null);
});

test('agregar incidencia: fecha del correo (vacío = hoy, dd/mm, sin futuras)', () => {
  const hoy = new Date(2026, 11, 7, 15, 30);
  const iso = (d) => d && [d.getFullYear(), d.getMonth() + 1, d.getDate()].join('-');
  assert.equal(iso(M.fechaCorreo_('', hoy)), '2026-12-7');
  assert.equal(iso(M.fechaCorreo_('05/12', hoy)), '2026-12-5');
  assert.equal(iso(M.fechaCorreo_('5-12-26', hoy)), '2026-12-5');
  assert.equal(iso(M.fechaCorreo_('28/12', new Date(2027, 0, 4))), '2026-12-28');   // en enero, el correo de diciembre
  assert.equal(M.fechaCorreo_('31/02', hoy), null);
  assert.equal(M.fechaCorreo_('20/12/2026', hoy), null);                             // futura
  assert.equal(M.fechaCorreo_('ayer', hoy), null);
});

test('agregar incidencia: el lunes de la semana', () => {
  const iso = (d) => [d.getFullYear(), d.getMonth() + 1, d.getDate()].join('-');
  assert.equal(iso(M.lunesDe_(new Date(2026, 11, 7))), '2026-12-7');    // lunes
  assert.equal(iso(M.lunesDe_(new Date(2026, 11, 13))), '2026-12-7');   // domingo
  assert.equal(iso(M.lunesDe_(new Date(2026, 11, 3))), '2026-11-30');   // cruza de mes
});

test('agregar incidencia: el renglón (1 día, Tipo Incidencia, motivo) y datos del lote si ya estaba', () => {
  const x = { lote: 'CDMMNL-MAPH-017', area: 'JURÍDICO', motivo: 'Corrida con fechas incorrectas',
              correo: new Date(2026, 11, 5), lunes: new Date(2026, 11, 7) };
  const f = M.filaIncidencia_(x, null);
  assert.equal(f['Tipo'], 'Incidencia');
  assert.equal(f['Días de atraso'], 1);
  assert.equal(f['Estatus CRM'], 'INCIDENCIA: Corrida con fechas incorrectas');
  assert.equal(f['Línea de negocio'], 'Casas Premium');
  assert.equal(f['Contrato'], '');
  assert.equal(f['Detalle del atraso'], 'Incidencia reportada por correo el 05/12/2026: Corrida con fechas incorrectas.');
  const g = M.filaIncidencia_(x, { 'Línea de negocio': 'Casas Premium (tarifa anterior)', Contrato: 'Obra', 'ID lote': 107262 });
  assert.equal(g['Línea de negocio'], 'Casas Premium (tarifa anterior)');
  assert.equal(g['Contrato'], 'Obra');
  assert.equal(g['ID lote'], 107262);
  assert.equal('Ejecutivo correcto' in f, false);
  assert.equal(M.filaIncidencia_(Object.assign({}, x, { ejecutivo: 'PERSONA DE PRUEBA' }), null)['Ejecutivo correcto'], 'PERSONA DE PRUEBA');
});

test('agregar incidencia: avisa si ese lote ya tiene incidencia esa semana (no si es atraso u otra semana)', () => {
  const filas = [{ Tipo: 'Incidencia', Lote: 'cdmmnl-maph-017', Semana: '2026-12-07' },
                 { Tipo: 'Atraso', Lote: 'A-001', Semana: '2026-12-07' }];
  assert.equal(M.incidenciaRepetida_(filas, 'CDMMNL-MAPH-017', '2026-12-07'), true);
  assert.equal(M.incidenciaRepetida_(filas, 'CDMMNL-MAPH-017', '2026-11-30'), false);
  assert.equal(M.incidenciaRepetida_(filas, 'A-001', '2026-12-07'), false);
});

test('historial del lote: semanas del sistema y de antes, de la más nueva a la más vieja, con sus movimientos', () => {
  const filas = [
    { Lote: 'A-001', Semana: '2026-11-30', 'Área': 'JURÍDICO', 'Estatus CRM': 'VALIDACION', Tipo: 'Atraso', 'Días nuevos': 2,
      'Días de atraso': 5, Estado: 'Cerrado · en CH', Multa: 1400, Rebotes: '3 · CRM 4 d / tramos 7 d',
      'Movimientos del lote (detalle)': '01/11 entra\n03/11 sale', 'Hoy en el CRM': 'Ya avanzó' },
    { Lote: 'a-001', Semana: '2026-12-07', 'Área': 'CONTRALORÍA', 'Estatus CRM': 'INCIDENCIA: x', Tipo: 'Incidencia',
      'Días nuevos': 1, Estado: 'Por avisar', Multa: '', Rebotes: '', 'Movimientos del lote (detalle)': '', 'Hoy en el CRM': '' },
    { Lote: 'B-002', Semana: '2026-12-07' },
  ];
  const previas = [{ Lote: 'A-001', Semana: '2026-08-24', 'Área': 'CONTRALORÍA', 'Estatus CRM': 'VALIDACION DE CONTRATO',
                     'Días reportados': 3, 'Monto reportado': 600, 'Cobrado en CH': 'Sí' }];
  const h = M.historialLote_(' a-001 ', filas, previas);
  assert.equal(h.lote, 'A-001');
  assert.deepEqual(h.semanas.map((s) => [s.semana, s.dias, s.fuente]),
    [['2026-12-07', 'Incidencia', 'Sistema'], ['2026-11-30', 2, 'Sistema'], ['2026-08-24', 3, 'Antes del sistema']]);
  assert.equal(h.semanas[2].estado, 'Cobrado en CH');
  assert.equal(h.movimientos, '01/11 entra\n03/11 sale');
  assert.equal(h.rebotes, '3 · CRM 4 d / tramos 7 d');
  assert.equal(h.estatus, 'VALIDACION');
  assert.equal(M.historialLote_('Z-999', filas, previas), null);
  const html = M.htmlHistorial_(h);
  assert.ok(html.includes('07/12/2026') && html.includes('Antes del sistema') && html.includes('&lt;') === false);
  assert.ok(M.htmlHistorial_(Object.assign({}, h, { movimientos: '<b>' })).includes('&lt;b&gt;'));
});

test('historial del lote: los movimientos se agrupan en vueltas (entra → sale) para la línea de tiempo', () => {
  const mov = ['26/10 08:56 entra (avance) desde INTEGRACION', '27/10 17:07 sale (rechazo) a INTEGRACION · 1 d',
               '04/11 12:24 entra (corrección) desde INTEGRACION', '06/11 16:09 sale (rechazo) a INTEGRACION · 2 d',
               '17/11 16:29 entra (corrección) desde INTEGRACION'].join('\n');
  const t = M.vueltas_(mov);
  assert.equal(t.vueltas.length, 3);
  assert.deepEqual(t.vueltas[0].sale, { cuando: '27/10 17:07', tipo: 'rechazo', lugar: 'INTEGRACION', dias: 1 });
  assert.equal(t.vueltas[2].sale, null);                                  // sigue en el estatus
  assert.equal(M.vueltas_('05/11 10:00 sale (rechazo) a X · 3 d').vueltas[0].entra, null);   // ya estaba antes
  assert.deepEqual(M.vueltas_('algo raro').otras, ['algo raro']);
  const html = M.htmlTimeline_(mov, '3 · CRM 4 d / tramos 7 d');
  const html2 = M.htmlTimeline_(mov, '3 · CRM 4 d / tramos 7 d', 'REVISION DE EXPEDIENTE');
  assert.ok(html2.includes('Vuelta 3 · sigue en el estatus') && html2.includes('sumando cada vuelta'));
  assert.ok(html2.includes('entró a <b style="color:#06263A">REVISION DE EXPEDIENTE</b>') && html2.includes('venía de INTEGRACION'));
  assert.ok(html2.includes('lo regresaron a INTEGRACION') && html2.includes('Sigue en REVISION DE EXPEDIENTE'));
  assert.ok(html.includes('este estatus'));
  assert.ok(M.htmlTimeline_('01/11 10:00 entra (avance) desde A\n03/11 10:00 sale (avance) a B · 2 d', '', 'E').includes('pasó a B'));
  assert.ok(M.htmlTimeline_('', '').includes('No lo regresaron de este estatus'));
});

test('borradores: el monto sale de «Días a cobrar» (no del total) y el correo dice los dos números', () => {
  const tar = [{ linea: 'Casas Premium', puesto: 'Director', monto: 100 }];
  const f = { Semana: '2026-11-30', 'Área': 'CONTRALORÍA', Lote: 'S-005', Estado: 'Por avisar', Tipo: 'Atraso',
              'Estatus CRM': 'VALIDACION', 'Días de atraso': 150, 'Días a cobrar': 3, 'Línea de negocio': 'Casas Premium',
              Contrato: 'Compraventa', Director: 'DIRECTORA X' };
  const l = M.grupos_([f], tar)[0].lotes[0];
  assert.equal(l.n, 150);
  assert.equal(l.c, 3);
  assert.deepEqual(l.p.find((x) => x[0] === 'DIRECTOR'), ['DIRECTOR', 'DIRECTORA X', 300]);
  // con el nombre viejo de la columna también
  const v = Object.assign({}, f, { 'Días nuevos': 3 }); delete v['Días a cobrar'];
  assert.equal(M.grupos_([v], tar)[0].lotes[0].c, 3);
});

test('historial del lote: recorrido por estatus (número, días y «sigue») y el número en las semanas', () => {
  const rec = '16/11/2026 10:00 · Avance · 5 GENERACION DE CONTRATOS → 8 VALIDACION DE CONTRATO · 2 d\n' +
              '18/11/2026 12:00 · Rechazo · 8 VALIDACION DE CONTRATO → 5 GENERACION DE CONTRATOS · 1 d\n' +
              '19/11/2026 09:00 · Corrección · 5 GENERACION DE CONTRATOS → 8 VALIDACION DE CONTRATO · sigue · 3 d';
  const r = M.pasosRecorrido_(rec);
  assert.equal(r.pasos.length, 3);
  assert.deepEqual(r.pasos[1], { cuando: '18/11/2026 12:00', tipo: 'rechazo', deNum: 8, de: 'VALIDACION DE CONTRATO', aNum: 5,
                                 a: 'GENERACION DE CONTRATOS', dias: 1, sigue: false });
  assert.equal(r.pasos[2].sigue, true);
  const html = M.htmlRecorrido_(rec);
  assert.ok(html.includes('sigue · 3 d') && html.includes('lo regresaron desde'));
  assert.ok(html.includes('<b>1</b> rechazo(s) y <b>1</b> corrección(es)') && !html.includes('volvió a empezar'));
  const re = M.htmlRecorrido_('07/07/2026 12:40 · Avance · APARTADO CAJA → 1 SELECCION DE MODELOS · 0 d\n' +
                              '29/09/2026 17:00 · Avance · APARTADO CAJA → 1 SELECCION DE MODELOS · sigue · 2 d');
  assert.ok(re.includes('volvió a empezar 1 vez') && re.includes('↺ volvió a empezar desde APARTADO CAJA'));
  assert.ok(M.htmlRecorrido_('').includes('Todavía no hay recorrido'));
  const h = M.historialLote_('X-1', [{ Semana: '2026-11-30', 'Área': 'CONTRALORÍA', Lote: 'X-1', 'Estatus CRM': 'VALIDACION DE CONTRATO',
                                       'Núm. estatus': 8, 'Recorrido por estatus': rec }], []);
  assert.equal(h.semanas[0].estatus, '8 · VALIDACION DE CONTRATO');
  assert.equal(h.recorrido, rec);
  assert.ok(M.htmlHistorial_(h).includes('Cómo avanzó por los estatus'));
});

test('ELIMINAR en «Área»: no borra lo que ya está en CH y deja constancia', () => {
  assert.equal(M.motivoNoEliminar_({ 'Registrado en CH': true }), 'ya está registrado en CH');
  assert.equal(M.motivoNoEliminar_({ 'Registrado en CH': 'TRUE' }), 'ya está registrado en CH');
  assert.equal(M.motivoNoEliminar_({ 'En CH': 'ENVIADO' }), 'ya se mandó a CH');
  assert.equal(M.motivoNoEliminar_({ 'Registrado en CH': false, 'En CH': '' }), '');
  const f = { Semana: '2026-11-30', Lote: 'X-1', 'Estatus CRM': 'VALIDACION DE CONTRATO', Estado: 'Por avisar' };
  assert.deepEqual(M.filaEliminado_(f, 'CONTRALORÍA', 'hoy', 'a@b'), ['hoy', '2026-11-30', 'CONTRALORÍA', 'X-1', 'VALIDACION DE CONTRATO', 'Por avisar', 'a@b']);
});

test('borradores: cada área lleva solo los puestos de su línea (Jurídico = Director y ejecutivo)', () => {
  const tar = ['Director', 'Subdirector', 'Gerente', 'Coordinador', 'Ejecutivo'].map((p) => ({ linea: 'Casas Premium', puesto: p, monto: 100 }));
  const f = { Semana: '2026-11-30', 'Área': 'JURÍDICO', Lote: 'A-001', Estado: 'Por avisar', 'Estatus CRM': 'X', 'Días de atraso': 2,
              'Línea de negocio': 'Casas Premium', Tipo: 'Atraso', Contrato: 'Compraventa', Director: 'D', 'Responsable (ejecutivo)': 'E' };
  const puestos = { 'JURIDICO|Director': true, 'JURIDICO|Ejecutivo': true, 'CONTRALORIA|Director': true, 'CONTRALORIA|Gerente': true };
  const p = M.grupos_([f], tar, puestos)[0].lotes[0].p;
  assert.deepEqual(p, [['DIRECTOR', 'D', 200], ['EJECUTIVO', 'E', 200]]);            // sin «(por confirmar)» que sume
  const c = M.grupos_([Object.assign({}, f, { 'Área': 'CONTRALORÍA', Gerente: '' })], tar, puestos)[0].lotes[0].p;
  assert.deepEqual(c.map((x) => x[0]), ['DIRECTOR', 'GERENTE', 'EJECUTIVO']);      // puesto que sí tiene, aunque falte el nombre
  assert.equal(M.grupos_([f], tar)[0].lotes[0].p.length, 5);                        // sin la línea: como antes
});
