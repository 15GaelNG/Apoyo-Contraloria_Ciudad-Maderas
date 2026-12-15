/**
 * La lógica de Atrasos (src/atrasos/Logica.gs) debe dar exactamente lo mismo que generar_atrasos.py.
 * Necesita tests/fixtures/ (se arma con `npm run fixture`; no se sube a git porque trae datos de clientes).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const L = require('../src/atrasos/Logica.gs');
const CFG = require('../src/atrasos/ConfigInicial.gs');

const FIX = path.join(__dirname, 'fixtures');
const FECHA = '2026-11-27';
const hay = fs.existsSync(path.join(FIX, 'esperado.json'));
const leer = (n) => JSON.parse(fs.readFileSync(path.join(FIX, n), 'utf8'));

test('días hábiles: la regla del sábado y el conteo normal', () => {
  const d = L.dia;
  // Entra viernes 20/11 → corte viernes 27/11: lun–vie = 5.
  assert.equal(L.diasHabiles(d('2026-11-20'), d('2026-11-27'), {}), 5);
  // Entra sábado 14/11: el lunes 16 tampoco cuenta → 17..27 = 9.
  assert.equal(L.diasHabiles(d('2026-11-14'), d('2026-11-27'), {}), 9);
  // Entra domingo 15/11: el lunes sí cuenta → 10.
  assert.equal(L.diasHabiles(d('2026-11-15'), d('2026-11-27'), {}), 10);
  // Un festivo resta.
  assert.equal(L.diasHabiles(d('2026-11-15'), d('2026-11-27'), { [d('2026-11-16')]: true }), 9);
});

test('semana, carpeta y nombre de archivo', () => {
  assert.deepEqual(L.semana('2026-11-25'), { lunes: '2026-11-23', viernes: '2026-11-27' });
  assert.equal(L.nombreCarpeta('2026-11-23', '2026-11-27'), 'SEMANA 23 AL 27 NOV 26');
  assert.equal(L.nombreArchivo('JURIDICO', '2026-11-23', '2026-11-27'),
    'ATRASOS CASAS PREMIUM - JURÍDICO - DEL 23 AL 27 DE NOVIEMBRE 2026.xlsx');
  assert.equal(L.rangoTexto('2026-11-30', '2026-12-04'), 'DEL 30 DE NOVIEMBRE AL 04 DE DICIEMBRE 2026');
});

test('días hábiles iguales al CRM en toda la descarga', { skip: !hay && 'falta npm run fixture' }, () => {
  const filas = leer(`en_proceso_${FECHA}.json`);
  const corte = L.dia(FECHA);
  let ok = 0, mal = [];
  const vistos = new Set();
  for (const f of filas) {
    if (vistos.has(f.idProceso)) continue;
    vistos.add(f.idProceso);
    const desde = L.dia(f.fechaAvance);
    if (desde == null || f.diasHabiles == null) continue;
    if (L.diasHabiles(desde, corte, {}) === Number(f.diasHabiles)) ok++; else mal.push(f.nombreLote);
  }
  assert.equal(mal.length, 0, `distintos: ${mal.slice(0, 5).join(', ')}`);
  assert.ok(ok > 800, `solo ${ok} procesos comparados`);
});

test('misma semana que generar_atrasos.py', { skip: !hay && 'falta npm run fixture' }, () => {
  const esperado = leer('esperado.json');
  const r = L.calcularSemana([{ dia: FECHA, filas: leer(`en_proceso_${FECHA}.json`) }], leer('historiales.json'), CFG);
  assert.deepEqual(r.revisar.map((x) => x.lote).sort(), esperado.revisar);
  for (const d of L.DEPTOS) {
    const e = esperado.deptos[d], o = r.deptos[d];
    assert.deepEqual(o.lotes, e.lotes, `${d}: lotes`);
    assert.equal(o.total, e.total, `${d}: total`);
    const comoPython = o.filas.map((f) => [f.idLote, f.lote, f.proceso, f.ultimo, f.departamento, f.estatus,
      f.atraso, f.puesto, f.usuario, f.monto]);
    assert.deepEqual(comoPython, e.filas, `${d}: filas`);
  }
  assert.equal(r.conteoDistinto.length, 0);
  const rech = r.rechazos.map((x) => [x.lote, x.diasTramos, x.eventos.length]).sort();
  assert.deepEqual(rech, esperado.rechazos, 'rechazos');
  const obra = L.DEPTOS.flatMap((d) => r.deptos[d].obra).sort();
  assert.deepEqual(obra, esperado.obra, 'contrato de obra');
});

test('lotes para el Evaluador: uno por lote y área, con su contexto', { skip: !hay && 'falta npm run fixture' }, () => {
  const r = L.calcularSemana([{ dia: FECHA, filas: leer(`en_proceso_${FECHA}.json`) }], leer('historiales.json'), CFG);
  const esperados = L.DEPTOS.reduce((n, d) => n + r.deptos[d].lotes.length, 0);
  assert.equal(r.lotes.length, esperados);
  for (const x of r.lotes) {
    assert.ok(['CONTRALORÍA', 'JURÍDICO', 'ADMINISTRACIÓN', 'PROYECTOS'].includes(x.area), x.area);
    assert.ok(['Sí', 'No', '—'].includes(x.topografico));
    assert.match(x.contrato, /^(Físico|Digital|Obra|—)/);
    assert.ok(x.dias > 0 && x.idProceso && x.estatus === x.estatus.toUpperCase());
    assert.ok(x.detalle.startsWith('Lleva en ' + x.estatus) && x.detalle.includes(': ' + x.dias + ' día(s) de atraso.'), x.detalle);
  }
  // Los que rebotaron llevan el resumen y los movimientos; los demás, guion.
  const reboto = new Set(r.rechazos.filter((x) => !x.sinHistorial).map((x) => x.lote));
  for (const x of r.lotes) {
    if (reboto.has(x.lote)) assert.match(x.rebotes, /^\d+ · CRM \d+ d \/ tramos \d+ d$/);
    else assert.equal(x.rebotes, '—');
  }
  // Jurídico y Contraloría traen el ejecutivo del lote (o vacío si el CRM dice SIN ESPECIFICAR).
  assert.ok(r.lotes.filter((x) => x.area === 'JURÍDICO').every((x) => x.ejecutivo !== 'SIN ESPECIFICAR'));
});

test('estatus 10 no se multa', () => {
  assert.equal(CFG.tiempos['10'].area, '');
});

test('contrato de inicio de obra: 3 días y solo el DIRECTOR', () => {
  const fila = { idProceso: 1, idLote: 9, idCliente: 7, nombreLote: 'X-001', noPaso: 5,
                 nombreProceso: 'Generación de contratos', diasHabiles: 5, fechaAvance: '2026-11-20',
                 responsableJuridico: 'ALGUIEN' };
  const hist = { '1': [
    { idHistorial: 1, fechaMovimiento: '2026-11-20 10:00:00', procesoAnterior: 'Revisión de expediente y corrida financiera',
      procesoNuevo: 'Generación de contratos', tipoMovimiento: '0', comentario: 'Contrato de obra, físico // sede: CDMX',
      nombreUsuario: 'Alguien (Contraloría)' }] };
  const r = L.calcularSemana([{ dia: '2026-11-27', filas: [fila] }], hist, CFG);
  assert.deepEqual(r.deptos.JURIDICO.obra, ['X-001']);
  assert.deepEqual(r.deptos.JURIDICO.filas.map((f) => [f.puesto, f.atraso, f.monto]), [['DIRECTOR', 2, 200]]);
  // Sin el comentario es un contrato normal: 2 días, DA y ejecutivo.
  hist['1'][0].comentario = 'Sin porcentajes de inicio y entrega de obra. // *Contrato digital*';
  const n = L.calcularSemana([{ dia: '2026-11-27', filas: [fila] }], hist, CFG);
  assert.deepEqual(n.deptos.JURIDICO.filas.map((f) => [f.puesto, f.atraso]), [['DIRECTOR', 3], ['EJECUTIVO', 3]]);
  assert.equal(n.rechazos.length, 0);
});

test('lotes excluidos: fuera del Excel, del seguimiento y sin pedir historial', () => {
  const fila = { idProceso: 3, idLote: 5, idCliente: 4, nombreLote: 'CPPYUC-SARH-005', noPaso: 4,
                 nombreProceso: 'Revisión de expediente y corrida financiera', diasHabiles: 9, fechaAvance: '2026-05-05' };
  const otra = Object.assign({}, fila, { idProceso: 4, nombreLote: 'CPPYUC-MIRH-074' });
  const desc = [{ dia: '2026-11-27', filas: [fila, otra] }];
  const base = L.calcularSemana(desc, {}, CFG);
  assert.deepEqual(base.deptos.CONTRALORIA.lotes, ['CPPYUC-MIRH-074', 'CPPYUC-SARH-005']);
  const cfg = (ex) => Object.assign({}, CFG, { excluidos: ex });
  // por lote (sin estatus ni fechas): sale de todo
  let r = L.calcularSemana(desc, {}, cfg([{ lote: 'cppyuc-sarh-005', motivo: 'Detenido por jurídico' }]));
  assert.deepEqual(r.deptos.CONTRALORIA.lotes, ['CPPYUC-MIRH-074']);
  assert.deepEqual(r.lotes.map((l) => l.lote), ['CPPYUC-MIRH-074']);
  assert.deepEqual(r.excluidos, [{ lote: 'CPPYUC-SARH-005', proceso: fila.nombreProceso, motivo: 'Detenido por jurídico' }]);
  // con estatus: solo ese estatus
  r = L.calcularSemana(desc, {}, cfg([{ lote: 'CPPYUC-SARH-005', estatus: 'GENERACION DE CONTRATOS' }]));
  assert.deepEqual(r.deptos.CONTRALORIA.lotes, ['CPPYUC-MIRH-074', 'CPPYUC-SARH-005']);
  r = L.calcularSemana(desc, {}, cfg([{ lote: 'CPPYUC-SARH-005', estatus: 'REVISION DE EXPEDIENTE' }]));
  assert.deepEqual(r.deptos.CONTRALORIA.lotes, ['CPPYUC-MIRH-074']);
  // fuera de la vigencia: vuelve a salir
  r = L.calcularSemana(desc, {}, cfg([{ lote: 'CPPYUC-SARH-005', hasta: '2026-11-20' }]));
  assert.deepEqual(r.deptos.CONTRALORIA.lotes, ['CPPYUC-MIRH-074', 'CPPYUC-SARH-005']);
  r = L.calcularSemana(desc, {}, cfg([{ lote: 'CPPYUC-SARH-005', desde: '2026-12-01' }]));
  assert.equal(r.excluidos.length, 0);
  // no se le pide historial al CRM
  const pedir = L.necesitanHistorial(L.detectar(desc, CFG), cfg([{ lote: 'CPPYUC-SARH-005' }]));
  assert.deepEqual(pedir.map((a) => a.lote), ['CPPYUC-MIRH-074']);
});

test('rechazos: un lote que regresa sale en REVISAR con sus tramos', () => {
  const fila = { idProceso: 2, idLote: 8, idCliente: 6, nombreLote: 'Y-002', noPaso: 4,
                 nombreProceso: 'Revisión de expediente y corrida financiera', diasHabiles: 4, fechaAvance: '2026-11-23' };
  const h = (id, f, a, n, t) => ({ idHistorial: id, fechaMovimiento: f, procesoAnterior: a, procesoNuevo: n,
                                   tipoMovimiento: t, nombreUsuario: 'X (Contraloría)' });
  const E3 = 'Integración de expediente y orden de compra final', E4 = fila.nombreProceso;
  const hist = { '2': [h(1, '2026-11-16 10:00:00', E3, E4, '0'), h(2, '2026-11-18 10:00:00', E4, E3, '1'),
                       h(3, '2026-11-23 10:00:00', E3, E4, '2')] };
  const r = L.calcularSemana([{ dia: '2026-11-27', filas: [fila] }], hist, CFG);
  assert.equal(r.rechazos.length, 1);
  assert.equal(r.rechazos[0].diasTramos, 2 + 4);
  assert.equal(r.rechazos[0].eventos.length, 3);
  assert.deepEqual(r.deptos.CONTRALORIA.lotes, ['Y-002']);           // sigue en el Excel con el conteo del CRM
  // Sin historial: también sale, marcado.
  const s = L.calcularSemana([{ dia: '2026-11-27', filas: [fila] }], {}, CFG);
  assert.equal(s.rechazos[0].sinHistorial, true);
});

test('timeline: tramos del CRM con rebote y días hábiles de cada estancia', () => {
  const h = [
    { idHistorial: 1, fechaMovimiento: '2026-11-16 10:00:00', procesoAnterior: 'Generación de contratos', procesoNuevo: 'Validación de contrato', tipoMovimiento: '0', nombreUsuario: 'A (Jurídico)', comentario: 'Se avanza' },
    { idHistorial: 2, fechaMovimiento: '2026-11-18 12:00:00', procesoAnterior: 'Validación de contrato', procesoNuevo: 'Generación de contratos', tipoMovimiento: '1', nombreUsuario: 'B (Contraloría)', comentario: 'Falta cláusula' },
    { idHistorial: 2, fechaMovimiento: '2026-11-18 12:00:00', procesoAnterior: 'Validación de contrato', procesoNuevo: 'Generación de contratos', tipoMovimiento: '1' },
    { idHistorial: 3, fechaMovimiento: '2026-11-19 09:00:00', procesoAnterior: 'Generación de contratos', procesoNuevo: 'Validación de contrato', tipoMovimiento: '2', nombreUsuario: 'A (Jurídico)', comentario: 'Corregido' },
    { idHistorial: 4, fechaMovimiento: '2026-11-20 09:00:00', procesoAnterior: 'Validación de contrato', procesoNuevo: 'Validación de contrato', tipoMovimiento: '0' }
  ];
  const t = L.tramosCrm(h, {}, L.dia('2026-11-24'));
  assert.equal(t.length, 4, 'sin repetir el idHistorial 2');
  assert.deepEqual(t.map((m) => m.tipo), ['Avance', 'Rechazo', 'Corrección', 'Avance']);
  assert.equal(t[3].cambio, false, '8 → 8 no es cambio de estatus');
  assert.equal(t[0].dias, 2);              // 16 → 18: martes y miércoles
  assert.equal(t[1].dias, 1);              // 18 → 19
  assert.equal(t[2].dias, 3);              // 19 → 24 (hoy): 20, 23, 24
  assert.equal(t[2].actual, true);
});

test('recorrido por estatus: un renglón por cambio, con número y días; el último «sigue»', () => {
  const h = [
    { idHistorial: 1, fechaMovimiento: '2026-11-16 10:00:00', procesoAnterior: 'Generación de contratos', procesoNuevo: 'Validación de contrato', tipoMovimiento: '0' },
    { idHistorial: 2, fechaMovimiento: '2026-11-18 12:00:00', procesoAnterior: 'Validación de contrato', procesoNuevo: 'Generación de contratos', tipoMovimiento: '1' },
    { idHistorial: 3, fechaMovimiento: '2026-11-19 09:00:00', procesoAnterior: 'Generación de contratos', procesoNuevo: 'Validación de contrato', tipoMovimiento: '2' },
    { idHistorial: 4, fechaMovimiento: '2026-11-20 09:00:00', procesoAnterior: 'Validación de contrato', procesoNuevo: 'Validación de contrato', tipoMovimiento: '0' }
  ];
  const n = L.numerosEstatus([{ filas: [{ noPaso: '8', nombreProceso: 'Validación de contrato' }] }], CFG);
  assert.equal(n['VALIDACION DE CONTRATO'], 8);
  assert.equal(n['GENERACION DE CONTRATOS'], 5, 'de la configuración');
  assert.deepEqual(L.recorrido(h, {}, L.dia('2026-11-24'), n).split('\n'), [
    '16/11/2026 10:00 · Avance · 5 GENERACION DE CONTRATOS → 8 VALIDACION DE CONTRATO · 2 d',
    '18/11/2026 12:00 · Rechazo · 8 VALIDACION DE CONTRATO → 5 GENERACION DE CONTRATOS · 1 d',
    '19/11/2026 09:00 · Corrección · 5 GENERACION DE CONTRATOS → 8 VALIDACION DE CONTRATO · sigue · 3 d'
  ]);
  assert.equal(L.recorrido([], {}, 1, n), '');
});

test('estatus 2 simultáneo: solo Proyectos, desde la entrada (5 días; 10 con topográfico)', { skip: !hay && 'falta npm run fixture' }, () => {
  const base = leer(`en_proceso_${FECHA}.json`).find((f) => String(f.noPaso) === '2');
  assert.ok(base, 'el fixture no trae lotes en estatus 2');
  const lote = (id, dias, topo) => Object.assign({}, base, { idProceso: id, nombreLote: 'PRUEBA-E2H-' + id,
    diasHabiles: dias, topografico: topo });
  const filas = [lote('901', 7, '2'), lote('902', 7, '1'), lote('903', 4, '2')];
  const r = L.calcularSemana([{ dia: FECHA, filas }], {}, CFG);
  assert.deepEqual(r.deptos.PROYECTOS.lotes, ['PRUEBA-E2H-901']);       // 7 − 5 = 2 días; con topográfico (10) no
  assert.deepEqual(r.deptos.ADMINISTRACION.lotes, []);                  // Administración no se reporta en el 2
  assert.deepEqual(r.revisar, []);                                      // ya no hace falta el historial
});

test('control del conteo: compara con el CRM del mismo día (un lote que se mueve a media semana no es alarma)', () => {
  const paso = Object.keys(CFG.tiempos).find((p) => CFG.tiempos[p].area && CFG.tiempos[p].dias >= 1);
  const lim = CFG.tiempos[paso].dias;
  const fila = (fecha, dias) => ({ idProceso: 1, idLote: 9, idCliente: 9, nombreLote: 'TEST-XXX-001', noPaso: paso,
                                   nombreProceso: 'X', diasHabiles: dias, fechaAvance: fecha + 'T10:00:00' });
  const lunes = L.dia('2026-11-30'), martes = L.dia('2026-12-01');
  const entrada1 = L.texto(lunes - 7 - lim - 3);                          // un buen rato en el estatus
  const d1 = L.diasHabiles(L.dia(entrada1), lunes, {});
  const entrada2 = L.texto(lunes - 3 - lim);                               // el martes ya trae otra fecha de avance
  const d2 = L.diasHabiles(L.dia(entrada2), martes, {});
  assert.ok(d1 - lim > d2 - lim && d2 - lim > 0, 'el caso: atraso menor pero todavía atrasado');
  const r = L.calcularSemana([{ dia: '2026-11-30', filas: [fila(entrada1, d1)] }, { dia: '2026-12-01', filas: [fila(entrada2, d2)] }],
                             {}, Object.assign({}, CFG, { festivos: [] }));
  assert.equal(r.conteoDistinto.length, 0);
});

test('«Hoy en el CRM»: sigue, avanzó o ya no está en proceso', () => {
  const fila = { nombreProceso: 'Validación de contrato', diasHabiles: 9, fechaAvance: '2026-11-18 10:00:00' };
  assert.equal(L.hoyEnCrm('VALIDACION DE CONTRATO', fila, '2026-12-07'), 'Sigue igual: ya lleva 9 días hábiles (al 07/12)');
  assert.equal(L.hoyEnCrm('ELABORACION DE CONTRATO', fila, '2026-12-07'), 'Ya avanzó: ahora está en VALIDACION DE CONTRATO desde el 18/11 (al 07/12)');
  assert.equal(L.hoyEnCrm('VALIDACION DE CONTRATO', null, '2026-12-07'), 'Ya terminó: ya no aparece en proceso (al 07/12)');
  assert.equal(L.hoyEnCrm('ELABORACION DE CONTRATO', Object.assign({ noPaso: '8' }, fila), '2026-12-07'),
               'Ya avanzó: ahora está en 8 · VALIDACION DE CONTRATO desde el 18/11 (al 07/12)');
});

test('cancelación a medias: se reconoce el comentario y la fecha sale del último en el historial', () => {
  assert.equal(L.esCancelacion('Cancelación de proceso  por ALGUIEN'), true);
  assert.equal(L.esCancelacion('  cancelacion de proceso'), true);
  assert.equal(L.esCancelacion('Se avanza tramite'), false);
  assert.equal(L.esCancelacion(null), false);
  const h = [
    { fechaMovimiento: '2026-09-23 11:14:39.000', comentario: 'Cancelación de proceso  por X' },
    { fechaMovimiento: '2026-11-10 10:30:07.000', comentario: 'Sello por X' },
    { fechaMovimiento: '2026-11-10 14:42:31.000', comentario: 'Cancelación de proceso  por X' },
  ];
  assert.equal(L.fechaCancelacion(h), '2026-11-10');
  assert.equal(L.fechaCancelacion([]), '');
});
