/** El borrador del correo de notificación: el machote de Silvia con la tabla de lotes, puestos y montos (versión 1). */
const test = require('node:test');
const assert = require('node:assert/strict');
const B = require('../borradores/src/Codigo.gs');

const LOTES = [
  { l: 'CPPYUC-SARH-005', e: 'VALIDACION DE CONTRATO', d: '2026-11-03', n: 147,
    p: [['DIRECTOR', 'MARIELA', 14700], ['EJECUTIVO', '(por confirmar)', 88200]] },
  { l: 'CMCROO-CIDH-081', e: 'VALIDACION DE CONTRATO', d: '2026-11-10', n: 12, p: [['DIRECTOR', 'MARIELA', 1200], ['COORDINADOR', 'GABRIELA', null]] },
  { l: 'CPPYUC-SARH-005', p: [] }
];

test('borrador: tabla por lote con sus puestos, subtotales y total general', () => {
  const c = B.armarCorreo({ area: 'Contraloría', asunto: 'ATRASOS CASAS PREMIUM | CONTRALORIA | DEL 23 AL 27 DE NOVIEMBRE 2026', lotes: LOTES });
  assert.equal(c.lotes, 2, 'sin repetir lotes');
  assert.equal(c.total, 104100);
  assert.match(c.html, /CONTRALORÍA · 2 lote\(s\)/);
  assert.match(c.html, /<b>147 día\(s\) de atraso<\/b>/);
  assert.match(c.html, /desde 03\/11\/2026/);
  assert.match(c.html, /\$102,900\.00/);
  assert.match(c.html, /Sin tarifa/);
  assert.match(c.html, /Total general<\/td><td[^>]*>\$104,100\.00/);
  assert.match(c.html, /<b>en las próximas 48 horas<\/b>/);
  assert.match(c.texto, /Total general: \$104,100\.00/);
});

test('borrador: escapa lo que no es texto y acepta la lista vieja de lotes', () => {
  const c = B.armarCorreo({ area: 'X', asunto: 'A', lotes: ['<b>MAL</b>'] });
  assert.ok(!c.html.includes('<b>MAL</b>'));
  assert.equal(c.lotes, 1);
});

test('borrador: si ya se cobró una parte, dice el total y cuántos se cobran ahora', () => {
  const c = B.armarCorreo({ area: 'Contraloría', asunto: 'A', lotes: [
    { l: 'S-005', e: 'VALIDACION DE CONTRATO', d: '2026-05-05', n: 150, c: 3, p: [['DIRECTOR', 'X', 300]] },
    { l: 'T-006', e: 'VALIDACION DE CONTRATO', d: '2026-12-03', n: 2, c: 2, p: [['DIRECTOR', 'X', 200]] }] });
  assert.match(c.html, /150 día\(s\) de atraso; se cobran 3 \(147 ya se cobraron en reportes anteriores\)/);
  assert.doesNotMatch(c.html, /2 día\(s\) de atraso; se cobran/);
  assert.equal(c.total, 500);
});
