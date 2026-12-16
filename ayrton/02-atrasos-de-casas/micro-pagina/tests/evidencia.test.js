/** Evidencia de las justificaciones (08/12/2026): lo puro de src/atrasos/Evidencia.gs. */
const test = require('node:test');
const assert = require('node:assert/strict');
const E = require('../src/atrasos/Evidencia.gs');

test('evidencia: parámetros de la liga', () => {
  assert.deepEqual(E.parametros({ s: '2026-11-30', l: 'cmcroo-pech-042', e: 'Validacion de contrato' }),
                   { semana: '2026-11-30', lote: 'CMCROO-PECH-042', estatus: 'VALIDACION DE CONTRATO' });
  assert.equal(E.parametros({ s: '30/11/2026', l: 'X' }), null);
  assert.equal(E.parametros({ s: '2026-11-30' }), null);
  assert.equal(E.parametros(null), null);
});

test('evidencia: nombres de archivo seguros', () => {
  assert.equal(E.nombreSeguro('correo: área/jurídico?.pdf'), 'correo_ área_jurídico_.pdf');
  assert.equal(E.nombreSeguro(''), 'evidencia');
  assert.equal(E.nombreSeguro('...'), 'evidencia');
  const largo = E.nombreSeguro('a'.repeat(200) + '.jpeg');
  assert.equal(largo.length, 120);
  assert.ok(largo.endsWith('.jpeg'));
});

test('evidencia: validación de lo que se sube', () => {
  assert.match(E.validar([]), /ningún archivo/);
  assert.match(E.validar([{ nombre: 'x.pdf', datos: '' }]), /vacío/);
  assert.match(E.validar([{ nombre: 'x.pdf', datos: 'A'.repeat(21 * 1048576) }]), /máximo es 15 MB/);
  assert.match(E.validar(Array.from({ length: 21 }, () => ({ nombre: 'x', datos: 'AA' }))), /20 archivos/);
  assert.equal(E.validar([{ nombre: 'x.png', tipo: 'image/png', datos: 'iVBORw0KGgo=' }]), '');
});
