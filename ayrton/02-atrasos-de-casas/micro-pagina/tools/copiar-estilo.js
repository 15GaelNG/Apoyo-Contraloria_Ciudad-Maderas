/**
 * Copia el estilo de la Bitácora Upgrade a la micro página, para que los sistemas de Contraloría se vean iguales.
 *   node tools/copiar-estilo.js
 * Escribe src/html/estilos-base.html (app.css completo, con la vista «viaje» de la barra de progreso del reporte de
 * Bere) y src/html/iconos.html (Lucide).
 * Revisa lo que Apps Script rompe en archivos .html: `//` en código, `<?` y `?>` (ver CLAUDE.md).
 */
const fs = require('node:fs');
const path = require('node:path');

const ORIGEN = path.resolve(__dirname, '../../../DISPERSION DE COMISIONES UPGRADE/motor/src/bitacora/app/estatico');
const DESTINO = path.resolve(__dirname, '../src/html');

const css = fs.readFileSync(path.join(ORIGEN, 'app.css'), 'utf8');
const base = css
  .replace(/\/\*[\s\S]*?\*\//g, '')          // sin comentarios: Apps Script los borra igual, y así no hay sorpresas
  .replace(/\n{3,}/g, '\n\n');
const iconos = fs.readFileSync(path.join(ORIGEN, 'vendor/icons.js'), 'utf8').replace(/^\/\*.*\*\/\s*/, '');

for (const [nombre, texto] of [['css', base], ['iconos', iconos]]) {
  if (/\/\/|<\?|\?>/.test(texto)) throw new Error(`${nombre}: trae // o <? ?>; Apps Script lo rompería`);
}

fs.writeFileSync(path.join(DESTINO, 'estilos-base.html'),
  '<!-- Generado por tools/copiar-estilo.js desde la Bitácora Upgrade (app.css). No editar a mano. -->\n' +
  '<style>\n' + base.trim() + '\n</style>\n');
fs.writeFileSync(path.join(DESTINO, 'iconos.html'),
  '<!-- Generado por tools/copiar-estilo.js: íconos Lucide v0.460.0 (ISC), los mismos de la Bitácora Upgrade. -->\n' +
  '<script>\n' + iconos.trim() + '\n</script>\n');
console.log('Estilo copiado de la Bitácora Upgrade →', DESTINO);
