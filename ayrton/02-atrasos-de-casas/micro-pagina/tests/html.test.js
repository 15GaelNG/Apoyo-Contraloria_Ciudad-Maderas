/**
 * Apps Script borra en los archivos .html lo que sigue a dos diagonales y lo que hay entre diagonal-asterisco y
 * asterisco-diagonal, aunque esté dentro de un string. Y evalúa como código cualquier signo de scriptlet en Index.
 * Esta prueba cuida que ningún .html de src/html traiga eso donde rompe (dentro de <script> o <style>).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const DIRS = [path.join(__dirname, '..', 'src', 'html'), path.join(__dirname, '..', 'borradores', 'src')];

for (const [DIR, nombre] of DIRS.flatMap((d) => fs.readdirSync(d).filter((n) => n.endsWith('.html')).map((n) => [d, n]))) {
  test(`${nombre}: nada que Apps Script rompa`, () => {
    const texto = fs.readFileSync(path.join(DIR, nombre), 'utf8');
    const bloques = [...texto.matchAll(/<(script|style)\b[^>]*>([\s\S]*?)<\/\1>/g)].map((m) => m[2]);
    bloques.forEach((b, i) => {
      assert.ok(!b.includes('//'), `bloque ${i + 1}: trae dos diagonales`);
      assert.ok(!b.includes('/*'), `bloque ${i + 1}: trae diagonal-asterisco`);
    });
    const scriptlets = texto.match(/<\?[\s\S]*?\?>/g) || [];
    if (nombre === 'Index.html') {
      scriptlets.forEach((s) => assert.match(s, /^<\?!= include\('html\/[\w-]+'\) \?>$/, `scriptlet raro: ${s}`));
    } else if (nombre === 'Dialogo.html') {
      scriptlets.forEach((x) => assert.equal(x, '<?= JSON.stringify(vista) ?>', 'scriptlet raro: ' + x));
    } else {
      assert.equal(scriptlets.length, 0, 'solo Index.html (y Dialogo.html del menú) pueden tener scriptlets');
    }
  });
}
