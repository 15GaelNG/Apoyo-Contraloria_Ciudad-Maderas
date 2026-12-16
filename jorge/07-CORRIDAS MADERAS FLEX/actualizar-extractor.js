const fs=require('fs'),path=require('path');
const dir=process.argv[2];
const src=fs.readFileSync(path.join(dir,'extractor-flex.js'),'utf8').split('\n').filter(l=>!/^\s*\/\//.test(l)).join('\n');
const href='javascript:'+encodeURIComponent(src).replace(/'/g,'%27');
const html=`<!doctype html>
<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Instalar extractor Flex</title>
<style>
:root{--bg:#f6f7f9;--card:#fff;--tx:#1d2330;--mu:#5b6473;--ac:#1f6f5c;--bd:#dde1e7}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--bg:#14171c;--card:#1d2128;--tx:#e6e9ee;--mu:#9aa3b2;--ac:#4fb39a;--bd:#2c323c}}
:root[data-theme="dark"]{--bg:#14171c;--card:#1d2128;--tx:#e6e9ee;--mu:#9aa3b2;--ac:#4fb39a;--bd:#2c323c}
body{margin:0;background:var(--bg);color:var(--tx);font:15px/1.55 system-ui,Segoe UI,sans-serif}
main{max-width:720px;margin:0 auto;padding:24px 16px}
.card{background:var(--card);border:1px solid var(--bd);border-radius:10px;padding:18px 20px;margin-bottom:14px}
h1{font-size:21px;margin:0 0 6px} h2{font-size:16px;margin:0 0 8px} p,li{color:var(--tx)} .mu{color:var(--mu)}
.bm{display:inline-block;background:var(--ac);color:#fff;text-decoration:none;font-weight:600;padding:10px 18px;border-radius:8px;cursor:grab}
ol{padding-left:20px} li{margin:4px 0} code{background:var(--bg);padding:1px 5px;border-radius:4px}
</style></head><body><main>
<h1>Extractor de casos de Maderas Flex</h1>
<p class="mu">Un botón para tu barra de favoritos. Dentro de Flex lee el caso con tu sesión y descarga un archivo .json para el validador. Solo consulta: no guarda, no avanza, no aprueba nada.</p>
<div class="card"><h2>1 · Instalar (una sola vez)</h2>
<ol><li>Muestra la barra de favoritos: <code>Ctrl + Shift + B</code>.</li>
<li>Arrastra este botón a la barra: &nbsp; <a class="bm" href="${href}" onclick="alert('Arrástralo a la barra de favoritos; no le des clic aquí.');return false;">Extraer caso Flex</a></li></ol></div>
<div class="card"><h2>2 · Usar en cada caso</h2>
<ol><li>Entra a Maderas Flex con tu usuario.</li>
<li>Da clic en <b>Extraer caso Flex</b> en la barra de favoritos.</li>
<li>Escribe el folio (MF-2026-…), el lote (CMCQRO-SAUH-037) o el número de caso.</li>
<li>Se descarga <code>Flex_&lt;lote&gt;_&lt;folio&gt;.json</code>. Si aceptas, también la INE y el contrato del titular, y el contrato que esté en <b>Ver detalles → MADERAS FLEX → Documentos del expediente</b>. Si el navegador no deja descargar ese contrato directo, se abre en otra pestaña para guardarlo.</li>
<li>En el validador, carga el .json en <b>Datos del caso de Flex</b>.</li></ol>
<p class="mu">Si Chrome pregunta si permites descargar varios archivos, acepta para maderasflex.gphsis.com.</p></div>
</main></body></html>`;
fs.writeFileSync(path.join(dir,'Instalar extractor.html'),html);
console.log('href length',href.length);
