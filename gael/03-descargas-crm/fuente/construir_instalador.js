// Arma "Instalar Descargas CRM (v6 - CRM nuevo).html" a partir de descargas_crm_v6.js
// Uso: node construir_instalador.js
const fs = require('fs'), path = require('path');
const src = fs.readFileSync(path.join(__dirname, 'descargas_crm_v6.js'), 'utf8');
const codigo = src.replace(/^\/\*[\s\S]*?\*\/\s*/, '').trim();
const href = 'javascript:' + encodeURIComponent(codigo);
const attr = href.replace(/&/g, '&amp;').replace(/"/g, '&quot;');
const html = `<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>Instalar "Descargas CRM" v6 – CRM Terrenos nuevo</title>
<style>
  body{font-family:Segoe UI,Arial,sans-serif;background:#f3f5f8;color:#222;margin:0;padding:30px}
  .caja{max-width:860px;margin:0 auto;background:#fff;border-radius:14px;box-shadow:0 4px 20px rgba(0,0,0,.08);padding:30px 36px}
  h1{color:#0b3d6e;margin-top:0;font-size:26px}
  h2{color:#0b3d6e;font-size:19px;margin-top:30px;border-bottom:2px solid #e3e8ef;padding-bottom:6px}
  .boton{display:inline-block;background:#1a7f37;color:#fff;font-size:18px;font-weight:700;padding:14px 26px;border-radius:10px;text-decoration:none;cursor:grab;margin:10px 0}
  .paso{display:flex;gap:14px;margin:12px 0;align-items:flex-start}
  .num{flex:0 0 32px;height:32px;border-radius:50%;background:#0b3d6e;color:#fff;font-weight:700;display:flex;align-items:center;justify-content:center;font-size:16px}
  .nota{background:#fff8e1;border-left:4px solid #f0b400;padding:10px 14px;border-radius:6px;font-size:14px;margin:10px 0}
  kbd{background:#eee;border:1px solid #ccc;border-radius:4px;padding:1px 6px;font-size:13px}
  table{border-collapse:collapse;width:100%;font-size:14px}td,th{border:1px solid #e3e8ef;padding:8px 10px;vertical-align:top;text-align:left}th{background:#f3f6fa}
  td:first-child{font-weight:600;width:36%}
  button{font-size:14px;padding:8px 14px;border-radius:8px;border:1px solid #0b3d6e;background:#fff;color:#0b3d6e;cursor:pointer}
</style>
</head>
<body>
<div class="caja">
  <h1>⬇ Descargas CRM <span style="font-size:14px;color:#888">versión 6 · CRM Terrenos nuevo (diciembre 2026)</span></h1>
  <p>Un solo botón para bajar en Excel el historial de comisiones y las bases de los Controles del <b>CRM Terrenos nuevo</b> (<i>crmterrenos.gphsis.com</i>). Al darle clic aparece un menú:</p>
  <table>
    <tr><th>Módulo</th><th>Qué baja</th></tr>
    <tr><td>Comisiones › Historial (General y Canceladas)</td><td>Lo mismo que <i>Contraloría › Historial</i> del CRM, pero eligiendo <b>varios años</b>, <b>varios desarrollos</b> (o todos), los productos (Comercialización, Upgrade, Casas, Protección, Memorial, OOAM) y un rango de meses. Todo junta en <b>un solo Excel</b> (hojas Historial y Resumen).</td></tr>
    <tr><td>Comisiones › Base para Reporte de Comisiones</td><td>Para el <b>Sistema Reporte de Comisiones</b> (paso 3. Cotejar con CRM). Activos y Canceladas de todos los productos, un Excel por año con el mismo formato de siempre (<i>BASE_REPORTE_COMISIONES_&lt;año&gt;_&lt;fecha&gt;.xlsx</i>).</td></tr>
    <tr><td>Comisiones › Bases para Controles</td><td>Para <b>Controles por desarrollo</b> (equipo de Comisiones) y el <b>Master General de Controles</b>. Baja Activas, Liquidadas y Canceladas (esquema histórico y vigente juntos) y Lotes contratados: un Excel por base con las mismas columnas que antes, listos para el paso «Descargas del CRM». Tarda de 5 a 10 minutos.</td></tr>
  </table>

  <h2>Parte 1 · Instalarlo (solo una vez)</h2>
  <div class="nota"><b>¿Ya tenías un favorito "Descargas CRM"?</b> Ese era del CRM viejo. Bórralo (clic derecho → <b>Eliminar</b>) e instala este.</div>
  <div class="paso"><div class="num">1</div><div>En Chrome, muestra la barra de favoritos con <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>B</kbd> (si ya la ves, sáltate este paso).</div></div>
  <div class="paso"><div class="num">2</div><div>Arrastra este botón verde con el mouse y suéltalo en la barra de favoritos:<br>
    <a class="boton" href="${attr}">⬇ Descargas CRM</a></div></div>
  <div class="nota"><b>¿No se deja arrastrar?</b> Presiona <button id="copiar">Copiar código</button>, luego clic derecho en la barra de favoritos → <b>Agregar página…</b> → Nombre: <i>Descargas CRM</i> → en <b>URL</b> pega con <kbd>Ctrl</kbd> + <kbd>V</kbd> → <b>Guardar</b>.</div>

  <h2>Parte 2 · Descargar</h2>
  <div class="paso"><div class="num">1</div><div>Entra a <b>https://crmterrenos.gphsis.com</b> e inicia sesión con tu usuario de Contraloría. Puedes estar en cualquier página del CRM.</div></div>
  <div class="paso"><div class="num">2</div><div>Da clic en el favorito <b>"⬇ Descargas CRM"</b> y elige el módulo.</div></div>
  <div class="paso"><div class="num">3</div><div><b>Historial:</b> marca General, Canceladas o ambos; los años; el rango de meses; los productos; y deja <b>Todos los desarrollos</b> o quítale la palomita para buscar y marcar solo los que necesitas.</div></div>
  <div class="paso"><div class="num">4</div><div><b>Base para Reporte de Comisiones:</b> deja marcados el año actual y los 2 anteriores (vienen así); se descarga un Excel por año, unos 10 minutos cada uno.</div></div>
  <div class="paso"><div class="num">5</div><div><b>Bases para Controles:</b> deja marcadas las 4 bases; las fechas de Lotes contratados ya vienen puestas (6 meses antes del mes pasado hasta hoy). Si Chrome pregunta si permites descargar varios archivos, elige <b>Permitir</b>.</div></div>
  <div class="paso"><div class="num">6</div><div>Presiona <b>Descargar</b> y espera a que diga <b>✅ ¡Listo!</b>. El Excel queda en tu carpeta de <b>Descargas</b>. Un año completo de todo el CRM tarda entre 5 y 10 minutos; un mes o unos cuantos desarrollos, menos de 1 minuto.</div></div>

  <h2>Si algo sale mal</h2>
  <table>
    <tr><td>"Este favorito funciona en el CRM Terrenos nuevo"</td><td>Diste clic en otra página. Abre crmterrenos.gphsis.com y vuelve a dar clic.</td></tr>
    <tr><td>"Tu sesión del CRM se cerró"</td><td>Vuelve a iniciar sesión y repite la descarga.</td></tr>
    <tr><td>"consultas fallaron"</td><td>El Excel sí se baja. En la hoja <b>"Errores"</b> viene qué consulta faltó; repite la descarga más tarde.</td></tr>
    <tr><td>"el CRM no regresó registros"</td><td>No hay pagos con esos filtros, o tu usuario no tiene permiso de Contraloría › Historial.</td></tr>
    <tr><td>No pasa nada al dar clic</td><td>Recarga la página con <kbd>F5</kbd> y vuelve a dar clic en el favorito.</td></tr>
  </table>
  <p style="font-size:13px;color:#777;margin-top:18px">Solo lee información con la sesión de quien lo usa; no modifica nada en el CRM. Fuente: descargas_crm_v6.js</p>
</div>
<script>
document.getElementById('copiar').onclick=function(){
  var cod=document.querySelector('.boton').getAttribute('href');
  navigator.clipboard.writeText(cod).then(function(){alert('Código copiado. Ahora pégalo en la URL del favorito.');},
    function(){prompt('Copia este código con Ctrl + C:',cod);});
};
</script>
</body>
</html>
`;
const salida = path.join(__dirname, '..', 'Instalar Descargas CRM (v6 - CRM nuevo).html');
fs.writeFileSync(salida, html, 'utf8');
console.log('OK', salida, 'favorito:', href.length, 'caracteres');
