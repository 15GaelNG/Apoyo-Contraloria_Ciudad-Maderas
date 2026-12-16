/**
 * «Borradores»: crea en el Gmail de QUIEN LE DA CLIC el correo de notificación de atrasos, idéntico al machote de
 * Silvia (captura 16 del levantamiento / video 8:23), solo como BORRADOR y sin destinatarios. El detalle (lote, puesto,
 * responsable, monto) va siempre en el cuerpo; el Excel del área se adjunta solo si se pide (excelId).
 *
 * Es un proyecto aparte porque la micro página corre con la cuenta auxiliar6datos (sus borradores quedarían en ese
 * Gmail); este corre como el usuario (executeAs USER_ACCESSING). Lo llama la micro página (Real y Pruebas) con
 * ?d=<JSON en base64 web-safe>: { area, asunto, lotes: [{ l, e, d, n, p }], excelId (opcional) }.
 */
var Borradores = (function () {
  var NAVY = '#17375E', AZUL = '#DCE6F1', TXT = 'font-family:Arial,Helvetica,sans-serif;font-size:13px;color:#222;';

  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function dinero(n) {
    var s = Math.round(Number(n) * 100) / 100, partes = s.toFixed(2).split('.');
    return '$' + partes[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '.' + partes[1];
  }
  function fecha(iso) { var s = String(iso || ''); return /^\d{4}-\d\d-\d\d/.test(s) ? s.slice(8, 10) + '/' + s.slice(5, 7) + '/' + s.slice(0, 4) : s; }

  /**
   * El correo del machote, con el detalle en el cuerpo (el Excel adjunto es opcional): por cada lote, una
   * franja con estatus, desde cuándo y días de atraso, y debajo cada puesto con su responsable y monto (versión 1).
   * d.lotes = [{ l: lote, e: estatus, d: 'AAAA-MM-DD', n: días de atraso | 'Incidencia', c: días a cobrar (opcional),
   *             p: [[PUESTO, nombre, monto|null]] }].
   * Función pura (se prueba en Node). Devuelve { asunto, html, texto, lotes, total }.
   */
  function armarCorreo(d) {
    var area = String(d.area || '').trim().toUpperCase();
    var vistos = {}, lotes = [];
    (d.lotes || []).forEach(function (x) {
      if (typeof x === 'string') x = { l: x, p: [] };
      var k = String(x.l || '').trim();
      if (!k || vistos[k]) return;
      vistos[k] = true; lotes.push(x);
    });
    var c = 'padding:4px 8px;font-family:Arial,Helvetica,sans-serif;font-size:12px;color:#222;';
    var th = function (t, der) { return '<td style="' + c + 'background:' + NAVY + ';color:#fff;font-weight:bold' + (der ? ';text-align:right' : '') + '">' + t + '</td>'; };
    var total = 0, filas = '', texto = [];
    lotes.forEach(function (x) {
      var personas = x.p || [], sub = 0, faltan = false;
      personas.forEach(function (p) { if (typeof p[2] === 'number') sub += p[2]; else faltan = true; });
      total += sub;
      var dias = x.n === 'Incidencia' ? 'incidencia' : (x.n == null ? '' : x.n + ' día(s) de atraso');
      // si una parte ya se cobró en reportes anteriores, se dice cuántos se cobran ahora y por qué (x.c = días a cobrar)
      if (x.n !== 'Incidencia' && x.c != null && Number(x.c) !== Number(x.n))
        dias += '; se cobran ' + x.c + ' (' + (Number(x.n) - Number(x.c)) + ' ya se cobraron en reportes anteriores)';
      var desc = [x.e, x.d ? 'desde ' + fecha(x.d) : '', dias].filter(Boolean).map(esc).join(' · ').replace(esc(dias), '<b>' + esc(dias) + '</b>');
      filas += '<tr><td style="' + c + 'background:' + AZUL + ';font-weight:bold;white-space:nowrap">' + esc(x.l) + '</td>' +
        '<td colspan="2" style="' + c + 'background:' + AZUL + '">' + desc + '</td>' +
        '<td style="' + c + 'background:' + AZUL + ';text-align:right;font-weight:bold;white-space:nowrap">' + (personas.length ? dinero(sub) + (faltan ? ' *' : '') : '') + '</td></tr>';
      texto.push(x.l + ' · ' + [x.e, x.d ? 'desde ' + fecha(x.d) : '', dias].filter(Boolean).join(' · ') + (personas.length ? ' · ' + dinero(sub) : ''));
      personas.forEach(function (p) {
        filas += '<tr><td style="' + c + '"></td><td style="' + c + '">' + esc(p[0]) + '</td><td style="' + c + '">' + esc(p[1]) + '</td>' +
          '<td style="' + c + 'text-align:right;white-space:nowrap">' + (typeof p[2] === 'number' ? dinero(p[2]) : 'Sin tarifa') + '</td></tr>';
        texto.push('    ' + p[0] + ': ' + p[1] + ' · ' + (typeof p[2] === 'number' ? dinero(p[2]) : 'sin tarifa'));
      });
    });
    var tabla =
      '<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;min-width:640px">' +
      '<tr><td colspan="4" style="' + c + 'background:' + NAVY + ';color:#fff;font-weight:bold;text-align:center">' +
        esc(area) + ' · ' + lotes.length + ' lote(s)</td></tr>' +
      '<tr><td colspan="4" style="height:8px;line-height:8px;font-size:1px">&nbsp;</td></tr>' +
      '<tr>' + th('LOTE') + th('PUESTO') + th('RESPONSABLE') + th('MONTO', true) + '</tr>' + filas +
      '<tr><td colspan="3" style="' + c + 'background:' + NAVY + ';color:#fff;font-weight:bold">Total general</td>' +
      '<td style="' + c + 'background:' + NAVY + ';color:#fff;font-weight:bold;text-align:right;white-space:nowrap">' + dinero(total) + '</td></tr>' +
      '</table>';
    var p1 = 'Buenas tardes. Espero que te encuentres muy bien.';
    var p2 = 'A continuación comparto el desglose de los trámites correspondientes a Casas Premium que han presentado un ' +
      'atraso/incidencia en su proceso, por lo cual solicitamos atentamente su apoyo para compartir los comentarios ' +
      'correspondientes. Además, requerimos de su amable ayuda para confirmar el nombre del responsable en cada puesto, ' +
      'los cuales están detallados en la siguiente tabla.';
    var p3a = 'En caso de que deseen realizar alguna aclaración o tengan alguna duda con respecto a esta información, les ' +
      'solicitamos atentamente que nos lo hagan saber ';
    var p3b = 'en las próximas 48 horas', p3c = 'De lo contrario, una vez transcurrido este plazo, se procederá de manera ' +
      'automática con la solicitud de la multa.';
    var p4 = 'De antemano agradecemos la atención prestada y quedamos pendientes de sus comentarios.';
    var P = function (h) { return '<p style="' + TXT + 'margin:0 0 14px">' + h + '</p>'; };
    var html = '<div style="' + TXT + '">' + P(esc(p1)) + P(esc(p2)) + tabla + '<br>' +
      P(esc(p3a) + '<b>' + esc(p3b) + '</b>. <b>' + esc(p3c) + '</b>') + P(esc(p4)) + '</div>';
    var plano = [p1, '', p2, '', area + ' · ' + lotes.length + ' lote(s)'].concat(texto)
      .concat(['Total general: ' + dinero(total), '', p3a + p3b + '. ' + p3c, '', p4]).join('\n');
    return { asunto: String(d.asunto || ''), html: html, texto: plano, lotes: lotes.length, total: total };
  }

  /** ?d=… → los datos del correo. */
  function leer(param) {
    if (!param) throw new Error('Faltan los datos del correo. Ábrelo desde la micro página.');
    var bytes = Utilities.base64DecodeWebSafe(String(param));
    var d = JSON.parse(Utilities.newBlob(bytes).getDataAsString('UTF-8'));
    if (!d.asunto || !d.lotes || !d.lotes.length) throw new Error('Los datos del correo llegaron incompletos.');
    return d;
  }

  function b64(bytes) { return Utilities.base64Encode(bytes).replace(/(.{76})/g, '$1\r\n'); }
  function encabezadoUtf8(s) { return '=?UTF-8?B?' + Utilities.base64Encode(s, Utilities.Charset.UTF_8) + '?='; }

  /** El correo como MIME (texto + HTML y, si hay, el adjunto). Todo en ASCII: las partes van en base64. */
  function mime(c, adjunto) {
    var mixto = 'mixto_' + Utilities.getUuid(), alt = 'alt_' + Utilities.getUuid();
    var u = function (s) { return Utilities.newBlob(s, 'text/plain', 'x').getBytes(); };
    var partes = [
      'MIME-Version: 1.0', 'Subject: ' + encabezadoUtf8(c.asunto),
      'Content-Type: multipart/mixed; boundary="' + mixto + '"', '',
      '--' + mixto, 'Content-Type: multipart/alternative; boundary="' + alt + '"', '',
      '--' + alt, 'Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64(u(c.texto)),
      '--' + alt, 'Content-Type: text/html; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64(u(c.html)),
      '--' + alt + '--'
    ];
    if (adjunto) {
      var nombre = encabezadoUtf8(adjunto.getName());
      partes.push('--' + mixto, 'Content-Type: ' + (adjunto.getContentType() || 'application/octet-stream') + '; name="' + nombre + '"',
                  'Content-Disposition: attachment; filename="' + nombre + '"', 'Content-Transfer-Encoding: base64', '',
                  b64(adjunto.getBytes()));
    }
    partes.push('--' + mixto + '--', '');
    return partes.join('\r\n');
  }

  /**
   * Crea el borrador en el Gmail del usuario con el servicio avanzado de Gmail (solo pide gmail.compose; GmailApp
   * exigiría permiso de leer el correo). Devuelve { liga, adjunto, aviso }.
   */
  function crear(d) {
    var c = armarCorreo(d), blob = null, aviso = '';
    if (d.excelId) {                                     // opcional: la tabla ya va en el cuerpo
      try { blob = DriveApp.getFileById(d.excelId).getBlob(); } catch (e) {
        aviso = 'no pude pegar el Excel (quizá no tienes acceso a la carpeta de los Excel). El correo sí lleva la tabla.';
      }
    }
    var raw = Utilities.base64EncodeWebSafe(mime(c, blob));
    var j = Gmail.Users.Drafts.create({ message: { raw: raw } }, 'me');   // servicio avanzado: basta gmail.compose
    var id = j.message && j.message.id;
    return { liga: 'https:' + '/' + '/mail.google.com/mail/#drafts' + (id ? '?compose=' + id : ''),
             lotes: c.lotes, total: c.total, asunto: c.asunto, adjunto: blob ? blob.getName() : '', aviso: aviso };
  }

  return { armarCorreo: armarCorreo, leer: leer, crear: crear };
})();

/** Un clic: al abrir la liga se crea el borrador y la página manda directo a Gmail (sin botón intermedio). */
function doGet(e) {
  var d = null, error = '', r = null;
  try {
    d = Borradores.leer(e && e.parameter && e.parameter.d);
    r = Borradores.crear(d);
  } catch (err) { error = err.message; }
  var datos = JSON.stringify({ d: d, r: r, error: error, correo: Session.getActiveUser().getEmail() })
    .replace(/</g, '\\u003c').replace(/\//g, '\\/');
  return HtmlService.createHtmlOutputFromFile('Pagina')
    .append('<script>window.DATOS = ' + datos + '; window.arrancar && window.arrancar();</script>')
    .setTitle('Crear borrador · Atrasos de casas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function crearBorrador(d) {
  return Borradores.crear(d);
}

if (typeof module !== 'undefined') module.exports = Borradores;
