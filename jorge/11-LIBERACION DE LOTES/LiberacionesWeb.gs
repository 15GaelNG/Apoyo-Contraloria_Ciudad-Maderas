/**
 * Liberación de lotes (H-022) — página web (Google Apps Script)
 *
 * Es UNA página con link; no usa ningún libro nuevo. Quien la abre:
 *   1. Ve los pendientes del KARDEX (correo de PV con fecha y sin fecha de liberación), ya validados contra el INVENTARIO.
 *   2. Decide SI/NO, captura la fecha de rescisión (las observaciones salen de la columna V del KARDEX).
 *   3. "Registrar corte":
 *        - agrega las filas a LIBERACIONES PV (.xlsx) en la pestaña correcta (no liberados en rojo) y guarda la versión anterior;
 *        - crea "Formato de liberación de Lotes DD-MES-AAAA.xlsx" en la carpeta del día (tomando como plantilla el Formato anterior);
 *        - deja en Gmail el BORRADOR del correo con los mismos destinatarios del último correo LIBERACIONES y el Formato adjunto;
 *        - muestra qué anotar en el KARDEX (BZ, CE, CF, CG).
 *
 * Instalación: script.google.com → Nuevo proyecto → pegar → Implementar → Nueva implementación → Aplicación web
 *   Ejecutar como: "Usuario que accede a la aplicación web"   ·   Quién tiene acceso: "Cualquier usuario de <dominio>"
 * Corre con la cuenta de quien la abre: usa SUS permisos en el KARDEX, LIBERACIONES PV, carpetas y SU Gmail.
 */

const CONFIG = {
  MODO_PRUEBA: true,   // true: lee la COPIA del KARDEX, escribe en la COPIA de LIBERACIONES PV, el Formato va junto a la copia y el correo se prellena sin destinatarios
  KARDEX_ID_REAL: '1LuNuW7SV9KGKUa2LNJ98QEawSH2edz4m',
  KARDEX_ID_PRUEBA: '1xeZV1HgsDNc1czFU9JGeEuLJVnc3AWl9',   // "Copia de KARDEX 2026.xlsx"
  KARDEX_PESTANA: 'CANCELACIONES',
  // Número de la pestaña CANCELACIONES: abre el KARDEX, entra a esa pestaña y copia el número que sale después de "gid=" en la barra de direcciones.
  // Sirve para que el botón "Ir a la celda" abra directo en la fila. Si se deja vacío, el botón solo abre el KARDEX.
  KARDEX_GID_REAL: '187271007',
  KARDEX_GID_PRUEBA: '187271007',   // si en la copia abre otra pestaña, poner aquí el gid de CANCELACIONES de la copia
  FILA_ENCABEZADO_KARDEX: 2,
  INVENTARIO_ID: '1ONscTlhGCSrtfMD7J5pTUGFQPumRm3DhYGYci8z4nqc',
  INVENTARIO_PESTANA: 'inventario_para_drive',
  DRIVE_PV_ID_REAL: '1Pk7gcyRhYW-24LRJ8cxDlB2-Sy3Xl7qj',
  DRIVE_PV_ID_PRUEBA: '1H-KtiYtYqWumozkiIGDlstuI3yop6qwH',
  NOMBRE_FORMATO: 'Formato de liberación de Lotes',
  // Plantilla fija del Formato (compartida con quien use la página, aunque sea solo lectura). Se usa cuando la persona
  // no tiene acceso a los Formatos anteriores. Así nadie tiene que subir su propia plantilla.
  FORMATO_PLANTILLA_ID: '1KuK35B6kb5tD5acQ46Z-3-_2J8akWYG-',
  // Correo desde el que sale la liberación (solo se muestra en la página como recordatorio de desde dónde enviarlo).
  CORREO_REMITENTE: '',              // ← escribe aquí el correo de TRÁMITES PV, p. ej. 'tramites.pv@…'
  // Destinatarios que se prellenan en el correo (varios separados por coma). Vacíos = se escriben a mano.
  PARA: '',                          // p. ej. 'nombre@…'
  CC: '',
  PARA_SAN_MIGUEL: '',
  CC_SAN_MIGUEL: '',
  // A quién va dirigido el saludo del correo, p. ej. 'contadora <NOMBRE>'. Vacío = solo "Hola buen día."
  SALUDO_A: '',
  // Hoja "LEGALARIO POST VENTA" (solo lectura): muestra el folio y el nombre del trámite en Legalario de cada lote.
  // Quien use la página necesita al menos permiso de Lector. Vacío = no se consulta.
  LEGALARIO_ID: '1mgabX1fHnfv0DN5BTohxTdrYxMYH9pIlY-bt-jom0ag',
  LEGALARIO_PESTANA: 'KARDEX',
};
const DRIVE_PV_ID = () => CONFIG.MODO_PRUEBA ? CONFIG.DRIVE_PV_ID_PRUEBA : CONFIG.DRIVE_PV_ID_REAL;
const KARDEX_ID = () => CONFIG.MODO_PRUEBA ? CONFIG.KARDEX_ID_PRUEBA : CONFIG.KARDEX_ID_REAL;
const KARDEX_GID = () => CONFIG.MODO_PRUEBA ? CONFIG.KARDEX_GID_PRUEBA : CONFIG.KARDEX_GID_REAL;

// Columnas del KARDEX (0 = A)
const K = { FOLIO: 0, TRAMITE: 2, DES: 3, LOTE: 5, REF: 6, TITULAR: 7, CASAS: 15, OBSV: 21, BY: 76, BZ: 77 };
const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
const PESTANAS_PV = ['LIBERACIONES PV', 'Liberaciones San Miguel', 'CASAS PREMIUM', 'LOTES DONACIÓN'];

function doGet() {
  return HtmlService.createHtmlOutput(HTML).setTitle('Liberación de lotes').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ================================================================== 1. cargar pendientes
function cargarCorte() {
  const kdx = leerKardex_();
  const inv = leerInventario_();
  const leg = leerLegalario_();
  const pend = kdx.filter(r => txt_(r[K.BY]) !== '' && txt_(r[K.BZ]) === '');
  const filas = pend.map(r => {
    const d = decidir_(r, inv.datos), i = d.i, lote = llave_(r[K.LOTE]), m = lote.match(/(\d+)$/);
    return {
      folio: txt_(r[K.FOLIO]), filaKardex: r.filaKardex, urlKardex: urlCeldaKardex_(r.filaKardex), lote: lote, des: lote.split('-')[0], num: m ? Number(m[1]) : '',
      tramite: txt_(r[K.TRAMITE]), titular: txt_(r[K.TITULAR]).toUpperCase(), casas: txt_(r[K.CASAS]).toUpperCase(),
      by: r[K.BY] instanceof Date ? fmt_(r[K.BY]) : txt_(r[K.BY]), obs: String(r[K.OBSV] || '').trim(),
      ref: txt_(i.ref) || txt_(r[K.REF]), cond: i.cond || '', sup: superficie_(i.sup), ger: i.ger || 'POSTVENTA', ase: i.ase || 'POSTVENTA',
      crmCliente: i.cliente || '', crmCopro: i.copro || '', crmEstatus: i.estatus || '',
      decision: d.decision, motivo: d.motivo, parecido: Math.round(d.parecido * 100), destino: destino_(r),
      legalario: leg.porFolio[folioN_(r[K.FOLIO])] || [],
    };
  });
  const orden = { 'LIBERAR': 0, 'REVISAR': 1, 'NO LIBERAR': 2 };
  filas.sort((a, b) => orden[a.decision] - orden[b.decision] || a.lote.localeCompare(b.lote));
  return { filas: filas, hoy: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
           prueba: CONFIG.MODO_PRUEBA, faltanInv: inv.faltan, legalarioError: leg.error, usuario: Session.getActiveUser().getEmail() };
}

// Lee la hoja LEGALARIO POST VENTA (solo lectura) y agrupa sus filas por folio.
// Columnas: A FOLIO, B Tipo de trámite, D LOTE EN INVENTARIO, E NOMBRE TRÁMITE EN LEGALARIO, I ESTATUS, J RESCISIÓN (casilla).
function leerLegalario_() {
  const porFolio = {};
  if (!CONFIG.LEGALARIO_ID) return { porFolio: porFolio, error: '' };
  try {
    const hoja = SpreadsheetApp.openById(CONFIG.LEGALARIO_ID).getSheetByName(CONFIG.LEGALARIO_PESTANA);
    if (!hoja) throw new Error('no encontré la pestaña ' + CONFIG.LEGALARIO_PESTANA);
    const v = hoja.getRange(2, 1, Math.max(hoja.getLastRow() - 1, 1), 10).getDisplayValues();
    v.forEach(r => {
      const f = folioN_(r[0]);
      if (!f) return;
      (porFolio[f] = porFolio[f] || []).push({ folio: f, tipo: r[1].trim(), lote: r[3].trim(), nombre: r[4].trim(),
        estatus: r[8].trim(), convenio: /^(TRUE|VERDADERO)$/i.test(r[9].trim()) });
    });
    return { porFolio: porFolio, error: '' };
  } catch (e) {
    return { porFolio: porFolio, error: 'No se pudo leer la hoja de Legalario (' + e.message + '). Pide permiso de Lector a "LEGALARIO POST VENTA".' };
  }
}
function folioN_(x) { return String(x == null ? '' : x).replace(/[^0-9]/g, ''); }

// Solo en modo prueba: reemplaza el contenido de las COPIAS (KARDEX y LIBERACIONES PV) con el de los originales.
// Mismo archivo, misma liga. Lo que se haya escrito en las copias se pierde; los originales no se tocan (solo se leen).
function actualizarCopias() {
  if (!CONFIG.MODO_PRUEBA) throw new Error('Esto solo funciona en modo prueba.');
  const pares = [['KARDEX', CONFIG.KARDEX_ID_REAL, CONFIG.KARDEX_ID_PRUEBA], ['LIBERACIONES PV', CONFIG.DRIVE_PV_ID_REAL, CONFIG.DRIVE_PV_ID_PRUEBA]];
  const hechos = [], errores = [];
  pares.forEach(([nombre, real, copia]) => {
    try {
      if (!copia || copia === real) throw new Error('la copia no está configurada');
      const blob = api_('https://www.googleapis.com/drive/v3/files/' + real + '?alt=media&supportsAllDrives=true').getBlob();
      subirXlsx_(copia, blob);
      hechos.push(nombre + ' (' + (blob.getBytes().length / 1048576).toFixed(1) + ' MB)');
    } catch (e) { errores.push(nombre + ': ' + e.message); }
  });
  return { hechos: hechos, errores: errores, hora: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') };
}

function leerKardex_() {
  const tmpId = copiarComoSheets_(KARDEX_ID(), 'TMP lectura KARDEX (se borra solo)');
  try {
    const sh = SpreadsheetApp.openById(tmpId).getSheetByName(CONFIG.KARDEX_PESTANA);
    if (!sh) throw new Error('No encontré la pestaña ' + CONFIG.KARDEX_PESTANA + ' en el KARDEX.');
    const v = sh.getDataRange().getValues();
    const h = v[CONFIG.FILA_ENCABEZADO_KARDEX - 1].map(x => txt_(x).toUpperCase());
    if (!h[K.BY].startsWith('FECHA DE CORREO POST') || !h[K.BZ].startsWith('FECHA DE CORREO LIB') || !h[K.OBSV].startsWith('OBSERVACIONES'))
      throw new Error('Las columnas del KARDEX cambiaron de lugar (V=' + h[K.OBSV] + ', BY=' + h[K.BY] + ', BZ=' + h[K.BZ] + ').');
    v.forEach((r, j) => { r.filaKardex = j + 1; });   // número de fila real en la hoja (para el botón "Ir a la celda")
    return v.slice(CONFIG.FILA_ENCABEZADO_KARDEX).filter(r => txt_(r[K.FOLIO]) !== '');
  } finally { DriveApp.getFileById(tmpId).setTrashed(true); }
}

function leerInventario_() {
  const sh = SpreadsheetApp.openById(CONFIG.INVENTARIO_ID).getSheetByName(CONFIG.INVENTARIO_PESTANA);
  const v = sh.getDataRange().getValues();
  const h = v[0].map(x => txt_(x).toUpperCase());
  const c = n => h.indexOf(n);
  const ix = { lote: c('LOTE'), cliente: c('CLIENTE'), estatus: c('ESTATUS'), sup: c('SUPERFICIE'), copro: c('COPROPIETARIO (S)'),
               cond: c('CONDOMINIO'), ref: c('REFERENCIA'), ger: c('GERENTE'), ase: c('ASESOR') };
  const g = (r, j) => j >= 0 ? r[j] : '';
  const datos = {};
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    datos[llave_(r[ix.lote])] = { cliente: txt_(g(r, ix.cliente)), copro: txt_(g(r, ix.copro)), estatus: txt_(g(r, ix.estatus)),
      sup: g(r, ix.sup), cond: txt_(g(r, ix.cond)), ref: g(r, ix.ref), ger: txt_(g(r, ix.ger)), ase: txt_(g(r, ix.ase)) };
  }
  return { datos: datos, faltan: ['COPROPIETARIO (S)', 'CONDOMINIO', 'REFERENCIA', 'GERENTE', 'ASESOR'].filter(n => c(n) < 0) };
}

function decidir_(r, inv) {
  const i = inv[llave_(r[K.LOTE])];
  if (!i) return { decision: 'REVISAR', motivo: 'NO APARECE EN INVENTARIO', i: {}, parecido: 0 };
  const est = i.estatus.toUpperCase();
  const cliente = [i.cliente, i.copro].filter(x => x && x.toUpperCase() !== 'SIN ESPECIFICAR').join(' ');
  const p = parecido_(r[K.TITULAR], cliente);
  const out = (d, m) => ({ decision: d, motivo: m, i: i, parecido: p });
  if (est.indexOf('BLOQUEADO NO REUBICADO') >= 0) return out('LIBERAR', 'BLOQUEADO NO REUBICADO');
  if (est.indexOf('SOLICITUD DE DOCUMENTAC') >= 0) return out('NO LIBERAR', 'BLOQUEADO POR SOLICITUD DE DOCUMENTACION');
  if (est.startsWith('DISPONIBLE')) return out('NO LIBERAR', 'LOTE YA DISPONIBLE EN CRM');
  if (/DIRECCI|JUR[IÍ]D|^BLOQUE/.test(est)) return out('REVISAR', 'ESTATUS ' + est + ' EN CRM');
  if (p >= 0.6) {
    if (txt_(r[K.CASAS]).toUpperCase() === 'SI') return out('REVISAR', 'CASAS PREMIUM: ¿solo casa (no liberar) o casa + lote (liberar con ambos convenios)?');
    return out('LIBERAR', p < 1 ? 'MISMO CLIENTE (nombre con diferencias)' : 'MISMO CLIENTE');
  }
  return out('NO LIBERAR', 'LOTE A NOMBRE DE OTRO CLIENTE');
}

function destino_(r) {
  const t = txt_(r[K.TRAMITE]).toUpperCase();
  if (t.indexOf('DONACI') >= 0) return 'LOTES DONACIÓN';
  if (txt_(r[K.CASAS]).toUpperCase() === 'SI') return '';   // Casas Premium: la pestaña depende de la justificación, la elige quien revisa
  if (llave_(r[K.LOTE]).startsWith('CSMGTO')) return 'Liberaciones San Miguel';
  return 'LIBERACIONES PV';
}

// ================================================================== 1b. leer y validar el convenio (PDF o imagen)
// La página manda el archivo; se guarda en "Liberaciones - convenios en proceso" (Mi unidad de quien lo sube).
// 1) Lectura normal: Google lo convierte a documento y se toma el texto.
// 2) Si falta algún dato (PDF escaneado, foto, texto dañado), se vuelve a leer con OCR forzado y se completan los huecos.
const CAMPOS_CONVENIO = ['compradores', 'lote', 'cluster', 'desarrollo', 'superficie', 'fecha'];

function analizarConvenio(p) {
  const mime = /^image\//.test(p.mime || '') ? p.mime : 'application/pdf';
  const arch = carpetaConvenios_().createFile(Utilities.newBlob(Utilities.base64Decode(p.b64), mime, p.nombre));
  let c = leerConvenio_(textoDeArchivo_(arch.getId(), false)), metodo = 'texto del PDF';
  let faltan = CAMPOS_CONVENIO.filter(k => c[k] === '');
  if (faltan.length) {
    try {
      const o = leerConvenio_(textoDeArchivo_(arch.getId(), true));
      faltan.forEach(k => { if (o[k] !== '') c[k] = o[k]; });
      if (!c.tipo) c.tipo = o.tipo;
      if (!c.legalario && o.legalario) ['legalario', 'firmas', 'representante', 'faltaFirmaVendedor', 'compradoresSinFirma'].forEach(k => c[k] = o[k]);
      metodo = 'OCR';
    } catch (e) { metodo = 'texto del PDF (OCR falló: ' + e.message + ')'; }
    faltan = CAMPOS_CONVENIO.filter(k => c[k] === '');
  }
  const f = p.fila, checks = [];
  const add = (campo, conv, sist, ok) => checks.push({ campo: campo, convenio: String(conv === '' || conv == null ? '(no se encontró)' : conv), sistema: String(sist || '(sin dato)'), ok: ok });
  const num = String(f.lote).match(/(\d+)$/);
  const ambos = (a, b) => Math.min(cobertura_(a, b), cobertura_(b, a));
  add('Cliente(s) vs KARDEX', c.compradores, f.titular, c.compradores ? ambos(c.compradores, f.titular) >= 0.8 : false);
  const crm = [f.crmCliente, f.crmCopro].filter(x => x && x.toUpperCase() !== 'SIN ESPECIFICAR').join(' Y ');
  add('Cliente(s) vs CRM', c.compradores, crm, crm ? (c.compradores ? ambos(c.compradores, crm) >= 0.8 : false) : null);
  add('Lote', c.lote, num ? Number(num[1]) : '', c.lote !== '' && num ? c.lote === Number(num[1]) : false);
  const n = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  add('Clúster (condominio)', c.cluster, f.cond, f.cond ? (c.cluster ? n(f.cond).indexOf(n(c.cluster)) >= 0 : false) : null);
  add('Superficie (m²)', c.superficie, f.sup, (f.sup !== '' && f.sup != null && !isNaN(Number(f.sup))) ? (c.superficie !== '' && Math.abs(c.superficie - Number(f.sup)) < 0.01) : null);
  add('Desarrollo', c.desarrollo, f.des, desarrolloOk_(c.desarrollo, f.des, checks.every(x => x.ok !== false)));
  if (c.legalario) {
    // Para liberar solo se requieren las firmas de los clientes: la del vendedor se muestra como dato informativo y nunca bloquea.
    add('Firma de EL VENDEDOR (solo informativo)', c.faltaFirmaVendedor ? 'Aún no aparece (no se requiere para liberar)' : 'Firmado', c.representante || '', c.faltaFirmaVendedor ? null : true);
    if (c.compradoresSinFirma.length) add('Firma de EL COMPRADOR (Legalario)', 'Falta: ' + c.compradoresSinFirma.join(', '), '', false);
  }
  return { fileId: arch.getId(), fecha: c.fecha, tipo: c.tipo, legalario: c.legalario, metodo: metodo, faltan: faltan, checks: checks };
}

// Convierte el archivo a Google Doc temporal y regresa su texto. forzarOcr usa la API v2 con ocr=true.
function textoDeArchivo_(fileId, forzarOcr) {
  const url = forzarOcr
    ? 'https://www.googleapis.com/drive/v2/files/' + fileId + '/copy?convert=true&ocr=true&ocrLanguage=es&supportsAllDrives=true&fields=id'
    : 'https://www.googleapis.com/drive/v3/files/' + fileId + '/copy?ocrLanguage=es&supportsAllDrives=true&fields=id';
  const cuerpo = forzarOcr ? { title: 'TMP OCR convenio' } : { name: 'TMP texto convenio', mimeType: 'application/vnd.google-apps.document' };
  const id = JSON.parse(api_(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify(cuerpo) }).getContentText()).id;
  try { return DocumentApp.openById(id).getBody().getText(); }
  finally { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }
}

// Lee los datos del convenio. Cada dato se busca por separado y con tolerancia a errores típicos de OCR
// (comillas cambiadas, acentos perdidos, saltos de línea, coma decimal).
function leerConvenio_(texto) {
  const T = String(texto).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[|]/g, 'I').replace(/\s+/g, ' ');
  const Q = '["\u201c\u201d\u201e\u00ab\u00bb\'\u2018\u2019`]+';
  const r = { compradores: '', lote: '', cluster: '', desarrollo: '', superficie: '', fecha: '', tipo: '', legalario: false, firmas: [], faltaFirmaVendedor: false, compradoresSinFirma: [] };
  let m = T.match(/POR SU PROPIO DERECHO,?\s*(.+?)\s*\(\s*EN LO SUCESIVO\s*\W*\s*EL COMPRADOR/i);
  if (m) r.compradores = m[1].replace(/[^A-Za-z.\s]/g, ' ').replace(/\s+/g, ' ').trim();
  m = T.match(/identificad[oa] como lote\s*(?:No\.?\s*)?(\d{1,4})/i) || T.match(/\blote\s+(\d{1,4})\s*\(/i);
  if (m) r.lote = Number(m[1]);
  m = T.match(new RegExp('Condominio\\s*\\(?\\s*Cl\\s*u\\s*ster\\s*\\)?\\s*' + Q + '\\s*([^"\u201c\u201d\u00ab\u00bb\'\u2018\u2019`,]{1,60}?)\\s*' + Q, 'i'));
  if (m) r.cluster = m[1].trim();
  m = T.match(new RegExp('desarrollo\\s+inmobiliario\\s*' + Q + '\\s*([^"\u201c\u201d\u00ab\u00bb\'\u2018\u2019`,]{1,80}?)\\s*' + Q, 'i'));
  if (m) r.desarrollo = m[1].trim();
  m = T.match(/superficie\s+aproximada\s*(?:de\s*)?(\d[\d\s.,]*\d|\d)\s*m/i);
  if (m) r.superficie = numeroConvenio_(m[1]);
  m = T.match(/lo\s+firman[^.]{0,120}?el\s+d[il1]a\s+(\d{1,2})\s+[a-z]*\s*de\s+([a-z]+)\s+(?:de|del)\s+(\d{4})/i);
  if (m) { const mes = MESES.indexOf(m[2].toUpperCase()); if (mes >= 0) r.fecha = m[3] + '-' + dosD_(mes + 1) + '-' + dosD_(Number(m[1])); }
  if (!r.fecha) {
    m = T.match(/lo\s+firman[^.]{0,120}?(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/i);
    if (m) r.fecha = m[3] + '-' + dosD_(Number(m[2])) + '-' + dosD_(Number(m[1]));
  }
  if (/se aplique como pago a cuenta del inmueble/i.test(T)) r.tipo = 'Sin salida de dinero (el saldo pasa a otro lote)';
  else if (/no habiendo importe a devolver/i.test(T)) r.tipo = 'Rescisión cero (sin devolución)';
  else if (/devolver|devolucion|cheque|parcialidad/i.test(T)) r.tipo = 'Rescisión con devolución';
  r.legalario = /legalario|Huella digital|Fecha de firma\s*:/i.test(T);
  if (r.legalario) {
    const re = /Nombre\s*:\s*(.+?)\s*Correo\s+Electronico\s*:.*?Fecha de (firma|revision)\s*:\s*(\d{2}\/\d{2}\/\d{4})/gi;
    let x; while ((x = re.exec(T))) r.firmas.push({ nombre: x[1].trim(), tipo: x[2].toLowerCase(), fecha: x[3] });
    m = T.match(/REPRESENTAD[AO] EN ESTE ACTO POR (?:LA |EL )?C\.?\s*(.+?)\s*\(/i);
    const rep = m ? m[1].trim() : '';
    const firmados = r.firmas.filter(f => f.tipo === 'firma').map(f => f.nombre.toUpperCase());
    r.representante = rep;
    r.faltaFirmaVendedor = !!rep && !firmados.some(nm => cobertura_(nm, rep) >= 0.8);
    r.compradoresSinFirma = r.compradores.toUpperCase().split(/\s+Y\s+|,\s*/).map(s => s.trim()).filter(Boolean)
      .filter(cm => !firmados.some(nm => cobertura_(nm, cm) >= 0.8));
  }
  return r;
}

// "147.00", "147,00", "1,147.50", "1 147,50" → número
function numeroConvenio_(s) {
  let t = String(s).replace(/\s/g, '');
  if (/,\d{1,2}$/.test(t) && !/\.\d{1,2}$/.test(t)) t = t.replace(/\./g, '').replace(',', '.');
  else t = t.replace(/,/g, '');
  const v = Number(t);
  return isNaN(v) ? '' : v;
}

// Qué fracción de las palabras de b aparecen en a
function cobertura_(a, b) {
  const A = palabras_(a), B = palabras_(b);
  if (!A.size || !B.size) return 0;
  let n = 0; B.forEach(w => { if (A.has(w)) n++; });
  return n / B.size;
}

// El nombre comercial del desarrollo ("Ciudad Maderas Hacienda") no está en el KARDEX: se aprende solo.
// Cuando un convenio coincide en todo lo demás, se guarda nombre → clave; después se valida contra lo aprendido.
function desarrolloOk_(nombre, clave, todoLoDemasOk) {
  if (!nombre) return false;
  const props = PropertiesService.getScriptProperties();
  const k = 'DES_' + nombre.normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z]/g, '');
  const conocidas = (props.getProperty(k) || '').split(',').filter(Boolean);
  if (conocidas.indexOf(clave) >= 0) return true;
  if (todoLoDemasOk) { conocidas.push(clave); props.setProperty(k, conocidas.join(',')); }
  return null; // primera vez que se ve esta combinación: solo aviso
}

// Modo prueba: el Formato va junto a la copia de LIBERACIONES PV; si quien la usa no ve esa carpeta,
// se guarda en "Liberaciones - pruebas" de su propia unidad.
function carpetaPrueba_() {
  const it = DriveApp.getFileById(DRIVE_PV_ID()).getParents();
  if (it.hasNext()) return it.next();
  return hija_(DriveApp.getRootFolder(), 'Liberaciones - pruebas');
}

function carpetaConvenios_() {
  const nombre = 'Liberaciones - convenios en proceso';
  const it = DriveApp.getRootFolder().getFoldersByName(nombre);
  return it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder(nombre);
}

// ================================================================== 2. registrar
function registrarCorte(p) {
  const sinPest = p.filas.filter(f => (f.libera === 'SI' || f.libera === 'NO') && !f.destino).map(f => f.lote);
  if (sinPest.length) throw new Error('Falta elegir la pestaña de LIBERACIONES PV para: ' + sinPest.join(', '));
  const corte = iso_(p.corte);
  const filas = p.filas.filter(f => f.libera === 'SI' || f.libera === 'NO');
  const si = filas.filter(f => f.libera === 'SI');
  const res = { pv: null, formatos: [], correos: [], kardex: [], errores: [] };
  const filaPV = f => [corte, numOTexto_(f.ref), f.lote, f.des, f.frs ? iso_(f.frs) : '', f.cond, f.num, f.sup, f.titular, '',
    f.ger, f.ase, f.obs, f.libera === 'SI' ? '' : (f.motivoNo || 'NO SE LIBERA'), ''];

  try { res.pv = escribirPV_(filas.map(f => ({ fila: filaPV(f), destino: f.destino, libera: f.libera === 'SI' }))); }
  catch (e) { res.errores.push('LIBERACIONES PV: ' + e.message); }

  // San Miguel de Allende se manda en un correo aparte, con su propio Formato. Los demás van juntos.
  res.formatos = []; res.correos = []; res.pdfs = [];
  const grupos = [
    { sm: false, filas: si.filter(f => f.destino !== 'Liberaciones San Miguel') },
    { sm: true,  filas: si.filter(f => f.destino === 'Liberaciones San Miguel') },
  ].filter(g => g.filas.length);
  grupos.forEach(g => {
    const et = g.sm ? ' (San Miguel)' : '';
    let carpeta = null;
    const adjuntos = [];   // archivos para descargar y adjuntar a mano: {id, nombre}
    try {
      const fo = crearFormato_(corte, g.filas.map(f => filaPV(f).slice(0, 13).filter((_, j) => j !== 9)), g.sm);
      res.formatos.push(fo.info); carpeta = fo.carpeta;
      adjuntos.push({ id: fo.id, nombre: fo.info.nombre });
    } catch (e) { res.errores.push('Formato' + et + ': ' + e.message); }
    // Convenios: se renombran como en el Drive (LOTE_CLIENTE_RESCISION_dd-mm-aaaa.pdf) y se guardan en la carpeta del día
    g.filas.forEach(f => {
      if (!f.pdfId) return;
      try {
        const fr = f.frs ? iso_(f.frs) : null;
        const nombre = f.lote + '_' + f.titular + (f.destino === 'LIBERACIONES PV' ? '_RESCISION_' : '_') +
          (fr ? dosD_(fr.getDate()) + '-' + dosD_(fr.getMonth() + 1) + '-' + fr.getFullYear() : 'SIN-FECHA');
        const pdf = DriveApp.getFileById(f.pdfId);
        const ext = (String(pdf.getName()).match(/\.(pdf|jpe?g|png|gif|tiff?|bmp|webp|heic)$/i) || ['', 'pdf'])[1].toLowerCase();
        pdf.setName(nombre.replace(/[\\/:*?"<>|]/g, '') + '.' + ext);
        if (carpeta) pdf.moveTo(carpeta);
        adjuntos.push({ id: pdf.getId(), nombre: pdf.getName() });
        res.pdfs.push(pdf.getName());
      } catch (e) { res.errores.push('Convenio ' + f.lote + ': ' + e.message); }
    });
    try { res.correos.push(datosCorreo_(corte, adjuntos, g.sm)); }
    catch (e) { res.errores.push('Correo' + et + ': ' + e.message); }
  });
  res.faltanPdfs = si.filter(f => !f.pdfId).map(f => f.lote);
  res.kardex = filas.map(f => ({ folio: f.folio, lote: f.lote, fila: f.filaKardex, libera: f.libera, url: urlCeldaKardex_(f.filaKardex),
    BZ: f.libera === 'SI' ? fmt_(corte) : 'N/A', CE: p.encargado || '', CF: (f.crmEstatus || '').toUpperCase(),
    CG: f.libera === 'SI' ? 'OK, VERIFICADO.' : (f.motivoNo || '') }));
  return res;
}

// Liga que abre el KARDEX con el cursor en BZ de esa fila (selecciona BZ:CG, las 4 columnas a anotar quedan a la vista).
function urlCeldaKardex_(fila) {
  const base = 'https://docs.google.com/spreadsheets/d/' + KARDEX_ID() + '/edit';
  const gid = String(KARDEX_GID() || '').trim();
  return gid && fila ? base + '?gid=' + gid + '#gid=' + gid + '&range=BZ' + fila + ':CG' + fila : base;
}

// ---------- LIBERACIONES PV (.xlsx): copia temporal → agregar filas → exportar → reemplazar contenido del mismo archivo
function escribirPV_(items) {
  const id = DRIVE_PV_ID();
  const antes = metaDrive_(id);
  const tmpId = copiarComoSheets_(id, 'TMP registro LIBERACIONES PV (se borra solo)');
  const detalle = [], duplicadas = [];
  try {
    const tmp = SpreadsheetApp.openById(tmpId);
    // La copia convertida puede quedar en otra zona horaria y las fechas se guardarían como "día anterior 22:00"
    tmp.setSpreadsheetTimeZone(Session.getScriptTimeZone());
    const grupos = {};
    items.forEach(x => (grupos[x.destino] = grupos[x.destino] || []).push(x));
    for (const nombre of Object.keys(grupos)) {
      const pv = buscarPestana_(tmp, nombre);
      if (!pv) throw new Error('el archivo no tiene la pestaña "' + nombre + '"');
      const maxR = pv.getLastRow();
      const bd = maxR >= 4 ? pv.getRange(4, 2, maxR - 3, 3).getValues() : [];
      // Último registro real = última fila con FECHA (B) y LOTE (D). No cuentan celdas sueltas (fórmulas en A, un número
      // en B, espacios invisibles en D) que hayan quedado más abajo: eso dejaba huecos antes de las filas nuevas.
      let ultima = 3; const ya = {};
      bd.forEach((r, j) => {
        const lote = llave_(r[2]).replace(/[​-‍﻿ ]/g, '');
        if (!lote) return;
        ya[lote + '|' + (r[0] instanceof Date ? fmt_(r[0]) : txt_(r[0]))] = 1;
        if (txt_(r[0])) ultima = j + 4;
      });
      const nuevas = grupos[nombre].filter(x => {
        if (ya[llave_(x.fila[2]) + '|' + fmt_(x.fila[0])]) { duplicadas.push(x.fila[2]); return false; } return true;
      });
      if (!nuevas.length) continue;
      const ini = ultima + 1, n = nuevas.length;
      if (pv.getMaxRows() < ini + n) pv.insertRowsAfter(pv.getMaxRows(), ini + n - pv.getMaxRows());
      if (ultima >= 4) pv.getRange(ultima, 1, 1, 16).copyFormatToRange(pv, 1, 16, ini, ini + n - 1);
      // Si debajo del último registro quedaron celdas sueltas (fórmulas en A, números en B...), se limpian para no mezclarlas
      pv.getRange(ini, 1, n, 16).clearContent();
      pv.getRange(ini, 2, n, 15).setValues(nuevas.map(x => x.fila));
      // Columna A: nombre del archivo (LOTE_CLIENTE_RESCISION_fecha), en notación A1 como el resto de la columna
      pv.getRange(ini, 1, n, 1).setFormulas(nuevas.map((_, j) => {
        const k = ini + j;
        return ['=D' + k + ' & "_" &J' + k + ' & "_RESCISION_" & TEXT(F' + k + ',"dd-mm-yyyy")'];
      }));
      pv.getRange(ini, 1, n, 16).setFontColor('#000000');
      nuevas.forEach((x, j) => { if (!x.libera) pv.getRange(ini + j, 1, 1, 16).setFontColor('#FF0000'); detalle.push(x.fila[2] + ' → ' + nombre + ' fila ' + (ini + j)); });
    }
    SpreadsheetApp.flush();
    if (detalle.length) {
      if (metaDrive_(id).modifiedTime !== antes.modifiedTime) throw new Error('alguien modificó el archivo mientras se registraba; no se guardó nada, vuelve a intentar');
      guardarVersion_(id, antes.headRevisionId);
      subirXlsx_(id, exportarXlsx_(tmpId));
    }
  } finally { DriveApp.getFileById(tmpId).setTrashed(true); }
  return { url: 'https://docs.google.com/spreadsheets/d/' + id + '/edit', detalle: detalle, duplicadas: duplicadas };
}

// ---------- Formato del corte: plantilla = Formato anterior; carpeta = como la del Formato anterior
function crearFormato_(corte, filas, sanMiguel) {
  const prev = formatoAnterior_();
  if (!CONFIG.MODO_PRUEBA && !prev.parents) throw new Error('no tienes acceso a la carpeta de los Formatos de liberación (pide acceso a quien la administra)');
  const nombre = (CONFIG.MODO_PRUEBA ? 'PRUEBA ' : '') + CONFIG.NOMBRE_FORMATO + (sanMiguel ? ' SAN MIGUEL' : '') + ' ' + dosD_(corte.getDate()) + '-' + MESES[corte.getMonth()] + '-' + corte.getFullYear() + '.xlsx';
  const carpeta = CONFIG.MODO_PRUEBA ? carpetaPrueba_() : carpetaDelDia_(prev, corte);
  // El contenido SIEMPRE sale de la plantilla fija (columnas A:M, hasta OBSERVACIONES). El Formato anterior solo se usa
  // para saber en qué carpeta va: si se copiaba, cualquier columna o fila de más que trajera (PRECIO, FECHA, DIAS, AUX PV...)
  // pasaba al nuevo Formato y los datos quedaban recorridos.
  const plantillaId = CONFIG.FORMATO_PLANTILLA_ID || prev.id;
  try { DriveApp.getFileById(plantillaId).getName(); }
  catch (e) { throw new Error('no tienes acceso a la plantilla del Formato; pide que te la compartan (aunque sea solo para ver)'); }
  const tmpId = copiarComoSheets_(plantillaId, 'TMP Formato (se borra solo)');
  let blob;
  try {
    const ss = SpreadsheetApp.openById(tmpId);
    ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
    const sh = buscarPestana_(ss, 'LIBERACIONES') || ss.getSheets()[0];
    // Solo A:M (OBSERVACIONES es la M): se eliminan las columnas que sobren a la derecha
    if (sh.getMaxColumns() > 13) sh.deleteColumns(14, sh.getMaxColumns() - 13);
    const ult = Math.max(sh.getLastRow(), 4);
    sh.getRange(4, 1, ult - 3, 13).clearContent();
    if (sh.getMaxRows() < 3 + filas.length) sh.insertRowsAfter(sh.getMaxRows(), 3 + filas.length - sh.getMaxRows());
    if (filas.length > 1) sh.getRange(4, 1, 1, 13).copyFormatToRange(sh, 1, 13, 5, 3 + filas.length);
    sh.getRange(4, 2, filas.length, 12).setValues(filas);
    SpreadsheetApp.flush();
    blob = exportarXlsx_(tmpId).setName(nombre);
  } finally { DriveApp.getFileById(tmpId).setTrashed(true); }
  const existe = carpeta.getFilesByName(nombre);
  let archivo;
  if (existe.hasNext()) { archivo = existe.next(); subirXlsx_(archivo.getId(), blob); }
  else archivo = carpeta.createFile(blob);
  return { blob: blob, carpeta: carpeta, id: archivo.getId(), info: { nombre: nombre, url: archivo.getUrl(), carpeta: carpeta.getName(), carpetaUrl: carpeta.getUrl(), plantilla: prev.name } };
}

function formatoAnterior_() {
  const q = "name contains '" + CONFIG.NOMBRE_FORMATO + "' and trashed = false";
  const r = JSON.parse(api_('https://www.googleapis.com/drive/v3/files?corpora=allDrives&includeItemsFromAllDrives=true&supportsAllDrives=true' +
    '&orderBy=createdTime desc&pageSize=20&fields=files(id,name,parents,createdTime)&q=' + encodeURIComponent(q)).getContentText());
  const f = (r.files || []).find(x => !/^PRUEBA /i.test(x.name) && !/SAN MIGUEL/i.test(x.name) && /\.xlsx$/i.test(x.name));
  if (!f) {
    // Sin acceso a Formatos anteriores: se usa la plantilla fija (sirve como plantilla, pero no para saber la carpeta del día)
    if (!CONFIG.FORMATO_PLANTILLA_ID) throw new Error('no encontré ningún "' + CONFIG.NOMBRE_FORMATO + '…xlsx" anterior al que tengas acceso');
    try { DriveApp.getFileById(CONFIG.FORMATO_PLANTILLA_ID).getName(); }
    catch (e) { throw new Error('no tienes acceso a la plantilla del Formato; pide que te la compartan (aunque sea solo para ver)'); }
    return { id: CONFIG.FORMATO_PLANTILLA_ID, name: 'plantilla fija', parents: null, fecha: null };
  }
  const m = f.name.match(/(\d{1,2})-([A-ZÁÉÍÓÚ]+)-(\d{4})/i);
  f.fecha = m ? new Date(Number(m[3]), MESES.indexOf(m[2].toUpperCase()), Number(m[1])) : null;
  return f;
}

// Crea (o reutiliza) año/mes/día imitando los nombres de las carpetas del Formato anterior.
function carpetaDelDia_(prev, corte) {
  const dia = DriveApp.getFolderById(prev.parents[0]);
  if (!prev.fecha) throw new Error('no pude leer la fecha del Formato anterior (' + prev.name + ')');
  const sube = (c, que) => { const it = c.getParents(); if (!it.hasNext()) throw new Error('no tienes acceso a la carpeta del ' + que + ' de los Formatos de liberación (pide acceso a quien la administra)'); return it.next(); };
  const mes = sube(dia, 'mes'), anio = sube(mes, 'año');
  let carpMes = mes;
  if (prev.fecha.getMonth() !== corte.getMonth() || prev.fecha.getFullYear() !== corte.getFullYear()) {
    let carpAnio = anio;
    if (prev.fecha.getFullYear() !== corte.getFullYear()) carpAnio = hija_(sube(anio, 'archivo general'), renombrar_(anio.getName(), prev.fecha, corte));
    carpMes = hija_(carpAnio, renombrar_(mes.getName(), prev.fecha, corte));
  }
  if (prev.fecha.getTime() === corte.getTime()) return dia;
  return hija_(carpMes, renombrar_(dia.getName(), prev.fecha, corte));
}

function hija_(padre, nombre) {
  const it = padre.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : padre.createFolder(nombre);
}

// Cambia en un nombre de carpeta la fecha vieja por la nueva, respetando el formato (25-11-2026, 25 NOV, NOVIEMBRE, 11. NOVIEMBRE, 2026…)
function renombrar_(nombre, vieja, nueva) {
  const forma = d => {
    const dd = dosD_(d.getDate()), mm = dosD_(d.getMonth() + 1), y = String(d.getFullYear()), M = MESES[d.getMonth()];
    return [dd + '-' + mm + '-' + y, dd + '.' + mm + '.' + y, dd + '_' + mm + '_' + y, dd + mm + y, y + '-' + mm + '-' + dd,
      dd + '-' + mm + '-' + y.slice(2), dd + '.' + mm + '.' + y.slice(2), dd + '-' + M + '-' + y, dd + ' ' + M + ' ' + y, dd + ' DE ' + M,
      dd + '-' + M, dd + ' ' + M, dd + '-' + M.slice(0, 3), dd + ' ' + M.slice(0, 3), dd + '-' + mm, dd + '.' + mm,
      mm + ' ' + M, mm + '. ' + M, mm + '.' + M, mm + '-' + M, mm + '_' + M, M, M.slice(0, 3), mm, y];
  };
  const a = forma(vieja), b = forma(nueva), N = nombre.toUpperCase();
  for (let i = 0; i < a.length; i++) {
    const pos = N.indexOf(a[i]);
    if (pos < 0) continue;
    const orig = nombre.substr(pos, a[i].length);
    let nuevo = b[i];
    if (orig === orig.toLowerCase()) nuevo = nuevo.toLowerCase();
    else if (orig !== orig.toUpperCase()) nuevo = nuevo.toLowerCase().replace(/(^|[\s._-])([a-záéíóú])/g, (m0, s, c) => s + c.toUpperCase());
    return nombre.substr(0, pos) + nuevo + nombre.substr(pos + a[i].length);
  }
  return dosD_(nueva.getDate()) + '-' + dosD_(nueva.getMonth() + 1) + '-' + nueva.getFullYear();
}

// ---------- Correo (opción D): la página NO crea borrador. Arma el enlace que abre "Redactar" en Gmail con la cuenta de
// TRÁMITES PV (si está abierta en el navegador) con destinatarios, asunto y cuerpo, y lista los archivos a descargar y adjuntar.
// San Miguel va aparte: asunto "LIBERACIONES SAN MIGUEL …" y sus propios destinatarios.
function datosCorreo_(corte, archivos, sanMiguel) {
  let to = String((sanMiguel ? CONFIG.PARA_SAN_MIGUEL : CONFIG.PARA) || '').trim();
  let cc = String((sanMiguel ? CONFIG.CC_SAN_MIGUEL : CONFIG.CC) || '').trim();
  // Asunto como lo mandan en Post Venta: "LIBERACIONES 09 DE DICIEMBRE 2026"
  let asunto = 'LIBERACIONES ' + (sanMiguel ? 'SAN MIGUEL ' : '') + dosD_(corte.getDate()) + ' DE ' + MESES[corte.getMonth()] + ' ' + corte.getFullYear();
  if (CONFIG.MODO_PRUEBA) { asunto = 'PRUEBA ' + asunto; to = ''; cc = ''; }
  const saludoA = String(CONFIG.SALUDO_A || '').trim();
  const cuerpo = 'Hola buen día' + (saludoA ? ', ' + saludoA : '') + '. Con el gusto de saludarle!\n\n' +
    'Enviamos la relación de los lotes que han sido cancelados de CIUDAD MADERAS' + (sanMiguel ? ' SAN MIGUEL DE ALLENDE' : '') +
    ' a la fecha; anexo los convenios de terminación de la venta.\n\n' +
    'Quedamos a sus órdenes.\n\n' +
    'Saludos Cordiales';
  const de = String(CONFIG.CORREO_REMITENTE || '').trim();
  return { asunto: asunto, cuerpo: cuerpo, para: to, cc: cc, de: de, archivos: archivos || [], sanMiguel: !!sanMiguel };
}

// Lo llama la página para bajar cada archivo a la computadora (uno por uno).
function descargarArchivo(id) {
  const f = DriveApp.getFileById(id), b = f.getBlob();
  return { nombre: f.getName(), mime: b.getContentType() || 'application/octet-stream', b64: Utilities.base64Encode(b.getBytes()) };
}

// ================================================================== Drive REST (sin servicios avanzados)
function api_(url, o) {
  const r = UrlFetchApp.fetch(url, Object.assign({ muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }, o || {}));
  if (r.getResponseCode() >= 300) throw new Error('Drive respondió ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 300));
  return r;
}
function metaDrive_(id) { return JSON.parse(api_('https://www.googleapis.com/drive/v3/files/' + id + '?supportsAllDrives=true&fields=modifiedTime,headRevisionId').getContentText()); }
function copiarComoSheets_(id, nombre) {
  return JSON.parse(api_('https://www.googleapis.com/drive/v3/files/' + id + '/copy?supportsAllDrives=true&fields=id', {
    method: 'post', contentType: 'application/json', payload: JSON.stringify({ name: nombre, mimeType: MimeType.GOOGLE_SHEETS }) }).getContentText()).id;
}
function exportarXlsx_(id) {
  return api_('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=' + encodeURIComponent('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')).getBlob();
}
function guardarVersion_(id, rev) {
  if (!rev) return;
  try { api_('https://www.googleapis.com/drive/v3/files/' + id + '/revisions/' + rev, { method: 'patch', contentType: 'application/json', payload: JSON.stringify({ keepForever: true }) }); } catch (e) { }
}
function subirXlsx_(id, blob) {
  api_('https://www.googleapis.com/upload/drive/v3/files/' + id + '?uploadType=media&supportsAllDrives=true',
    { method: 'patch', contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', payload: blob.getBytes() });
}
function buscarPestana_(ss, nombre) {
  const n = s => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().trim();
  return ss.getSheets().find(s => n(s.getName()) === n(nombre)) || null;
}

// ================================================================== utilidades
function txt_(v) { return String(v === null || v === undefined ? '' : v).replace(/\s+/g, ' ').trim(); }
function llave_(v) { return String(v || '').replace(/\s+/g, '').toUpperCase(); }
function dosD_(n) { return ('0' + n).slice(-2); }
function fmt_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy'); }
function iso_(s) { const m = String(s).match(/(\d{4})-(\d{2})-(\d{2})/); return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])); }
function numOTexto_(v) { const s = txt_(v); return /^\d+$/.test(s) ? Number(s) : s; }
function palabras_(s) {
  const vac = ['DE', 'LA', 'DEL', 'LOS', 'LAS', 'Y', 'SIN', 'ESPECIFICAR'];
  return new Set((String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().match(/[A-Z]{2,}/g) || []).filter(x => vac.indexOf(x) < 0));
}
function parecido_(a, b) {
  const pa = palabras_(a), pb = palabras_(b);
  if (!pa.size || !pb.size) return 0;
  let n = 0; pa.forEach(x => { if (pb.has(x)) n++; });
  return n / Math.min(pa.size, pb.size);
}
function superficie_(v) {
  if (typeof v === 'number') return v;
  let s = txt_(v).toLowerCase().replace('m2', '').replace('m²', '').trim();
  s = (s.indexOf(',') >= 0 && s.indexOf('.') < 0 && s.split(',').pop().length === 2) ? s.replace(',', '.') : s.replace(/,/g, '');
  const n = Number(s); return isNaN(n) ? txt_(v) : n;
}

// ================================================================== página
const HTML = `<!DOCTYPE html><html><head><base target="_top">
<meta charset="utf-8">
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
 :root{--pri:#4f46e5;--pri2:#eef2ff;--verde:#059669;--verde2:#ecfdf5;--ambar:#d97706;--ambar2:#fffbeb;--rojo:#dc2626;--rojo2:#fef2f2;
       --tinta:#1f2937;--suave:#6b7280;--borde:#e5e7eb;--fondo:#f6f7fb}
 *{box-sizing:border-box}
 body{font-family:'Inter',Arial,sans-serif;font-size:13px;color:var(--tinta);margin:0;padding:24px;background:var(--fondo);min-height:100vh}
 .card{background:#fff;border-radius:14px;box-shadow:0 1px 3px rgba(16,24,40,.06),0 1px 2px rgba(16,24,40,.04);padding:18px 22px;margin-bottom:16px;border:1px solid var(--borde)}
 .hero{display:flex;align-items:center;gap:14px;flex-wrap:wrap}
 .logo{width:44px;height:44px;border-radius:12px;background:var(--pri);color:#fff;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:16px}
 h1{margin:0;font-size:20px;font-weight:700}
 h3{margin:2px 0 12px;font-size:15px;font-weight:700}
 .gris{color:var(--suave);font-size:12px}
 .pasos{display:flex;gap:6px;flex-wrap:wrap;margin-left:auto;font-size:12px;color:var(--suave);align-items:center}
 .paso b{background:var(--pri2);color:var(--pri);border-radius:50%;display:inline-block;width:20px;height:20px;text-align:center;line-height:20px;margin-right:6px;font-size:11px}
 .flecha{color:#d1d5db;margin:0 4px}
 .barra{display:flex;gap:14px;align-items:flex-end;flex-wrap:wrap}
 .campo{display:flex;flex-direction:column;gap:5px;font-weight:600;font-size:12px;color:var(--suave)}
 input,select{font-family:inherit;font-size:12.5px;padding:7px 10px;border:1px solid #d1d5db;border-radius:8px;background:#fff;color:var(--tinta);outline:none;transition:.15s}
 input:focus,select:focus{border-color:var(--pri);box-shadow:0 0 0 3px var(--pri2)}
 button{font-family:inherit;font-weight:600;background:var(--pri);color:#fff;border:0;border-radius:8px;padding:9px 18px;font-size:13px;cursor:pointer;transition:.15s}
 button:hover{background:#4338ca} button:disabled{background:#c7cad1;cursor:default}
 button.sec{background:#fff;color:var(--tinta);border:1px solid #d1d5db} button.sec:hover{background:#f9fafb} .leg{margin:5px 0;padding:4px 6px;border-left:3px solid #c7d2fe;background:#f5f7ff;font-size:11.5px} .leg .conv{font-weight:600} .copiar{display:flex;gap:8px;align-items:flex-start;margin:4px 0} .copiar label{width:62px;padding-top:6px;font-weight:600;font-size:12px} .copiar input,.copiar textarea{flex:1;font:inherit;font-size:12.5px;padding:5px 7px;border:1px solid #d1d5db;border-radius:6px;background:#fff;resize:vertical} .correo{border:1px solid #e5e7eb;border-radius:8px;padding:10px 12px;margin:10px 0;background:#fafafa} .correo h4{margin:0 0 4px}
 button.grande{font-size:14px;padding:11px 28px}
 .aviso{background:var(--ambar2);border:1px solid #fde68a;color:#92400e;border-radius:10px;padding:10px 14px;margin:0 0 16px}
 .aviso.err{background:var(--rojo2);border-color:#fecaca;color:#991b1b}
 .ok{color:var(--verde);font-weight:600}.err{color:var(--rojo);font-weight:600}
 .estado{min-height:22px;line-height:1.7}
 .spin{display:inline-block;width:13px;height:13px;border:2px solid var(--pri2);border-top-color:var(--pri);border-radius:50%;animation:gira .8s linear infinite;vertical-align:-2px;margin-right:6px}
 @keyframes gira{to{transform:rotate(360deg)}}
 .stats{display:flex;gap:10px;flex-wrap:wrap;margin-top:14px}
 .stat{border:1px solid var(--borde);border-radius:10px;padding:10px 16px;font-weight:700;font-size:20px;min-width:120px;background:#fff}
 .stat small{display:block;font-size:11.5px;font-weight:500;color:var(--suave);margin-top:2px}
 .stat i{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px;vertical-align:1px}
 .tablaWrap{overflow:auto;max-height:70vh;border-radius:10px;border:1px solid var(--borde)}
 table{border-collapse:separate;border-spacing:0;width:100%}
 th{background:#f9fafb;color:var(--suave);text-align:left;padding:10px 8px;font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.03em;position:sticky;top:0;z-index:1;border-bottom:1px solid var(--borde);white-space:nowrap}
 td{border-bottom:1px solid #f1f2f4;padding:10px 8px;vertical-align:top;font-size:12px;background:#fff}
 tr.LIBERAR>td:first-child{box-shadow:inset 3px 0 var(--verde)} tr.REVISAR>td:first-child{box-shadow:inset 3px 0 var(--ambar)} tr.NOLIBERAR>td:first-child{box-shadow:inset 3px 0 var(--rojo)}
 tr:hover>td{background:#fafafa}
 .pill{display:inline-block;border-radius:999px;padding:2px 9px;font-weight:600;font-size:11px;white-space:nowrap}
 .p-LIBERAR{background:var(--verde2);color:var(--verde)}.p-REVISAR{background:var(--ambar2);color:var(--ambar)}.p-NOLIBERAR{background:var(--rojo2);color:var(--rojo)}
 .lote{font-weight:700;font-size:12.5px;white-space:nowrap}
 td:nth-child(3),td:nth-child(4){min-width:150px}
 .obs{max-width:240px;max-height:52px;overflow:hidden;color:var(--suave);cursor:help}
 .subir{display:inline-block;background:#fff;color:var(--pri);border:1px dashed #a5b4fc;border-radius:8px;padding:6px 12px;font-weight:600;cursor:pointer;white-space:nowrap;transition:.15s}
 .subir:hover{background:var(--pri2)} .subir input{display:none}
 .mini{margin-top:6px;font-size:11.5px}
 select.si{border-color:#6ee7b7;background:var(--verde2)} select.no{border-color:#fca5a5;background:var(--rojo2)}
 .panel{border-radius:10px;padding:12px 14px;margin:2px 0 6px;border:1px solid var(--borde);background:#fafafa}
 .panel.LIBERAR{border-color:#a7f3d0;background:#f6fdf9} .panel.NOLIBERAR{border-color:#fecaca;background:#fffafa}
 .chips{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:8px;margin:10px 0}
 .chk{background:#fff;border-radius:8px;padding:8px 11px;border:1px solid var(--borde)}
 .chk .t{font-weight:600;font-size:12px} .chk .v{font-size:11.5px;color:var(--suave);margin-top:3px;line-height:1.5}
 .chk .v b{font-weight:600;color:#9ca3af;font-size:10px;text-transform:uppercase;margin-right:4px}
 .ic{display:inline-block;width:16px;height:16px;border-radius:50%;color:#fff;font-size:10px;text-align:center;line-height:16px;margin-right:6px;font-weight:700}
 .ic.bien{background:var(--verde)} .ic.mal{background:var(--rojo)} .ic.duda{background:var(--ambar)}
 .chk.mal{border-color:#fca5a5} .chk.duda{border-color:#fde68a}
 .res p{border:1px solid var(--borde);border-radius:10px;padding:10px 14px;margin:8px 0}
 a{color:var(--pri);font-weight:600;text-decoration:none} a:hover{text-decoration:underline}
a.ir{display:inline-block;white-space:nowrap;background:var(--pri);color:#fff;border-radius:7px;padding:5px 11px;font-size:12px}
a.ir:hover{background:#4338ca;text-decoration:none}
tr.hecho td{background:#f3f4f6;color:#9ca3af} tr.hecho a.ir{background:#c7cad1}
td.sug{font-weight:700;background:#fef9c3}
tr.rechazo td{color:#dc2626} tr.rechazo td.sug{color:#dc2626}
a.irk{display:inline-block;margin-top:6px;font-size:12px;border:1px solid var(--pri);border-radius:7px;padding:3px 9px}
a.irk:hover{background:var(--pri);color:#fff;text-decoration:none}
 .fondo{position:fixed;inset:0;background:rgba(17,24,39,.4);display:none;align-items:center;justify-content:center;z-index:9}
 .modal{background:#fff;border-radius:14px;padding:22px 24px;max-width:480px;width:92%;box-shadow:0 20px 50px rgba(0,0,0,.18)}
 .modal .acc{display:flex;gap:10px;justify-content:flex-end;margin-top:18px}
 .lista{background:#f9fafb;border:1px solid var(--borde);border-radius:8px;padding:8px 12px;margin-top:8px;font-size:12px}
 .vacio{text-align:center;padding:30px 10px;font-size:14px;font-weight:600}
</style></head><body>

<div class="card hero">
 <div class="logo">LL</div>
 <div><h1>Liberación de lotes</h1><div class="gris" id="quien">Cargando…</div></div>
 <div class="pasos"><span class="paso"><b>1</b>Buscar pendientes</span><span class="flecha">›</span><span class="paso"><b>2</b>Subir convenios</span><span class="flecha">›</span><span class="paso"><b>3</b>Registrar el corte</span></div>
</div>
<div id="prueba" class="aviso" style="display:none"><b>Modo prueba:</b> los pendientes salen de la COPIA del KARDEX, se escribe en la COPIA de LIBERACIONES PV, el Formato se guarda junto a la copia y el correo se abre sin destinatarios y con "PRUEBA" en el asunto.</div>

<div class="card">
 <div class="barra">
  <label class="campo">Fecha del corte <input type="date" id="corte"></label>
  <label class="campo">Encargado (KARDEX col. CE) <input id="encargado" size="10" placeholder="BERE"></label>
  <label class="campo">Iniciales (correo) <input id="iniciales" size="5" placeholder="BF"></label>
  <button class="sec" id="btnCargar" onclick="cargar()">Buscar pendientes</button>
  <button class="sec" id="btnCopia" onclick="actualizarCopias()" style="${CONFIG.MODO_PRUEBA ? '' : 'display:none'}" title="Solo en modo prueba">Traer datos de los originales a las copias</button>
 </div>
 <div class="estado" style="margin-top:12px" id="estado"></div>
 <div id="stats"></div>
</div>

<div id="tabla"></div>
<div style="text-align:center;margin:6px 0 18px"><button class="grande" id="btnReg" onclick="registrar()" style="display:none">Registrar corte</button></div>
<div id="res"></div>

<div class="fondo" id="fondo"><div class="modal"><div id="mTxt"></div>
 <div class="acc"><button class="sec" onclick="cerrarModal()">Cancelar</button><button id="mOk">Registrar</button></div></div></div>

<script>
var filas = [], PESTANAS = ${JSON.stringify(PESTANAS_PV)};
var ETQ = {LIBERAR:'Liberar', REVISAR:'Revisar', NOLIBERAR:'No liberar'};
function $(i){return document.getElementById(i);}
function srv(fn,a){return new Promise(function(ok,mal){google.script.run.withSuccessHandler(ok).withFailureHandler(mal)[fn](a);});}
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function cargando(t){return '<span class="spin"></span>'+esc(t);}
function clase(d){return String(d||'').replace(' ','');}
['encargado','iniciales'].forEach(function(k){ $(k).value = localStorage.getItem(k)||''; $(k).onchange=function(){localStorage.setItem(k,$(k).value);}; });
$('corte').value = new Date(Date.now()-new Date().getTimezoneOffset()*60000).toISOString().slice(0,10);
cargar();

function actualizarCopias(){
  modal('<h3>Actualizar las copias</h3>Las copias del <b>KARDEX</b> y de <b>LIBERACIONES PV</b> se van a reemplazar con lo que tienen hoy los originales. <b>Lo que hayas escrito en las copias se pierde.</b> Los originales no se tocan.', function(){
    $('btnCopia').disabled=true; $('btnCargar').disabled=true;
    $('estado').innerHTML=cargando('Copiando los originales a las copias… (1 a 2 minutos)');
    srv('actualizarCopias').then(function(r){
      $('btnCopia').disabled=false; $('btnCargar').disabled=false;
      $('estado').innerHTML=(r.hechos.length?'<span class="ok">✓ Copias actualizadas:</span> '+esc(r.hechos.join(', '))+' · '+esc(r.hora)+'. Ahora da clic en <b>Buscar pendientes</b>.':'')
        +(r.errores.length?'<div class="err">No se pudo: '+esc(r.errores.join(' · '))+'</div>':'');
    }).catch(function(e){ $('btnCopia').disabled=false; $('btnCargar').disabled=false; $('estado').innerHTML='<span class="err">Error: '+esc(e.message)+'</span>'; });
  });
}

function cargar(){
  $('btnCargar').disabled=true; $('btnReg').style.display='none'; $('res').innerHTML=''; $('tabla').innerHTML=''; $('stats').innerHTML='';
  $('estado').innerHTML=cargando('Leyendo KARDEX e INVENTARIO… (tarda 1 a 2 minutos)');
  srv('cargarCorte').then(function(d){
    filas=d.filas; legalarioError=d.legalarioError||''; $('quien').textContent=d.usuario; $('prueba').style.display=d.prueba?'block':'none';
    $('estado').innerHTML = filas.length ? '<b>'+filas.length+'</b> folio(s) pendientes. Revisa cada uno, sube su convenio y da clic en <b>Registrar corte</b>.'
      + (d.legalarioError ? '<br><span class="err">'+esc(d.legalarioError)+'</span>' : '')
      + (d.faltanInv.length ? '<br><span class="err">Al INVENTARIO le faltan columnas: '+d.faltanInv.join(', ')+' (gerente/asesor saldrán como POSTVENTA).</span>' : '')
      : '';
    if(!filas.length) $('tabla').innerHTML='<div class="card vacio">No hay folios pendientes<br><span class="gris">(con fecha de correo de PV y sin fecha de liberación)</span></div>';
    pintar(); $('btnCargar').disabled=false;
  }).catch(function(e){ $('estado').innerHTML='<span class="err">Error: '+esc(e.message)+'</span>'; $('btnCargar').disabled=false; });
}

var legalarioError='';
// Trámites de Legalario del mismo folio (todas las filas; el convenio de terminación va en negritas)
function legalarioHtml(f){
  if(legalarioError) return '<div class="leg gris">Legalario: sin acceso a la hoja</div>';
  if(!f.legalario||!f.legalario.length) return '<div class="leg gris">Legalario: folio no encontrado</div>';
  return '<div class="leg"><b>Legalario</b> · folio '+esc(f.legalario[0].folio)+f.legalario.map(function(t){
    return '<div'+(t.convenio?' class="conv"':'')+'>'+esc(t.nombre||'(sin nombre)')+' <span class="gris">· '+esc(t.tipo)+(t.estatus?' · '+esc(t.estatus):'')+(t.convenio?' · convenio':'')+'</span></div>';
  }).join('')+'</div>';
}

function pintar(){
  if(!filas.length){return;}
  var n={LIBERAR:0,REVISAR:0,NOLIBERAR:0}; filas.forEach(function(f){n[clase(f.decision)]=(n[clase(f.decision)]||0)+1;});
  $('stats').innerHTML='<div class="stats"><div class="stat">'+filas.length+'<small>Pendientes</small></div>'
    +'<div class="stat">'+n.LIBERAR+'<small><i style="background:var(--verde)"></i>Liberar</small></div>'
    +'<div class="stat">'+n.REVISAR+'<small><i style="background:var(--ambar)"></i>Revisar</small></div>'
    +'<div class="stat">'+n.NOLIBERAR+'<small><i style="background:var(--rojo)"></i>No liberar</small></div></div>';
  var h='<div class="card" style="padding:12px"><div class="tablaWrap"><table><tr><th>Propuesta</th><th>Lote / folio</th><th>Titular KARDEX</th><th>En CRM</th><th>Convenio firmado</th><th>¿Libera?</th><th>Motivo si NO</th><th>Pestaña</th><th>Fecha rescisión</th><th>Observaciones (KARDEX col. V)</th></tr>';
  filas.forEach(function(f,i){
    var lib = f.decision==='LIBERAR'?'SI':(f.decision==='NO LIBERAR'?'NO':'');
    f.libera=lib; f.motivoNo = lib==='NO'?f.motivo:'';
    var c=clase(f.decision);
    h+='<tr class="'+c+'"><td><span class="pill p-'+c+'">'+(ETQ[c]||esc(f.decision))+'</span><div class="gris" style="margin-top:5px">'+esc(f.motivo)+'</div></td>'
     +'<td><span class="lote">'+esc(f.lote)+'</span><div class="gris">Folio '+esc(f.folio)+' · fila '+esc(f.filaKardex)+' · '+esc(f.tramite)+'<br>Correo PV: '+esc(f.by)+'</div>'+legalarioHtml(f)+'<a class="irk" href="'+esc(f.urlKardex)+'" target="_blank">'+(f.urlKardex.indexOf('#')>0?'Ver en KARDEX ↗':'Abrir KARDEX (ve a CANCELACIONES, fila '+esc(f.filaKardex)+') ↗')+'</a></td>'
     +'<td>'+esc(f.titular)+'</td><td>'+esc(f.crmCliente)+(f.crmCopro&&f.crmCopro!=='SIN ESPECIFICAR'?' / '+esc(f.crmCopro):'')+'<div class="gris">'+esc(f.crmEstatus)+' · parecido '+f.parecido+'%</div></td>'
     +'<td><label class="subir">Subir convenio<input type="file" accept="application/pdf,image/*" onchange="subirConvenio('+i+',this)"></label><div id="est'+i+'" class="mini gris"></div></td>'
     +'<td><select id="lib'+i+'" class="'+(lib==='SI'?'si':lib==='NO'?'no':'')+'" onchange="filas['+i+'].libera=this.value;this.className=this.value===\\'SI\\'?\\'si\\':this.value===\\'NO\\'?\\'no\\':\\'\\'"><option value=""'+(lib===''?' selected':'')+'>—</option><option'+(lib==='SI'?' selected':'')+'>SI</option><option'+(lib==='NO'?' selected':'')+'>NO</option></select></td>'
     +'<td><input id="mot'+i+'" size="18" value="'+esc(f.motivoNo)+'" onchange="filas['+i+'].motivoNo=this.value"></td>'
     +'<td><select onchange="filas['+i+'].destino=this.value;this.className=this.value?\\'\\':\\'no\\'"'+(f.destino?'':' class="no"')+'>'+(f.destino?'':'<option value="" selected>— elige —</option>')+PESTANAS.map(function(p){return '<option'+(p===f.destino?' selected':'')+'>'+p+'</option>';}).join('')+'</select></td>'
     +'<td><input id="frs'+i+'" type="date" onchange="filas['+i+'].frs=this.value"></td>'
     +'<td><div class="obs" title="'+esc(f.obs)+'">'+esc(f.obs)+'</div></td></tr>'
     +'<tr id="chk'+i+'" style="display:none"><td colspan="10" style="background:#fff"></td></tr>';
  });
  $('tabla').innerHTML=h+'</table></div></div>'; $('btnReg').style.display='inline-block';
}

function subirConvenio(i, input){
  var file=input.files[0]; if(!file) return;
  var est=$('est'+i); est.className='mini gris'; est.innerHTML=cargando('Leyendo… (si es escaneado se aplica OCR, ~30 s)');
  var lector=new FileReader();
  lector.onload=function(){
    var b64=String(lector.result).split(',')[1];
    srv('analizarConvenio',{nombre:file.name,mime:file.type,b64:b64,fila:filas[i]}).then(function(r){
      var f=filas[i]; f.pdfId=r.fileId;
      if(r.fecha){ f.frs=r.fecha; $('frs'+i).value=r.fecha; }
      var malos=r.checks.filter(function(c){return c.ok===false;});
      var h='<div class="panel '+(malos.length?'NOLIBERAR':'LIBERAR')+'"><b class="'+(malos.length?'err':'ok')+'">'+(malos.length?malos.length+' dato(s) no coinciden':'Todos los datos coinciden')+'</b>'
        +'<span class="gris"> · '+(r.legalario?'Legalario · ':'')+esc(r.tipo||'')+' · Fecha de rescisión: </span><b>'+(r.fecha?r.fecha.split('-').reverse().join('/'):'no encontrada, captúrala')+'</b>'
        +'<div class="chips">'+r.checks.map(function(c){
            var k=c.ok===true?'bien':(c.ok===false?'mal':'duda'), ic=c.ok===true?'✓':(c.ok===false?'✕':'!');
            return '<div class="chk '+k+'"><div class="t"><span class="ic '+k+'">'+ic+'</span>'+esc(c.campo)+'</div><div class="v"><b>Convenio</b>'+esc(c.convenio)+'<br><b>Sistema</b>'+esc(c.sistema)+'</div></div>';
          }).join('')+'</div>'
        +'<span class="gris">Leído con: '+esc(r.metodo)+(r.faltan&&r.faltan.length?' · <span class="err">No se pudo leer: '+esc(r.faltan.join(', '))+' (revisar a mano)</span>':'')
        +' · <span class="ic duda" style="width:13px;height:13px;line-height:13px;font-size:9px;margin:0 3px 0 0">!</span>sin dato para comparar o desarrollo nuevo; revisar a mano.</span></div>';
      var tr=$('chk'+i); tr.style.display=''; tr.cells[0].innerHTML=h;
      if(malos.length){
        f.libera='NO'; $('lib'+i).value='NO'; $('lib'+i).className='no';
        f.motivoNo='CONVENIO NO COINCIDE ('+malos.map(function(c){return c.campo;}).join(', ')+'), REPORTAR A JURIDICO'; $('mot'+i).value=f.motivoNo;
        est.className='mini err'; est.textContent=malos.length+' dato(s) no coinciden';
      } else { est.className='mini ok'; est.textContent='✓ Convenio validado'; }
    }).catch(function(e){ est.className='mini err'; est.textContent='Error: '+e.message; });
  };
  lector.readAsDataURL(file);
}

function modal(html, alAceptar){
  $('mTxt').innerHTML=html; $('fondo').style.display='flex';
  $('mOk').onclick=function(){ cerrarModal(); alAceptar(); };
}
function cerrarModal(){ $('fondo').style.display='none'; }

function registrar(){
  var listas=filas.filter(function(f){return f.libera==='SI'||f.libera==='NO';});
  var sinDec=filas.filter(function(f){return !f.libera;}).map(function(f){return f.lote;});
  var sinFecha=listas.filter(function(f){return f.libera==='SI'&&!f.frs;}).map(function(f){return f.lote;});
  var sinPdf=listas.filter(function(f){return f.libera==='SI'&&!f.pdfId;}).map(function(f){return f.lote;});
  if(!listas.length){$('estado').innerHTML='<span class="err">Decide SI o NO en al menos un lote.</span>';return;}
  var sinPest=listas.filter(function(f){return !f.destino;}).map(function(f){return f.lote;});
  if(sinPest.length){$('estado').innerHTML='<span class="err">Elige la pestaña de LIBERACIONES PV para: '+esc(sinPest.join(', '))+'</span>';return;}
  var nSi=listas.filter(function(f){return f.libera==='SI';}).length;
  var msg='<h3>Registrar corte</h3>Se registrarán <b>'+listas.length+'</b> lote(s): <b>'+nSi+'</b> liberados y <b>'+(listas.length-nSi)+'</b> no liberados.';
  if(sinFecha.length) msg+='<div class="lista"><b>Sin fecha de rescisión:</b> '+esc(sinFecha.join(', '))+'</div>';
  if(sinPdf.length) msg+='<div class="lista"><b>Sin convenio</b> (no irá adjunto al correo): '+esc(sinPdf.join(', '))+'</div>';
  if(sinDec.length) msg+='<div class="lista"><b>Se omiten</b> (sin decisión): '+esc(sinDec.join(', '))+'</div>';
  modal(msg, enviarRegistro.bind(null, listas));
}

function enviarRegistro(listas){
  $('btnReg').disabled=true; $('estado').innerHTML=cargando('Registrando en LIBERACIONES PV, creando el Formato y preparando el correo…');
  srv('registrarCorte',{corte:$('corte').value,encargado:$('encargado').value,iniciales:$('iniciales').value,filas:listas}).then(function(r){
    var h='<div class="card res"><h3>Resultado</h3>';
    if(r.errores.length) h+='<div class="aviso err">'+r.errores.map(esc).join('<br>')+'</div>';
    if(r.pv) h+='<p><span class="ok">✓</span> <b>LIBERACIONES PV:</b> '+r.pv.detalle.length+' fila(s) agregadas. <a href="'+r.pv.url+'" target="_blank">Abrir ↗</a>'
      +(r.pv.duplicadas.length?' <span class="gris">(ya existían: '+esc(r.pv.duplicadas.join(', '))+')</span>':'')+'</p>';
    (r.formatos||[]).forEach(function(fo){ h+='<p><span class="ok">✓</span> <b>Formato:</b> <a href="'+fo.url+'" target="_blank">'+esc(fo.nombre)+'</a> en la carpeta <a href="'+fo.carpetaUrl+'" target="_blank">'+esc(fo.carpeta)+'</a> <span class="gris">(plantilla: '+esc(fo.plantilla)+')</span></p>'; });
    if(r.pdfs&&r.pdfs.length) h+='<p><span class="ok">✓</span> <b>Convenios guardados</b> en la carpeta del día: '+r.pdfs.map(esc).join(', ')+'</p>';
    if(r.faltanPdfs&&r.faltanPdfs.length) h+='<p class="err">Sin convenio (adjúntalo a mano al correo): '+esc(r.faltanPdfs.join(', '))+'</p>';
    correos=r.correos||[];
    correos.forEach(function(c,ci){
      h+='<div class="correo"><h4>✉ Correo'+(c.sanMiguel?' de San Miguel':'')+': '+esc(c.asunto)+'</h4>'
        +'<p class="gris" style="margin:0 0 8px">De: <b>'+esc(c.de||'(tu cuenta actual)')+'</b> · Para: '+esc(c.para||'(escríbelo en el correo)')+(c.cc?' · CC: '+esc(c.cc):'')+'</p>'
        +'<p style="margin:0 0 6px"><b>1.</b> <button class="sec" id="bd'+ci+'" onclick="descargarTodos('+ci+')">⬇ Descargar todos ('+c.archivos.length+')</button> <span id="ed'+ci+'" class="gris">Si Chrome pregunta, da clic en <b>Permitir</b> descargar varios archivos. Si alguno no llega a Descargas, bájalo con su botón ⬇.</span></p>'
        +'<ul class="gris" style="margin:0 0 8px 18px;list-style:none;padding:0">'+c.archivos.map(function(a,ai){return '<li style="margin:3px 0"><button class="sec" style="padding:2px 8px" onclick="bajarUno('+ci+','+ai+')">⬇</button> <span id="ad'+ci+'_'+ai+'">'+esc(a.nombre)+'</span></li>';}).join('')+'</ul>'
        +'<p style="margin:0 0 6px"><b>2.</b> En el Gmail de <b>'+esc(c.de||'TRÁMITES PV')+'</b> da clic en <b>Redactar</b> y copia aquí cada parte:</p>'
        +(c.para?campoCopiar('Para',c.para,ci+'p',1):'')+(c.cc?campoCopiar('CC',c.cc,ci+'c',1):'')
        +campoCopiar('Asunto',c.asunto,ci+'a',1)+campoCopiar('Mensaje',c.cuerpo,ci+'m',9)
        +'<p style="margin:6px 0 0"><b>3.</b> Arrastra los archivos de tu carpeta <b>Descargas</b> al correo y envíalo. <span class="gris">Después bórralos de Descargas: llevan datos de clientes (la copia sigue en Drive).</span></p></div>';
    });
    h+='</div><div class="card"><h3>Anotar en el KARDEX (pestaña CANCELACIONES)</h3>'
      +'<p class="gris" style="margin:0 0 10px">Da clic en <b>Ir a la celda</b>: el KARDEX se abre en esa fila. Revisa que el folio coincida, escribe los datos y regresa aquí; la fila se marca en gris para que sepas cuáles llevas.</p>'
      +'<div class="tablaWrap"><table><tr><th></th><th>Folio</th><th>Lote</th><th>Fila</th><th>BZ Fecha correo lib. (sugerida)</th><th>CE Encargado</th><th>CF Estatus inventario</th><th>CG Observaciones</th></tr>'
      +r.kardex.map(function(k,j){return '<tr id="kx'+j+'" class="'+(k.libera==='NO'?'rechazo':'')+'"><td><a class="ir" href="'+esc(k.url)+'" target="_blank" onclick="document.getElementById(\\'kx'+j+'\\').className=\\'hecho\\'">Ir a la celda →</a>'+(k.libera==='NO'?'<div style="margin-top:4px;font-size:11px">No liberado: escríbelo en rojo</div>':'')+'</td>'
        +'<td>'+esc(k.folio)+'</td><td><b>'+esc(k.lote)+'</b></td><td>'+esc(k.fila)+'</td><td class="sug">'+esc(k.BZ)+'</td><td>'+esc(k.CE)+'</td><td>'+esc(k.CF)+'</td><td>'+esc(k.CG)+'</td></tr>';}).join('')+'</table></div></div>';
    $('res').innerHTML=h; $('estado').innerHTML='<span class="ok">✓ Listo.</span> Revisa el resultado abajo.'; $('btnReg').disabled=false;
    $('res').scrollIntoView({behavior:'smooth'});
  }).catch(function(e){ $('estado').innerHTML='<span class="err">Error: '+esc(e.message)+'</span>'; $('btnReg').disabled=false; });
}

// Baja los archivos de un correo uno por uno a la carpeta Descargas.
var correos=[];
// Caja de texto con botón "Copiar" (para pegar en Gmail)
function campoCopiar(etq,txt,id,lineas){
  var caja=lineas>1?'<textarea id="cp'+id+'" readonly rows="'+lineas+'">'+esc(txt)+'</textarea>':'<input id="cp'+id+'" readonly value="'+esc(txt)+'">';
  return '<div class="copiar"><label>'+etq+'</label>'+caja+'<button class="sec" data-id="'+id+'" onclick="copiar(this.getAttribute(&quot;data-id&quot;),this)">Copiar</button></div>';
}
function copiar(id,btn){
  var el=$('cp'+id), ok=function(){btn.textContent='✓ Copiado';setTimeout(function(){btn.textContent='Copiar';},2000);};
  el.focus(); el.select();
  var hecho=false; try{hecho=document.execCommand('copy');}catch(e){}
  if(hecho) ok();
  else if(navigator.clipboard) navigator.clipboard.writeText(el.value).then(ok,function(){btn.textContent='Ctrl+C';});
  else btn.textContent='Ctrl+C';
}
// Los archivos se traen del servidor y se guardan en memoria; así el botón ⬇ de cada uno descarga al instante
// (dentro del mismo clic, que Chrome nunca bloquea). Chrome sí puede bloquear en silencio las descargas automáticas
// seguidas de "Descargar todos": la página no puede saberlo, por eso no se marca como seguro que llegaron.
var cacheArch={};
function traer(ci,ai){
  var k=ci+'_'+ai, a=correos[ci].archivos[ai];
  if(cacheArch[k]) return Promise.resolve(cacheArch[k]);
  return srv('descargarArchivo',a.id).then(function(d){
    var bin=atob(d.b64), u=new Uint8Array(bin.length);
    for(var i=0;i<bin.length;i++) u[i]=bin.charCodeAt(i);
    cacheArch[k]={nombre:d.nombre, url:URL.createObjectURL(new Blob([u],{type:d.mime}))};
    return cacheArch[k];
  });
}
function guardar(f){
  var x=document.createElement('a'); x.href=f.url; x.download=f.nombre; document.body.appendChild(x); x.click(); x.remove();
}
function bajarUno(ci,ai){
  var li=$('ad'+ci+'_'+ai), k=ci+'_'+ai;
  if(cacheArch[k]){ guardar(cacheArch[k]); li.innerHTML='⬇ '+esc(cacheArch[k].nombre)+' <span class="gris">(revisa Descargas)</span>'; li.className='ok'; return; }
  li.innerHTML=cargando('Preparando '+correos[ci].archivos[ai].nombre+'…');
  traer(ci,ai).then(function(f){ guardar(f); li.innerHTML='⬇ '+esc(f.nombre)+' <span class="gris">(si no llegó a Descargas, da clic otra vez en ⬇)</span>'; li.className=''; })
    .catch(function(e){ li.innerHTML='✕ '+esc(correos[ci].archivos[ai].nombre)+' — '+esc(e.message); li.className='err'; });
}
function descargarTodos(ci){
  var c=correos[ci], ed=$('ed'+ci), ok=0, mal=[];
  $('bd'+ci).disabled=true;
  function sig(ai){
    if(ai>=c.archivos.length){
      $('bd'+ci).disabled=false;
      ed.className=mal.length?'err':'';
      ed.innerHTML=(mal.length?'No se pudieron preparar: '+esc(mal.join(', '))+' (bájalos desde la carpeta de Drive). ':'')+
        'Se enviaron '+ok+' archivo(s) a Descargas. <b>Revisa que estén todos:</b> si Chrome bloqueó alguno (ícono de descarga tachado junto a la barra de direcciones), '+
        'da clic en ese ícono → <b>Permitir siempre</b>, o baja los que falten con su botón ⬇.';
      return;
    }
    var a=c.archivos[ai], li=$('ad'+ci+'_'+ai);
    ed.className='gris'; ed.innerHTML=cargando('Descargando '+(ai+1)+' de '+c.archivos.length+'…');
    traer(ci,ai).then(function(f){
      guardar(f);
      li.innerHTML='⬇ '+esc(f.nombre); ok++;
      setTimeout(function(){sig(ai+1);},1200);
    }).catch(function(e){ mal.push(a.nombre); li.innerHTML='✕ '+esc(a.nombre)+' — '+esc(e.message); li.className='err'; sig(ai+1); });
  }
  sig(0);
}
</script></body></html>`;
