/**
 * MOVER INCIDENCIAS RESUELTAS
 * Archivo: SEGUIMIENTO DE INCIDENCIAS COMISIONES AGOS-SEP 2026.xlsx
 *
 * Cómo funciona:
 *  - En "INCIDENCIAS DE COMISIONES" (terrenos) e "INCIDENCIAS CASAS" (casas) se agrega
 *    una columna "RESUELTA" con lista desplegable (SÍ). Al marcar SÍ la fila se pinta
 *    de verde al instante (formato condicional).
 *  - Cada minuto (el mínimo que permite Google) este script revisa el archivo. Si cambió
 *    y lleva al menos SEGUNDOS_SIN_EDICION sin que nadie lo toque (si no, espera ahí
 *    mismo unos segundos en vez de esperar al siguiente minuto), busca las filas marcadas, las pasa a
 *    su pestaña de resueltas (columna por columna, por nombre de encabezado),
 *    verifica que se copiaron bien y las borra de las abiertas.
 *  - El archivo se sigue guardando como .xlsx con la misma liga.
 *  - Antes de guardar hace un respaldo y vuelve a revisar que nadie haya editado el
 *    archivo mientras corría; si alguien lo editó, no guarda nada y reintenta después.
 *
 *  - Si alguien escribe encima de un encabezado, lo restaura; si las columnas no coinciden,
 *    no mueve nada y deja el error en la Bitácora.
 *
 * Requisitos: Servicio avanzado "Drive API" (v3) activado.
 */

const CONFIG = {
  // Para probar, cambia este ID por el de una COPIA del archivo.
  // Archivo original. Copia de prueba: 1Pvhjq1TVMJCAnN6INy-jKD0Pd7o5RgHB
  FILE_ID: '1d2kXr4mvCJeDMyhHWBov1Rhdx6_p62Fu',
  ZONA: 'America/Mexico_City',
  SEGUNDOS_SIN_EDICION: 15,     // tiempo de calma antes de tocar el archivo
  ESPERA_MAXIMA_SEG: 25,        // si alguien está editando, cuánto espera dentro de la misma corrida
  MINUTOS_ENTRE_RESPALDOS: 60,  // respaldo completo como máximo una vez por hora (Drive además guarda versiones)
  DIAS_RESPALDO: 7,             // respaldos más viejos que esto se borran
  COLUMNA_MARCA: 'RESUELTA',
  VALOR_LISTA: 'SÍ',
  VALORES_MARCA: ['SI', 'SÍ', 'TRUE', 'VERDADERO', 'X'],
  COLOR_FONDO_MARCADA: '#D9EAD3',
  COLOR_TEXTO_MARCADA: '#274E13',
  PARES: [
    {
      nombre: 'TERRENOS',
      origen: 'INCIDENCIAS DE COMISIONES',
      destino: 'INCIDENCIAS RESUELTAS',
      filaEncabezado: 2,
      alias: {},                               // destino -> origen cuando el nombre cambia
      excluir: [],                             // columnas destino que se dejan vacías
      fechaResolucion: 'FECHA DE RESOLUCION',  // se llena con la fecha del día si está vacía
      // Encabezados correctos (A a N), iguales en las dos pestañas. Si alguien escribe encima
      // de uno, el script lo restaura y mueve el dato por su posición, sin perderlo.
      encabezados: ['FECHA DE CAPTURA', 'NOMBRE', 'PROYECTO', 'CONDOMINIO', 'LOTE', 'ID LOTE', 'CLIENTE',
        'ÁREA RESPONSABLE DE INCIDENCIA', 'TIPO DE INCIDENCIA', 'DESCRIPCIÓN DE INCIDENCIA',
        'COMENTARIOS DE INCIDENCIA', 'FECHA REPORTADA A ADMINISTRACIÓN', 'FECHA DE RESOLUCION',
        'ESTATUS DE INCIDENCIA']
    },
    {
      nombre: 'CASAS',
      origen: 'INCIDENCIAS CASAS',
      destino: 'RESUELTA CASAS',
      filaEncabezado: 1,
      alias: { 'FECHA': 'FECHA DE REPORTE' },
      excluir: ['FECHA REPORTADA', 'DIAS EN PANEL'],
      fechaResolucion: null
    }
  ]
};

const MIME_GSHEET = 'application/vnd.google-apps.spreadsheet';
const MIME_XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/* ===================== FUNCIONES PARA EJECUTAR A MANO ===================== */

/** 1) Ejecutar UNA vez: agrega la columna RESUELTA, su lista y el color verde. */
function prepararArchivo() {
  const meta = obtenerMeta_();
  const r = ejecutarSobreCopia_(meta, function (ss) {
    const logs = [];
    CONFIG.PARES.forEach(function (par) {
      const hoja = ss.getSheetByName(par.origen);
      if (!hoja) throw new Error('No existe la pestaña ' + par.origen);
      const hr = par.filaEncabezado;
      const enc = encabezados_(hoja, hr);
      if (enc.indexOf(norm_(CONFIG.COLUMNA_MARCA)) >= 0) {
        logs.push({ par: par.nombre, detalle: 'La columna RESUELTA ya existía' });
        return;
      }
      const col = enc.length + 1;
      const maxFilas = hoja.getMaxRows();
      hoja.getRange(hr, col - 1).copyTo(hoja.getRange(hr, col), { formatOnly: true });
      hoja.getRange(hr, col).setValue(CONFIG.COLUMNA_MARCA);
      hoja.setColumnWidth(col, 95);

      const datos = hoja.getRange(hr + 1, col, maxFilas - hr, 1);
      datos.setDataValidation(SpreadsheetApp.newDataValidation()
        .requireValueInList([CONFIG.VALOR_LISTA], true)
        .setAllowInvalid(false).build());
      datos.setHorizontalAlignment('center');

      const letra = columnaALetra_(col);
      const regla = SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=$' + letra + (hr + 1) + '="' + CONFIG.VALOR_LISTA + '"')
        .setBackground(CONFIG.COLOR_FONDO_MARCADA)
        .setFontColor(CONFIG.COLOR_TEXTO_MARCADA)
        .setRanges([hoja.getRange(hr + 1, 1, maxFilas - hr, col)])
        .build();
      const reglas = hoja.getConditionalFormatRules();
      reglas.unshift(regla);   // primero, para que gane sobre las reglas existentes
      hoja.setConditionalFormatRules(reglas);
      logs.push({ par: par.nombre, detalle: 'Columna RESUELTA agregada en ' + letra });
    });
    return { cambio: logs.some(function (l) { return l.detalle.indexOf('agregada') >= 0; }), logs: logs };
  });
  Logger.log(JSON.stringify(r));
}

/** 2) Ejecutar UNA vez: crea el disparador que corre cada minuto. */
function instalarDisparador() {
  quitarDisparador();
  ScriptApp.newTrigger('revisarIncidencias').timeBased().everyMinutes(1).create();
  Logger.log('Disparador instalado: revisarIncidencias cada minuto.');
}

/** Detiene la automatización. */
function quitarDisparador() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'revisarIncidencias') ScriptApp.deleteTrigger(t);
  });
}

/** Para probar a mano sin esperar el tiempo de calma. */
function revisarAhora() {
  revisarIncidencias_(true);
}

/* ===================== PROCESO AUTOMÁTICO ===================== */

function revisarIncidencias() {
  revisarIncidencias_(false);
}

function revisarIncidencias_(forzar) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    // Reparación única del 23/12/2026 (ver Reparacion_20261223.gs).
    if (typeof repararPendiente_ === 'function' && repararPendiente_(props)) return;
    let meta = obtenerMeta_();

    if (!forzar) {
      // Sin cambios desde la última revisión: no hay nada nuevo que mover.
      if (meta.modifiedTime === props.getProperty('ULTIMA_REVISADA')) return;
      // Alguien está editando: esperar aquí mismo a que el archivo esté en calma,
      // en lugar de esperar al siguiente minuto.
      const limite = Date.now() + CONFIG.ESPERA_MAXIMA_SEG * 1000;
      while (true) {
        const quieto = (Date.now() - new Date(meta.modifiedTime).getTime()) / 1000;
        if (quieto >= CONFIG.SEGUNDOS_SIN_EDICION) break;
        const falta = (CONFIG.SEGUNDOS_SIN_EDICION - quieto) * 1000 + 500;
        if (Date.now() + falta > limite) return;          // sigue editando: siguiente minuto
        Utilities.sleep(falta);
        meta = obtenerMeta_();
      }
    }

    ejecutarSobreCopia_(meta, moverTodas_);
  } catch (e) {
    registrarError_(e);
    if (forzar) throw e;   // en revisarAhora el error se ve en el registro de ejecución
  } finally {
    lock.releaseLock();
  }
}

function moverTodas_(ss) {
  let logs = [];
  CONFIG.PARES.forEach(function (par) {
    logs = logs.concat(moverResueltas_(ss, par));
  });
  return { cambio: logs.length > 0, logs: logs };
}

/**
 * Convierte una copia temporal a Hoja de Google, aplica `accion`, y si hubo cambios
 * reemplaza el contenido del .xlsx original (misma liga) después de respaldarlo.
 */
function ejecutarSobreCopia_(meta, accion) {
  const props = PropertiesService.getScriptProperties();
  const carpeta = carpetaTrabajo_();
  const tmp = Drive.Files.copy(
    { name: 'TMP ' + meta.name, mimeType: MIME_GSHEET, parents: [carpeta] },
    CONFIG.FILE_ID, { supportsAllDrives: true, fields: 'id' });

  try {
    const ss = SpreadsheetApp.openById(tmp.id);
    // La copia convertida puede quedar con otra zona horaria y la fecha de
    // resolución se recorrería un día; se fija la de México.
    ss.setSpreadsheetTimeZone(CONFIG.ZONA);
    const r = accion(ss);

    if (!r.cambio) {
      props.setProperty('ULTIMA_REVISADA', meta.modifiedTime);
      return r;
    }

    SpreadsheetApp.flush();
    const blob = exportarXlsx_(tmp.id, meta.name);

    // Última revisión: si alguien editó mientras corría, no se guarda nada.
    const meta2 = obtenerMeta_();
    if (meta2.modifiedTime !== meta.modifiedTime) {
      return { cambio: false, cancelado: true, logs: [] };
    }

    const ultimoResp = Number(props.getProperty('ULTIMO_RESPALDO') || 0);
    if (Date.now() - ultimoResp > CONFIG.MINUTOS_ENTRE_RESPALDOS * 60000) {
      Drive.Files.copy(
        { name: 'RESPALDO ' + ahora_('yyyy-MM-dd HHmmss') + ' ' + meta.name, parents: [carpeta] },
        CONFIG.FILE_ID, { supportsAllDrives: true, fields: 'id' });
      props.setProperty('ULTIMO_RESPALDO', String(Date.now()));
    }

    const actualizado = Drive.Files.update({}, CONFIG.FILE_ID, blob,
      { supportsAllDrives: true, fields: 'id,modifiedTime' });
    props.setProperty('ULTIMA_REVISADA', actualizado.modifiedTime);

    registrarMovimientos_(r.logs);
    const hoyTxt = ahora_('yyyy-MM-dd');
    if (props.getProperty('ULTIMA_LIMPIEZA') !== hoyTxt) {
      limpiarRespaldos_(carpeta);
      props.setProperty('ULTIMA_LIMPIEZA', hoyTxt);
    }
    return r;
  } finally {
    try { Drive.Files.remove(tmp.id, { supportsAllDrives: true }); } catch (e) { /* sin efecto */ }
  }
}

/** Mueve las filas marcadas de un par origen -> destino dentro de la copia temporal. */
function moverResueltas_(ss, par) {
  const hO = ss.getSheetByName(par.origen);
  const hD = ss.getSheetByName(par.destino);
  if (!hO || !hD) throw new Error('No existe la pestaña ' + (!hO ? par.origen : par.destino));
  const hr = par.filaEncabezado;

  let encO = encabezados_(hO, hr);
  const colMarca = encO.indexOf(norm_(CONFIG.COLUMNA_MARCA));
  if (colMarca < 0) return [];                     // aún no se ha preparado el archivo

  const ultO = ultimaFilaConDatos_(hO, hr, encO.length);
  if (ultO <= hr) return [];
  const valores = hO.getRange(hr + 1, 1, ultO - hr, encO.length).getValues();

  const marcadas = [], vacias = [];
  valores.forEach(function (fila, i) {
    if (!esMarca_(fila[colMarca])) return;
    const tieneDatos = fila.some(function (v, c) { return c !== colMarca && v !== '' && v !== null; });
    if (tieneDatos) marcadas.push(i); else vacias.push(i);
  });
  // Filas sin datos que solo tienen el SÍ: no se mueven, solo se les quita la marca.
  vacias.forEach(function (i) { hO.getRange(hr + 1 + i, colMarca + 1).clearContent(); });
  const avisoVacias = vacias.map(function (i) { return { par: par.nombre, vacia: true, fila: hr + 1 + i }; });
  if (!marcadas.length) return avisoVacias;

  // Si alguien escribió encima de un encabezado, se restaura antes de mover.
  const avisoEnc = restaurarEncabezados_(hO, hr, par).concat(restaurarEncabezados_(hD, hr, par));
  if (avisoEnc.length) encO = encabezados_(hO, hr);

  // Mapa columna destino -> columna origen (por nombre de encabezado)
  const encD = encabezados_(hD, hr);
  const excluir = par.excluir.map(norm_);
  const alias = {};
  Object.keys(par.alias).forEach(function (k) { alias[norm_(k)] = norm_(par.alias[k]); });
  const mapa = encD.map(function (h) {
    if (!h || excluir.indexOf(h) >= 0) return -1;
    return encO.indexOf(alias[h] || h);
  });
  validarMapa_(par, encO, encD, mapa, excluir, colMarca);   // si falta una columna, no se mueve nada

  const colFR = par.fechaResolucion ? encO.indexOf(norm_(par.fechaResolucion)) : -1;
  const ponerFecha = [];                           // filas nuevas a las que se les pone la fecha de hoy

  const nuevas = marcadas.map(function (i, x) {
    const f = valores[i];
    if (colFR >= 0 && (f[colFR] === '' || f[colFR] === null)) ponerFecha.push(x);
    return mapa.map(function (j) { return j < 0 ? '' : f[j]; });
  });

  // Escribir al final de la pestaña destino
  const ultD = ultimaFilaConDatos_(hD, hr, encD.length);
  const filaIni = ultD + 1;
  const n = nuevas.length;
  if (filaIni + n - 1 > hD.getMaxRows()) {
    hD.insertRowsAfter(hD.getMaxRows(), filaIni + n - 1 - hD.getMaxRows());
  }
  const rngD = hD.getRange(filaIni, 1, n, encD.length);
  if (ultD > hr) hD.getRange(ultD, 1, 1, encD.length).copyTo(rngD, { formatOnly: true });
  // Las listas desplegables del destino rechazan valores fuera de la lista y Apps Script
  // marca error (p. ej. "CONTRALORIA" capturado en TIPO CRÉDITO). Se quitan un momento,
  // se escriben los datos tal cual y se vuelven a poner (igual que al pegar a mano).
  const validaciones = rngD.getDataValidations();
  rngD.clearDataValidations();
  rngD.setValues(nuevas);
  rngD.setDataValidations(validaciones);
  if (colFR >= 0) {
    const colFRD = mapa.indexOf(colFR);
    if (colFRD >= 0) hD.getRange(filaIni, colFRD + 1, n, 1).setNumberFormat('dd/mm/yyyy');
  }
  SpreadsheetApp.flush();

  // Verificar que lo escrito es idéntico antes de borrar
  const leido = rngD.getValues();
  for (let r = 0; r < n; r++) {
    for (let c = 0; c < encD.length; c++) {
      if (clave_(leido[r][c]) !== clave_(nuevas[r][c])) {
        throw new Error('Verificación fallida en ' + par.destino + ' fila ' + (filaIni + r) +
          ', columna ' + columnaALetra_(c + 1) + '. No se movió nada.');
      }
    }
  }

  // Fecha de resolución: se escribe como número de serie (días), que no depende de la zona
  // horaria del archivo. Escrita como fecha quedaba a las 22:00 del día anterior.
  if (ponerFecha.length) {
    const colFRD = mapa.indexOf(colFR), serie = serieHoy_();
    ponerFecha.forEach(function (x) {
      hD.getRange(filaIni + x, colFRD + 1).setValue(serie).setNumberFormat('dd/mm/yyyy');
    });
    SpreadsheetApp.flush();
  }

  // Borrar de abiertas, de abajo hacia arriba y en bloques contiguos
  const desc = marcadas.slice().sort(function (a, b) { return b - a; });
  let k = 0;
  while (k < desc.length) {
    let fin = desc[k], ini = fin;
    while (k + 1 < desc.length && desc[k + 1] === ini - 1) { k++; ini = desc[k]; }
    hO.deleteRows(hr + 1 + ini, fin - ini + 1);
    k++;
  }

  const iLote = encO.indexOf('LOTE'), iId = encO.indexOf('ID LOTE'), iCli = encO.indexOf('CLIENTE');
  return avisoVacias.concat(avisoEnc, marcadas.map(function (i, x) {
    const f = valores[i];
    return {
      par: par.nombre, origen: par.origen, destino: par.destino,
      filaOrigen: hr + 1 + i, filaDestino: filaIni + x,
      lote: iLote >= 0 ? f[iLote] : '', idLote: iId >= 0 ? f[iId] : '', cliente: iCli >= 0 ? f[iCli] : ''
    };
  }));
}

/* ===================== AUXILIARES ===================== */

function obtenerMeta_() {
  return Drive.Files.get(CONFIG.FILE_ID,
    { supportsAllDrives: true, fields: 'id,name,mimeType,modifiedTime' });
}

function exportarXlsx_(id, nombre) {
  const url = 'https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx';
  const resp = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    throw new Error('No se pudo exportar a xlsx (HTTP ' + resp.getResponseCode() + ')');
  }
  return resp.getBlob().setName(nombre).setContentType(MIME_XLSX);
}

function encabezados_(hoja, fila) {
  const nc = hoja.getLastColumn();
  if (nc < 1) return [];
  const enc = hoja.getRange(fila, 1, 1, nc).getValues()[0].map(norm_);
  while (enc.length && !enc[enc.length - 1]) enc.pop();
  return enc;
}

function ultimaFilaConDatos_(hoja, filaEnc, nc) {
  const lr = hoja.getLastRow();
  if (lr <= filaEnc || nc < 1) return filaEnc;
  const v = hoja.getRange(filaEnc + 1, 1, lr - filaEnc, nc).getValues();
  for (let i = v.length - 1; i >= 0; i--) {
    if (v[i].some(function (x) { return x !== '' && x !== null; })) return filaEnc + 1 + i;
  }
  return filaEnc;
}

function norm_(s) {
  return String(s === null || s === undefined ? '' : s)
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/\s+/g, ' ').trim().toUpperCase();
}

function esMarca_(v) {
  if (v === true) return true;
  return CONFIG.VALORES_MARCA.map(norm_).indexOf(norm_(v)) >= 0;
}

function clave_(v) {
  if (v instanceof Date) return 'D' + v.getTime();
  if (v === null || v === undefined) return '';
  return String(v);
}

/** Fecha de hoy en México como número de serie de hoja de cálculo (días desde 30/12/1899). */
function serieHoy_() {
  const p = ahora_('yyyy-MM-dd').split('-').map(Number);
  return Math.round((Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 86400000);
}

/** Regresa a su texto original los encabezados que alguien cambió. Devuelve los avisos. */
function restaurarEncabezados_(hoja, fila, par) {
  if (!par.encabezados) return [];
  const actuales = encabezados_(hoja, fila);
  const esperados = par.encabezados.map(norm_);
  const avisos = [];
  // Columnas insertadas, borradas o cambiadas de lugar: no se adivina, se detiene.
  actuales.forEach(function (h, i) {
    const j = esperados.indexOf(h);
    if (j >= 0 && j !== i) {
      throw new Error('En ' + hoja.getName() + ' la columna "' + h + '" cambió de lugar (está en ' +
        columnaALetra_(i + 1) + '). No se movió nada.');
    }
  });
  esperados.forEach(function (h, i) {
    if (actuales[i] === h) return;
    if (actuales[i] === norm_(CONFIG.COLUMNA_MARCA)) {
      throw new Error('En ' + hoja.getName() + ' falta la columna "' + par.encabezados[i] + '". No se movió nada.');
    }
    hoja.getRange(fila, i + 1).setValue(par.encabezados[i]);
    avisos.push({ par: par.nombre, aviso: 'Encabezado restaurado en ' + hoja.getName() + ' ' +
      columnaALetra_(i + 1) + fila + ': decía "' + (actuales[i] || '') + '", debe decir "' + par.encabezados[i] + '"' });
  });
  return avisos;
}

/** Comprueba que ninguna columna con datos se quede sin copiar. Si falta alguna, detiene todo. */
function validarMapa_(par, encO, encD, mapa, excluir, colMarca) {
  const sinOrigen = encD.filter(function (h, i) { return h && excluir.indexOf(h) < 0 && mapa[i] < 0; });
  const sinDestino = encO.filter(function (h, i) {
    return h && i !== colMarca && excluir.indexOf(h) < 0 && mapa.indexOf(i) < 0;
  });
  if (sinOrigen.length || sinDestino.length) {
    throw new Error('Los encabezados de ' + par.origen + ' y ' + par.destino + ' no coinciden (' +
      sinOrigen.concat(sinDestino).join(', ') + '). Corrige el encabezado; no se movió nada.');
  }
}

function ahora_(fmt) {
  return Utilities.formatDate(new Date(), CONFIG.ZONA, fmt);
}

function columnaALetra_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function carpetaTrabajo_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('CARPETA_ID');
  if (id) {
    try { DriveApp.getFolderById(id).getName(); return id; } catch (e) { /* se recrea */ }
  }
  id = DriveApp.createFolder('Script incidencias comisiones - respaldos').getId();
  props.setProperty('CARPETA_ID', id);
  return id;
}

function bitacora_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('BITACORA_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id).getSheets()[0]; } catch (e) { /* se recrea */ }
  }
  const ss = SpreadsheetApp.create('Bitácora - movimiento de incidencias');
  DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(carpetaTrabajo_()));
  const h = ss.getSheets()[0];
  h.setName('BITACORA');
  h.appendRow(['FECHA Y HORA', 'TIPO', 'DE', 'A', 'FILA ORIGEN', 'FILA DESTINO', 'LOTE', 'ID LOTE', 'CLIENTE', 'RESULTADO']);
  h.setFrozenRows(1);
  props.setProperty('BITACORA_ID', ss.getId());
  return h;
}

function registrarMovimientos_(logs) {
  const h = bitacora_();
  const fecha = ahora_('dd/MM/yyyy HH:mm:ss');
  const filas = logs.filter(function (l) { return l.lote !== undefined; }).map(function (l) {
    return [fecha, l.par, l.origen, l.destino, l.filaOrigen, l.filaDestino, l.lote, l.idLote, l.cliente, 'MOVIDA'];
  });
  logs.forEach(function (l) {
    if (l.aviso) filas.push([fecha, 'AVISO', '', '', '', '', '', '', '', l.aviso]);
  });
  if (filas.length) h.getRange(h.getLastRow() + 1, 1, filas.length, filas[0].length).setValues(filas);
}

function registrarError_(e) {
  const props = PropertiesService.getScriptProperties();
  const msg = String(e && e.message ? e.message : e);
  console.error(msg);
  if (props.getProperty('ULTIMO_ERROR') === msg) return;   // no repetir el mismo error cada minuto
  props.setProperty('ULTIMO_ERROR', msg);
  try {
    bitacora_().appendRow([ahora_('dd/MM/yyyy HH:mm:ss'), 'ERROR', '', '', '', '', '', '', '', msg]);
  } catch (x) { /* sin efecto */ }
}

function limpiarRespaldos_(carpeta) {
  const limite = new Date(Date.now() - CONFIG.DIAS_RESPALDO * 24 * 3600 * 1000).toISOString();
  const res = Drive.Files.list({
    q: "'" + carpeta + "' in parents and name contains 'RESPALDO ' and createdTime < '" + limite + "' and trashed = false",
    fields: 'files(id)', supportsAllDrives: true, includeItemsFromAllDrives: true, pageSize: 100
  });
  (res.files || []).forEach(function (f) {
    try { Drive.Files.remove(f.id, { supportsAllDrives: true }); } catch (e) { /* sin efecto */ }
  });
}
