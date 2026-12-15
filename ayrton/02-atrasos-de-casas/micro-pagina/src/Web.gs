/**
 * La micro página: doGet, la instalación y las llamadas de la página (google.script.run → api…).
 * Cada api… pide permiso con Acceso.requerir; lo que cambia cosas pide 'ADMIN'.
 */
function doGet(e) {
  // Evidencia de una justificación (08/12/2026): la liga de la columna «Evidencia» de «Seguimiento».
  if (e && e.parameter && e.parameter.evidencia) {
    return HtmlService.createHtmlOutputFromFile('html/Evidencia')
      .setTitle('Evidencia · Atrasos de casas')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
  }
  var t = HtmlService.createTemplateFromFile('html/Index');
  return t.evaluate()
    .setTitle(Config.NOMBRE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function include(nombre) {
  return HtmlService.createHtmlOutputFromFile(nombre).getContent();
}

// ── instalación (una sola vez, desde el editor, como el dueño) ─────────────────────────────────────

/**
 * Crea la hoja de datos y la carpeta de Drive (si no existen), siembra la configuración de Atrasos e instala los
 * activadores. Se puede volver a correr: no duplica ni pisa lo editado.
 */
function instalar() {
  var p = PropertiesService.getScriptProperties();
  var nombre = Config.NOMBRE + (Config.esPruebas() ? ' · PRUEBAS' : '');
  if (!p.getProperty('CARPETA_RAIZ_ID')) {
    p.setProperty('CARPETA_RAIZ_ID', DriveApp.createFolder(nombre).getId());
  }
  if (!p.getProperty('HOJA_DATOS_ID')) {
    var ss = SpreadsheetApp.create(nombre + ' – datos');
    ss.setSpreadsheetTimeZone('America/Mexico_City');
    DriveApp.getFileById(ss.getId()).moveTo(Config.carpetaRaiz());
    p.setProperty('HOJA_DATOS_ID', ss.getId());
    var primera = ss.getSheets()[0];
    Config.pestana('USUARIOS');
    ss.deleteSheet(primera);
    Config.pestana('USUARIOS').appendRow([Acceso.dueno(), 'Administrador', 'ADMIN']);
  }
  Config.sembrar();
  ['datos/casas/en_proceso', 'datos/casas/historial', 'salidas/atrasos-casas'].forEach(Config.carpeta);
  var activadores = Tareas.instalar();
  console.log('Listo. Hoja: ' + Config.hoja().getUrl() + ' · Carpeta: ' + Config.carpetaRaiz().getUrl() +
              ' · Activadores: ' + activadores.join(', '));
}

/**
 * SOLO en el proyecto de Pruebas, una vez desde el editor (en lugar de instalar()). Marca el proyecto como PRUEBAS,
 * encuentra la carpeta del Real (para leer sus días e historial) y la de «reproducir», y luego instala sin activadores.
 * Nunca correrlo en el proyecto Real: lo dejaría sin CRM ni activadores.
 */
var CARPETA_REPRODUCIR = 'Reportes especiales · PRUEBAS · reproducir';

function buscarCarpeta(nombre) {
  var it = DriveApp.searchFolders('title = "' + nombre.replace(/"/g, '\\"') + '" and trashed = false');
  var out = [];
  while (it.hasNext()) out.push(it.next());
  return out;
}

function instalarPruebas() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('CARPETA_RAIZ_ID') && p.getProperty('ENTORNO') !== 'PRUEBAS') {
    throw new Error('Este proyecto ya está instalado como REAL: instalarPruebas() solo va en el proyecto de Pruebas.');
  }
  p.setProperty('ENTORNO', 'PRUEBAS');
  var reales = buscarCarpeta(Config.NOMBRE);
  if (reales.length !== 1) throw new Error('Esperaba UNA carpeta «' + Config.NOMBRE + '» (la del Real) y hay ' + reales.length + '.');
  p.setProperty('DATOS_REAL_ID', reales[0].getId());
  var rep = buscarCarpeta(CARPETA_REPRODUCIR);
  if (rep.length === 1) p.setProperty('REPRODUCIR_ID', rep[0].getId());
  instalar();
  console.log('Pruebas listo. Real: ' + reales[0].getUrl() + ' · reproducir: ' +
              (rep.length === 1 ? rep[0].getUrl() : 'todavía no existe (corre reproducir.py --preparar y vuelve a correr esto)'));
}

/**
 * Prueba de factibilidad: ¿el CRM responde a los servidores de Google? Entra (1 intento) y baja el reporte en proceso.
 * Correr desde el editor después de guardar la cuenta del CRM en la página. No guarda nada.
 */
function probarCrm() {
  var filas = CrmCasas.enProceso();
  var procesos = {};
  filas.forEach(function (f) { procesos[f.idProceso] = true; });
  console.log('CRM Casas OK desde Apps Script: ' + filas.length + ' filas, ' + Object.keys(procesos).length +
              ' procesos, ' + Object.keys(filas[0] || {}).length + ' columnas. Peticiones: ' + CrmCasas.peticiones());
}

// ── llamadas de la página ──────────────────────────────────────────────────────────────────────────

// ── sesión (Sesion.gs) ── lo único que no pide sesión: ver quién eres, entrar y pedir acceso
function apiLoginEstado() { return Sesion.estadoLogin(); }
function apiEntrar() { return Sesion.entrar(); }
function apiSalir(token) { return Sesion.salir(token); }
function apiSolicitarAcceso(motivo) { return Sesion.solicitar(motivo); }
/** Cada 10 min con actividad: renueva la sesión. { ok:false } si ya venció (la pantalla regresa al login). */
function apiSesionSigo(token) { return { ok: !!Sesion.validar(token) }; }
function apiSolicitudes() { Acceso.requerir('ADMIN'); return Sesion.solicitudes(); }
function apiResolverSolicitud(fila, rol) { return Sesion.resolver(fila, rol, Acceso.requerir('ADMIN')); }

function apiInicio(token) {
  var u = Acceso.requerir();
  if (!Sesion.validar(token)) throw new Error('SIN_SESION');
  try { Atrasos.anotarPendientes(); } catch (e) { /* el menú de la hoja puede esperar; la página no */ }
  return {
    usuario: u, version: Config.VERSION, nombre: Config.NOMBRE, modulos: MODULOS, entorno: Config.entorno(),
    crm: CrmCasas.estadoCredencial(),
    activadores: Tareas.instaladas(),
    evaluador: Evaluador.estado(),
    hojaDatos: u.rol === 'ADMIN' ? Config.hoja().getUrl() : null
  };
}

// Evidencia (08/12/2026): solo quien dictamina (ANALISTA) o ADMIN.
function apiEvidenciaVer(p) {
  Acceso.requerir('ANALISTA');
  return Evidencia.ver(p);
}

function apiEvidenciaSubir(p, archivos) {
  Acceso.requerir('ANALISTA');
  return Evidencia.subir(p, archivos);
}

function apiEvidenciaArchivo(p, id) {
  Acceso.requerir('ANALISTA');
  return Evidencia.archivo(p, id);
}

function apiEvidenciaQuitar(p, id) {
  Acceso.requerir('ANALISTA');
  return Evidencia.quitar(p, id);
}

function apiAtrasosEstado(fecha) {
  Acceso.requerir();
  return Atrasos.estado(fecha);
}

function apiAtrasosDescargarHoy(forzar) {
  Acceso.requerir('ADMIN');
  return Atrasos.descargarHoy({ forzar: !!forzar, origen: 'página' });
}

function apiAtrasosGenerar(fecha) {
  Acceso.requerir('ADMIN');
  return Atrasos.generarSemana(fecha, 'página');
}

/** Los Excel diarios («en proceso» tal cual) de una semana, con lo ya descargado: sin pedir nada al CRM. */
function apiAtrasosExcelesDiarios(lunes) {
  Acceso.requerir('ADMIN');
  return Bitacora.correr('atrasos-casas', 'Excel diarios ' + lunes, 'página', function () { return Atrasos.excelesDiarios(lunes); });
}

/** El avance de la corrida en curso (o la última que terminó), para la barra de progreso. */
function apiProgreso() {
  Acceso.requerir();
  return Progreso.leer();
}

function apiBitacora() {
  Acceso.requerir();
  return Bitacora.ultimas(40);
}

function apiGuardarCredencialCrm(usuario, password) {
  Acceso.requerir('ADMIN');
  CrmCasas.guardarCredencial(usuario, password);
  Bitacora.registrar('sistema', 'Cuenta del CRM actualizada', 'página', 'OK', 0, '');
  return CrmCasas.estadoCredencial();
}

function apiProbarCrm() {
  Acceso.requerir('ADMIN');
  return Bitacora.correr('sistema', 'Probar conexión con el CRM', 'página', function () {
    CrmCasas.entrar();
    return { ok: true, crm: CrmCasas.estadoCredencial(), resumen: 'Sesión iniciada' };
  });
}

function apiGuardarEvaluador(url) {
  Acceso.requerir('ADMIN');
  var e = Evaluador.guardar(url);
  Bitacora.registrar('atrasos-casas', 'Evaluador configurado', 'página', 'OK', 0, e.nombre + ' · ' + e.pestana);
  return e;
}

/** Solo Pruebas: borra las semanas generadas (Excel y resúmenes) para volver a reproducirlas desde cero. */
function apiReiniciarPruebas() {
  Acceso.requerir('ADMIN');
  if (!Config.esPruebas()) throw new Error('Esto solo existe en la página de Pruebas.');
  var c = Config.carpeta('salidas/atrasos-casas'), n = 0;
  var fs = c.getFiles();
  while (fs.hasNext()) { fs.next().setTrashed(true); n++; }
  var ds = c.getFolders();
  while (ds.hasNext()) { ds.next().setTrashed(true); n++; }
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('REPRODUCIR_ID')) {
    var rep = buscarCarpeta(CARPETA_REPRODUCIR);
    if (rep.length === 1) p.setProperty('REPRODUCIR_ID', rep[0].getId());
  }
  Bitacora.registrar('sistema', 'Reiniciar pruebas', 'página', 'OK', 0, n + ' elemento(s) a la papelera');
  return { borrados: n, resumen: 'Semanas generadas borradas (' + n + '). Reinicia también el Evaluador con limpiar_evaluador.py.' };
}

function apiInstalarActivadores() {
  Acceso.requerir('ADMIN');
  return Tareas.instalar();
}
