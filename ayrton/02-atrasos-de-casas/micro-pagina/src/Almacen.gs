/**
 * Archivos JSON en Drive (bajo la carpeta raíz de Config). Las descargas crudas del CRM se guardan tal cual, una por
 * día, para poder rehacer cualquier semana sin volver a pedirle nada al CRM.
 */
var Almacen = (function () {
  var MAX_CACHE = 90000;                     // CacheService guarda hasta 100 KB por llave

  function archivo(ruta, nombre) {
    var it = Config.carpeta(ruta).getFilesByName(nombre);
    return it.hasNext() ? it.next() : null;
  }

  function llave(raiz, ruta, nombre) { return 'json_' + Utilities.base64EncodeWebSafe(raiz + '|' + ruta + '|' + nombre).slice(0, 240); }
  function deCache(k) {
    var g = CacheService.getScriptCache().get(k);
    return g == null ? undefined : g === '-' ? null : JSON.parse(g);
  }
  function aCache(k, texto, seg) {
    if (texto == null) { CacheService.getScriptCache().put(k, '-', 300); return; }
    if (texto.length <= MAX_CACHE) CacheService.getScriptCache().put(k, texto, seg);
  }

  function guardar(ruta, nombre, datos) {
    var texto = JSON.stringify(datos);
    var f = archivo(ruta, nombre);
    if (f) f.setContent(texto);
    else Config.carpeta(ruta).createFile(nombre, texto, MimeType.PLAIN_TEXT);
    var k = llave(Config.props().getProperty('CARPETA_RAIZ_ID'), ruta, nombre);
    if (texto.length <= MAX_CACHE) CacheService.getScriptCache().put(k, texto, 21600);
    else CacheService.getScriptCache().remove(k);
  }

  /** Lo propio: lo que esta página escribe con guardar(), así que la caché siempre está al día (6 h). */
  function leer(ruta, nombre) {
    var k = llave(Config.props().getProperty('CARPETA_RAIZ_ID'), ruta, nombre), c = deCache(k);
    if (c !== undefined && c !== null) return c;
    var f = archivo(ruta, nombre);
    var texto = f ? f.getBlob().getDataAsString('UTF-8') : null;
    if (texto != null) aCache(k, texto, 21600);
    return texto != null ? JSON.parse(texto) : null;
  }

  function existe(ruta, nombre) { return !!archivo(ruta, nombre); }

  /**
   * Lee un JSON bajo OTRA carpeta raíz (por ID), sin crear nada. null si no existe. Lo usa Pruebas para leer del Real.
   * Lo escribe otra página: la caché dura solo 10 min.
   */
  function leerDe(raizId, ruta, nombre) {
    var k = llave(raizId, ruta, nombre), c = deCache(k);
    if (c !== undefined) return c;
    var carpeta;
    try { carpeta = Config.carpetaBajo(raizId, ruta, false); } catch (e) { return null; }
    var it = carpeta && carpeta.getFilesByName(nombre);
    var texto = it && it.hasNext() ? it.next().getBlob().getDataAsString('UTF-8') : null;
    aCache(k, texto, 600);
    return texto != null ? JSON.parse(texto) : null;
  }

  return { guardar: guardar, leer: leer, leerDe: leerDe, existe: existe, archivo: archivo };
})();
