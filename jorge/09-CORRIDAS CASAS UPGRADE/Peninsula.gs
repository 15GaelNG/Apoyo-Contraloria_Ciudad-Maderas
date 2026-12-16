/**
 * Corridas de clientes con CASA en Península (dic-2026). El tipo de caso se elige a mano en el panel:
 *  - 'pen-pen':   Casa Península → Casa Península (simulador "CASAS PENÍNSULA A CASAS PENÍNSULA"). Misma casa y mismo
 *                 precio, lote nuevo; enganche = lo aportado; plazo = lo que le falta. Sin inicio ni entrega de obra.
 *  - 'pen-otros': Casa Península → CMP normal y otros desarrollos (simulador "CASAS PENÍNSULA A CMP NORMAL Y OTROS
 *                 DESARROLLOS", pestaña "Corrida Nueva"). Casa a costo fijo de $11,500/m² + utilidad; inicio y entrega
 *                 de obra con las mismas condiciones que CrediFlex (saldo consolidado × % según la fecha de apartado).
 * Las dos plantillas tienen el mismo acomodo de celdas (lógica sin servicios de Google; la usa Generador.gs).
 */

var TIPOS_PENINSULA = {
  'pen-pen': 'Casa Península → Casa Península',
  'pen-otros': 'Casa Península → CMP normal / otros desarrollos'
};
var HOJA_PEN_OTROS = 'Corrida Nueva';
var PEN_FILA_TABLA = 24;          // mensualidad 1 de la tabla de amortización
var PEN_MAX_FILAS = 366;          // la plantilla de otros desarrollos trae la tabla hasta la fila 389
var PEN_MSI_OMISION = 12;

/** Pestaña de corrida de un libro Península: la que tiene "Total consolidado" en G9 (se prefiere la activa). */
function esHojaPeninsula_(valoresG9) {
  return /total consolidado/i.test(String(valoresG9 || ''));
}

/**
 * Celdas a capturar en la pestaña de corrida Península.
 * r: { tipo, desarrollo, modelo, supCasa, precioM2Casa (solo pen-pen), cluster, lote, supLote, m2Lote,
 *      techumbre, cimentacion, barda, terrenoExcedente (solo pen-otros), plazo, aportado, mesesMSI,
 *      primeraMensualidad (Date), tasaAnual (opcional), pctObra / vigenciasObra (solo pen-otros) }
 */
function capturaPeninsula(r) {
  var celdas = [
    ['B2', r.desarrollo],
    ['C4', r.modelo],
    ['I4', r.plazo],
    ['D7', r.cluster],
    ['E7', r.lote],
    ['F7', r.supLote],
    ['G7', r.m2Lote],
    ['E11', r.aportado],
    ['H11', r.aportado],
    ['D15', r.primeraMensualidad],
    ['G15', 0],
    ['G16', r.mesesMSI]
  ];
  if (r.tipo === 'pen-pen') {
    // Se respeta el precio de la casa de la compra original: superficie y precio por m² tal cual (F4 deja de calcularse)
    celdas.push(['E4', r.supCasa], ['F4', r.precioM2Casa]);
  } else {
    // Otros desarrollos: E4 sale del catálogo (VLOOKUP) y el precio del costo de $11,500/m²; aditivas a costo
    celdas.push(['J7', r.techumbre || ''], ['K7', r.cimentacion || ''], ['L7', r.barda || ''], ['M7', r.terrenoExcedente || '']);
  }
  if (r.tasaAnual) celdas.push(['H21', r.tasaAnual], ['H20', '=$H$21/12']);
  if (r.tipo === 'pen-otros' && r.pctObra) {
    // Mismas condiciones que CrediFlex: saldo consolidado (H9) × % de la tabla de vigencias por fecha de apartado (H18).
    // Reemplaza las fórmulas de la plantilla (75% del costo de casa + aditivas y 100% + lote / plazo × MSI).
    // Lo pagado al mes k = enganche + las mensualidades 1..k (columna G). Inicio de obra: mes MSI − 12; entrega: mes MSI.
    var pagado = function (mes) {
      return 'IF($G$15<1,$H$11,$E$11)+SUMIF($D$24:$D$389,"<="&(' + mes + '),$G$24:$G$389)';
    };
    celdas.push(
      ['G18', '*Fecha de apartado'], ['H18', fechaDeIso_(r.pctObra.fechaApartado)],
      ['D20', '=$H$9*' + formulaPctObra_('inicio', r.vigenciasObra, '$H$18')],
      ['D21', '=$H$9*' + formulaPctObra_('entrega', r.vigenciasObra, '$H$18')],
      ['I19', 'Cumple'],
      ['I20', '=ROUND(' + pagado('$G$15+$G$16-12') + ',2)>=ROUND($D$20,2)'],
      ['J20', '*Pagado al inicio de obra (mes MSI − 12) ≥ D20'],
      ['I21', '=ROUND(' + pagado('$G$15+$G$16') + ',2)>=ROUND($D$21,2)'],
      ['J21', '*Pagado a la entrega (último mes MSI) ≥ D21']);
  }
  return celdas;
}

/**
 * Fórmulas de la tabla de amortización (A:H) para `plazo` mensualidades, iguales a las de la plantilla.
 * La plantilla Península → Península trae la tabla de 240 meses con fechas fijas: se reescribe del tamaño del plazo
 * y con fechas calculadas desde la primera mensualidad (D15).
 */
function tablaPeninsula(plazo) {
  if (!(plazo >= 1 && plazo <= PEN_MAX_FILAS)) throw new Error('Plazo de ' + plazo + ' meses fuera de la tabla del simulador (1 a ' + PEN_MAX_FILAS + ').');
  var filas = [];
  for (var i = 0; i < plazo; i++) {
    var f = PEN_FILA_TABLA + i, a = f - 1;
    filas.push([
      i === 0 ? '=IF($G$15<1,$H$11,$E$11)+E' + f : '=A' + a + '+E' + f,
      '=IF(A' + f + '>=$D$21,$C$21,IF(A' + f + '>=$D$20,$C$20,""))',
      i === 0 ? '=EDATE($D$15,0)' : '=EDATE(C' + a + ',1)',
      i + 1,
      '=IF(F' + f + '=0,G' + f + ',G' + f + '-F' + f + ')',
      '=IF($G$16+$G$15>=D' + f + ',0,$H$20*H' + a + ')',
      '=IF(D' + f + '<=$G$15,$H$15,$H$16)',
      i === 0 ? '=+H23-E' + f : '=+H' + a + '-E' + f
    ]);
  }
  return filas;
}

/**
 * Valores de una corrida Península para la OC, con los nombres de celda de la corrida Nuevo Crediflex que usa capturaOC.
 * b: valores de A1:P21 de la pestaña de corrida.
 */
function valoresOCPeninsula(b) {
  var c = function (a1) {
    var m = /^([A-P])(\d+)$/.exec(a1);
    return b[Number(m[2]) - 1][m[1].charCodeAt(0) - 65];
  };
  return {
    C2: c('B2'), D4: c('C4'), E7: c('D7'), F7: c('E7'), G7: c('F7'),
    Q4: Number(c('H4')) - Number(c('G4') || 0),     // construcción sin aditivas
    K7: c('J7'), L7: c('K7'), M7: c('L7'), N7: c('M7'),
    O6: c('N6'), P6: c('O6'), I7: c('H7'), I9: c('H9'),
    I20: c('I20'), I21: c('I21')
  };
}

if (typeof module !== 'undefined') {
  module.exports = { capturaPeninsula: capturaPeninsula, tablaPeninsula: tablaPeninsula, valoresOCPeninsula: valoresOCPeninsula,
    TIPOS_PENINSULA: TIPOS_PENINSULA, esHojaPeninsula_: esHojaPeninsula_ };
}
