// Extractor de casos de Maderas Flex (solo lectura).
// Se usa como botón de favoritos (ver "Instalar extractor.html").
// Solo hace consultas GET a la API de Flex con la sesión abierta; no guarda, no avanza ni aprueba nada.
(async () => {
  const API = 'https://maderas-flex-api-634286126485.us-central1.run.app/api';
  if (location.hostname !== 'maderasflex.gphsis.com') { alert('Abre Maderas Flex y vuelve a dar clic en el botón.'); return; }
  const tk = localStorage.getItem('mf-token');
  if (!tk) { alert('No encontré tu sesión de Flex. Inicia sesión y vuelve a intentar.'); return; }
  const get = async (p, blob) => {
    const r = await fetch(API + p, { headers: { Authorization: 'Bearer ' + tk } });
    if (!r.ok) throw new Error(p + ' respondió ' + r.status);
    return blob ? r.blob() : (await r.json()).data;
  };
  const bajar = (blob, nombre) => {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = nombre;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  };
  try {
    const q = (prompt('Folio (MF-…), lote (CMCQRO-SAUH-037) o número de caso:') || '').trim().toUpperCase();
    if (!q) return;
    let id = /^\d+$/.test(q) ? +q : null;
    if (!id) {
      const lista = await get('/contraloria/corridas-pendientes');
      const c = lista.find((x) => (x.folio || '').toUpperCase() === q)
        || lista.find((x) => (x.lotesNombres || x.loteNombre || '').toUpperCase().split(/[,\s]+/).includes(q));
      if (!c) { alert('No encontré "' + q + '" en Corridas pendientes. Prueba con el número de caso.'); return; }
      id = c.id;
    }
    const caso = await get('/casos/' + id);
    const cs = caso.caso;
    const opt = (p) => get(p).catch((e) => ({ error: e.message }));
    const [expediente, ventaNeodata, corridaExcel, lotesAdicionales] = await Promise.all([
      opt('/contraloria/revision-expediente/' + id),
      opt('/clientes/lotes/' + cs.idLoteOrigen + '/venta-neodata?casoId=' + id),
      opt('/contraloria/corridas/' + id + '/corridaExcel'),
      opt('/casos/' + id + '/lotes-adicionales'),
    ]);
    const lote = (caso.loteOrigenInfo && caso.loteOrigenInfo.nombreLote) || cs.idLoteOrigen;
    const out = { fuente: 'Maderas Flex', version: 1, extraido: new Date().toISOString(), idCaso: id, caso, expediente, ventaNeodata, corridaExcel, lotesAdicionales };
    bajar(new Blob([JSON.stringify(out)], { type: 'application/json' }), 'Flex_' + lote + '_' + cs.folio + '.json');

    const docs = (expediente.documentosLegacyLote || []).filter((d) => d.archivo && d.esTitularActual)
      .sort((a, b) => String(b.modificado).localeCompare(String(a.modificado)));
    const ine = docs.find((d) => d.tipoDoc === 2);
    const cto = docs.find((d) => [41, 30, 8].includes(d.tipoDoc) && (d.archivo.includes('_' + cs.idLoteOrigen + '_') || d.archivo.toUpperCase().includes(String(lote))))
      || docs.find((d) => [41, 30, 8].includes(d.tipoDoc));
    const pdfs = [ine, cto].filter(Boolean);
    // Ver detalles → MADERAS FLEX → Documentos del expediente: a veces el contrato final solo está aquí
    const ctoFlex = [...(expediente.documentos || []), ...(caso.documentos || [])]
      .filter((d) => d && /CONTRATO_FISICO/i.test(d.tipo || '') && d.url)
      .sort((a, b) => String(b.fechaCreacion).localeCompare(String(a.fechaCreacion)))[0];
    const nombres = pdfs.map((d) => d.archivo).concat(ctoFlex ? [ctoFlex.nombreArchivo + ' (Documentos del expediente de Flex)'] : []);
    if (nombres.length && confirm('Datos descargados.\n\n¿Descargar también:\n- ' + nombres.join('\n- ') + '?')) {
      for (const d of pdfs) bajar(await get('/legacy/documentos-expediente/' + d.id + '/descargar', true), lote + '_' + d.archivo);
      if (ctoFlex) {
        const url = /^https?:/i.test(ctoFlex.url) ? ctoFlex.url : API.replace(/\/api$/, '') + ctoFlex.url;
        try {
          const r = await fetch(url);
          if (!r.ok) throw new Error(r.status);
          bajar(await r.blob(), lote + '_FLEX_CONTRATO_' + ctoFlex.nombreArchivo);
        } catch (e) {
          window.open(url, '_blank'); // si el navegador no deja descargarlo directo, se abre para guardarlo
        }
      }
    }
  } catch (e) {
    alert('No se pudo extraer el caso: ' + e.message);
  }
})();
