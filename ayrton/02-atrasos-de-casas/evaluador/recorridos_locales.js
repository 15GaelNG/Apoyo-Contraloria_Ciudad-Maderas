/**
 * Recorrido por estatus con el historial que ya bajó `dl casas history` (0 peticiones al CRM), con la MISMA función que
 * el motor (Logica.recorrido). Lo usa agregar_recorrido.py para llenar los renglones que ya existían.
 *   node recorridos_locales.js <entrada.json> <salida.json>
 * entrada: { renglones: [{ fila, idProceso, corte: 'AAAA-MM-DD' }], festivos: ['AAAA-MM-DD'] }
 * salida:  { numeros: { NOMBRE: n }, recorridos: { fila: texto } }
 */
const fs = require('node:fs');
const path = require('node:path');
const MP = path.join(__dirname, '..', '..', 'micro-pagina', 'src', 'atrasos');
const L = require(path.join(MP, 'Logica.gs'));
const CFG = require(path.join(MP, 'ConfigInicial.gs'));
const CASAS = 'D:/Usuarios/Ciudad Maderas/Documentos/Downloader/descargas/casas';

const leerJsonl = (f) => fs.existsSync(f)
  ? fs.readFileSync(f, 'utf8').split(/\r?\n/).filter(Boolean).map((l) => JSON.parse(l)) : [];
const [entrada, salida] = process.argv.slice(2);
const e = JSON.parse(fs.readFileSync(entrada, 'utf8'));
const quiero = new Set(e.renglones.map((r) => String(r.idProceso)));

const hist = {};
for (const d of fs.readdirSync(path.join(CASAS, 'historial'))) {
  for (const h of leerJsonl(path.join(CASAS, 'historial', d, 'filas.jsonl'))) {
    const k = String(h.idProceso);
    if (quiero.has(k)) (hist[k] = hist[k] || []).push(h);
  }
}
const dias = fs.readdirSync(path.join(CASAS, 'en_proceso')).filter((d) => /^\d{4}-\d\d-\d\d$/.test(d)).sort();
const ultima = leerJsonl(path.join(CASAS, 'en_proceso', dias[dias.length - 1], 'filas.jsonl'));
const numeros = L.numerosEstatus([{ filas: ultima }], CFG);
const festivos = {};
(e.festivos || []).forEach((t) => { const n = L.dia(t); if (n != null) festivos[n] = true; });
const recorridos = {};
let con = 0;
for (const r of e.renglones) {
  const h = hist[String(r.idProceso)];
  if (!h) continue;
  recorridos[r.fila] = L.recorrido(h, festivos, L.dia(r.corte), numeros);
  if (recorridos[r.fila]) con++;
}
fs.writeFileSync(salida, JSON.stringify({ numeros, recorridos }));
console.log(`historial local: ${Object.keys(hist).length} de ${quiero.size} procesos · renglones con recorrido: ${con} de ${e.renglones.length}`);
