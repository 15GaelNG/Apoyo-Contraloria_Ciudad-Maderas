/*
 * Motor de reglas - Validación de contratos de inversión (Maderas Flex)
 *
 * Reglas tomadas del "SIMULADOR CORRIDAS FLEX" (hojas INVERSION y CONDICIONES)
 * y de la sesión de levantamiento del 19/nov/2026.
 *
 * Funciona en el navegador (window.Motor) y en Node (module.exports) para pruebas.
 */
(function (root) {
  'use strict';

  // ---------------------------------------------------------------- Parámetros
  const PARAM = {
    tolPrecio: 1.0,          // diferencia aceptada en precio total (centavos / hasta $1)
    tolAportacion: 0.01,     // diferencia aceptada entre Flex y Neodata
    tolPagoMens: 0.05,       // centavos que pueden faltar para dar por pagada una mensualidad
    minMensualidad: { habitacional: 1000, comercial: 5000 },
    plazoTope: 360,
    edadSinRestriccion: 50,  // < 50 años => 360 meses
    edadMaxima: 80,          // >= 80 años => sin plazo
    factorActivo: 1.20,      // regla 20% (cliente sigue activo en inventario)
    factorInactivo: 1.10,    // regla 10% (POR CONFIRMAR, ver notas)
  };

  // Tabla del simulador: 50 años => 360, cada año resta 12 meses, 79 => 12, 80 => sin plazo
  function plazoMaxPorEdad(edad) {
    if (edad == null || isNaN(edad)) return null;
    if (edad < PARAM.edadSinRestriccion) return PARAM.plazoTope;
    if (edad >= PARAM.edadMaxima) return 0;
    return PARAM.plazoTope - 12 * (edad - PARAM.edadSinRestriccion);
  }

  // ---------------------------------------------------------------- Utilidades
  const round2 = (x) => Math.round((x + Number.EPSILON) * 100) / 100;

  function num(v) {
    if (v == null) return null;
    if (typeof v === 'number') return isNaN(v) ? null : v;
    const s = String(v).replace(/[$,\s]/g, '').trim();
    if (s === '' || s === '-') return null;
    const n = Number(s);
    return isNaN(n) ? null : n;
  }

  const MESES = { ene: 0, feb: 1, mar: 2, abr: 3, may: 4, jun: 5, jul: 6, ago: 7, sep: 8, oct: 9, nov: 10, dic: 11 };

  function parseFecha(s) {
    if (!s) return null;
    if (s instanceof Date) return s;
    s = String(s).trim();
    let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
    m = s.match(/^(\d{1,2})\/([a-zA-Z]{3})\/(\d{4})$/);
    if (m && MESES[m[2].toLowerCase()] != null) return new Date(+m[3], MESES[m[2].toLowerCase()], +m[1]);
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    return null;
  }

  function fmtFecha(d) {
    if (!d) return '';
    const mm = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
    return `${String(d.getDate()).padStart(2, '0')}/${mm[d.getMonth()]}/${d.getFullYear()}`;
  }

  function fmtMoney(x) {
    if (x == null || isNaN(x)) return '—';
    return '$' + x.toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  // Igual que EDATE de Excel: mismo día n meses después; si no existe, último día del mes
  function edate(d, n) {
    const y = d.getFullYear(), m = d.getMonth() + n, day = d.getDate();
    const last = new Date(y, m + 1, 0).getDate();
    return new Date(y, m, Math.min(day, last));
  }

  function edadCumplida(nac, ref) {
    let e = ref.getFullYear() - nac.getFullYear();
    if (ref.getMonth() < nac.getMonth() || (ref.getMonth() === nac.getMonth() && ref.getDate() < nac.getDate())) e--;
    return e;
  }

  // CURP: posiciones 5-10 = AAMMDD; posición 17 dígito => 1900s, letra => 2000s
  function fechaDeCurp(curp) {
    if (!curp) return null;
    const c = String(curp).trim().toUpperCase();
    const m = c.match(/^[A-Z]{4}(\d{2})(\d{2})(\d{2})[HMX][A-Z]{5}([0-9A-Z])\d$/);
    if (!m) return null;
    const yy = +m[1];
    const year = /\d/.test(m[4]) ? 1900 + yy : 2000 + yy;
    const d = new Date(year, +m[2] - 1, +m[3]);
    if (d.getMonth() !== +m[2] - 1) return null;
    return d;
  }

  function normNombre(s) {
    return String(s || '')
      .normalize('NFD').replace(/[̀-ͯ]/g, '')
      .toUpperCase().replace(/[^A-Z ]/g, ' ').replace(/\s+/g, ' ').trim();
  }

  // ---------------------------------------------------------------- Neodata
  // El "Excel" del estado de cuenta web de Neodata es en realidad HTML.
  function parseNeodata(htmlText) {
    const text = htmlText.replace(/<(style|script)[^>]*>[\s\S]*?<\/\1>/gi, '');
    const decode = (s) => s
      .replace(/<[^>]+>/g, '')
      .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"').replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n))
      .replace(/&([a-zA-Z]+);/g, (m, e) => ({ Ntilde: 'Ñ', ntilde: 'ñ', aacute: 'á', eacute: 'é', iacute: 'í', oacute: 'ó', uacute: 'ú', Aacute: 'Á', Eacute: 'É', Iacute: 'Í', Oacute: 'Ó', Uacute: 'Ú' }[e] || m))
      .replace(/ /g, ' ').trim();
    const rows = [];
    const trRe = /<tr[^>]*>([\s\S]*?)<\/tr>/gi;
    let tr;
    while ((tr = trRe.exec(text))) {
      const cells = [];
      const tdRe = /<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi;
      let td;
      while ((td = tdRe.exec(tr[1]))) { const v = decode(td[1]); if (v !== '') cells.push(v); }
      if (cells.length) rows.push(cells);
    }
    if (!rows.length) throw new Error('No se encontraron tablas: ¿es el estado de cuenta web de Neodata?');

    const out = { cliente: null, contrato: null, proyecto: null, resumen: {}, mensualidades: [], avisos: [] };
    const after = (row, label) => { const i = row.findIndex((c) => c.replace(/\s/g, '').toLowerCase() === label); return i >= 0 ? row[i + 1] : undefined; };

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      out.cliente = out.cliente || after(r, 'cliente:');
      out.contrato = out.contrato || after(r, 'contrato:');
      out.proyecto = out.proyecto || after(r, 'proyecto:');
      if (r.some((c) => /Capital pagado/i.test(c)) && rows[i + 1]) {
        const v = rows[i + 1];
        const map = [
          ['totalCredito', /Total del cr/i], ['saldoPendiente', /Saldo pendiente/i], ['capitalPagado', /Capital pagado/i],
          ['interesPagado', /Inter.s pagado/i], ['totalPagado', /Total pagado/i], ['fechaSaldo', /Fecha de saldo/i],
          ['cuentasOrden', /cuentas de orden/i], ['moratorios', /moratorios/i],
        ];
        r.forEach((h, idx) => {
          const k = map.find(([, re]) => re.test(h));
          if (k && v[idx] != null) out.resumen[k[0]] = k[0] === 'fechaSaldo' ? parseFecha(v[idx]) : num(v[idx]);
        });
      }
    }

    // Mensualidades: fila "PLAN DE CREDITO p-n" seguida de filas de abonos
    let cur = null;
    for (const r of rows) {
      const m = /^PLAN DE CREDITO\s+(\d+)\s*-\s*(\d+)$/i.exec(r[0]);
      if (m) {
        cur = { plan: +m[1], n: +m[2], capital: num(r[1]), interes: num(r[2]), documento: num(r[3]), fecha: parseFecha(r[4]), aplicado: 0 };
        out.mensualidades.push(cur);
        continue;
      }
      if (cur && /^-?\d+$/.test(r[0]) && r.length >= 6) {
        // dias | total pago | apl. capital | apl. interés | apl. moratorios | fecha pago | ...
        cur.aplicado += (num(r[2]) || 0) + (num(r[3]) || 0);
        cur.fechaPago = parseFecha(r[5]) || cur.fechaPago;
        continue;
      }
      cur = null; // TOTAL, encabezados o nueva sección
    }
    for (const q of out.mensualidades) q.pagada = q.aplicado >= q.documento - PARAM.tolPagoMens;

    const planes = {};
    for (const q of out.mensualidades) {
      planes[q.plan] = planes[q.plan] || { plan: q.plan, n: 0, conInteres: false };
      planes[q.plan].n++;
      if (q.interes > 0) planes[q.plan].conInteres = true;
    }
    out.planes = Object.values(planes).sort((a, b) => a.plan - b.plan);
    const pagadas = out.mensualidades.filter((q) => q.pagada);
    out.mensualidadesPagadas = pagadas.length;
    out.ultimaPagada = pagadas.length ? pagadas[pagadas.length - 1].fecha : null;
    out.plazoNeodata = out.mensualidades.length;
    // MSI = planes iniciales sin interés (a veces vienen partidos: 12 + 12 + 12)
    out.msiNeodata = 0;
    for (const p of out.planes) { if (p.conInteres) break; out.msiNeodata += p.n; }
    out.primeraMensualidad = out.mensualidades.length ? out.mensualidades[0].fecha : null;
    // ¿Hay mensualidades pagadas después de una sin pagar? (pagos salteados)
    const idxPrimeraNoPagada = out.mensualidades.findIndex((q) => !q.pagada);
    out.pagosSalteados = idxPrimeraNoPagada >= 0 && out.mensualidades.slice(idxPrimeraNoPagada).some((q) => q.pagada);
    return out;
  }

  // ---------------------------------------------------------------- Tabla de categorías
  // Recibe una hoja de SheetJS ("Tablas promedio flex"), leída con {cellFormula:true}.
  function parseCategorias(ws, XLSX) {
    const get = (addr) => ws[addr];
    const range = XLSX.utils.decode_range(ws['!ref']);
    const bloques = [
      { tipo: 'habitacional', cProy: 'G', cPrecio: 'H', cCat: 'I', cProm: 'J' },
      { tipo: 'comercial', cProy: 'M', cPrecio: 'N', cCat: 'O', cProm: 'P' },
    ];
    const res = { habitacional: {}, comercial: {}, grupos: [] };
    for (const b of bloques) {
      // grupos a partir de las fórmulas AVERAGE(Hx:Hy) de la columna de promedio
      const grupos = [];
      for (let r = range.s.r + 1; r <= range.e.r + 1; r++) {
        const c = get(b.cProm + r);
        if (!c || !c.f) continue;
        const m = /AVERAGE\(\s*[A-Z]+(\d+)\s*:\s*[A-Z]+(\d+)\s*\)/i.exec(c.f);
        if (!m) continue;
        const r1 = +m[1], r2 = +m[2];
        let cat = null;
        for (let k = r1; k <= r2 && !cat; k++) { const l = get(b.cCat + k); if (l && String(l.v).trim()) cat = String(l.v).trim(); }
        grupos.push({ r1, r2, cat });
      }
      for (const g of grupos) {
        const miembros = [];
        for (let k = g.r1; k <= g.r2; k++) {
          const p = get(b.cProy + k), v = get(b.cPrecio + k);
          if (p && v && typeof v.v === 'number') miembros.push({ proyecto: String(p.v).trim(), precio: v.v });
        }
        if (!miembros.length || !g.cat) continue;
        const min = miembros.reduce((a, x) => (x.precio < a.precio ? x : a));
        const grupo = { tipo: b.tipo, categoria: g.cat, min: min.precio, proyectoMin: min.proyecto, miembros };
        res.grupos.push(grupo);
        for (const x of miembros) res[b.tipo][x.proyecto] = { ...grupo, precioProyecto: x.precio };
      }
    }
    if (!res.grupos.length) throw new Error('No se encontraron los grupos de categoría en la hoja de promedios.');
    return res;
  }

  // ---------------------------------------------------------------- Evaluación
  /*
   * entrada = {
   *   neo,                       // resultado de parseNeodata
   *   cat,                       // resultado de parseCategorias
   *   catArchivo,                // nombre del archivo de categorías (para revisar el mes)
   *   fechaCorrida (Date),
   *   lote, tipoLote ('habitacional'|'comercial'),
   *   corridaNueva, tieneINE, tieneContrato, contratoLoteCorrecto, contratoCompleto (true/false),
   *   nombreINE, nombreFlex,
   *   contrato: { superficie, precioM2, precioTotal, msi, plazo },
   *   flex: { total, capital, interes },           // aportaciones que muestra Maderas Flex
   *   adeudos: { predial, mantenimiento },         // null = vacío
   *   clienteActivo ('si'|'no'|null),
   *   curp, fechaNacimiento (Date)
   * }
   */
  /**
   * Lee el .json que descarga el extractor de Maderas Flex (extractor-flex.js).
   */
  const TIPOS_DOC = { 2: 'INE', 8: 'Contrato', 30: 'Contrato firmado', 40: 'Contrato anterior', 41: 'Contrato elegido (firma cliente)' };
  const CONTRATOS = [41, 30, 8];
  const isoFecha = (v) => { if (!v) return null; const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v)); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; };
  function parseFlex(j) {
    if (!j || j.fuente !== 'Maderas Flex' || !j.caso || !j.caso.caso) throw new Error('No es un archivo del extractor de Flex.');
    const C = j.caso.caso, LO = j.caso.loteOrigenInfo || {};
    const lotes = j.caso.lotes || [];
    const AP = lotes.find((l) => l.idLote === C.idLoteOrigen) || lotes[0] || {};
    const val = (v) => (v === undefined ? null : v);
    const nombreLote = LO.nombreLote || '';
    const docs = ((j.expediente && j.expediente.documentosLegacyLote) || [])
      .filter((d) => d.archivo && TIPOS_DOC[d.tipoDoc])
      .map((d) => {
        const m = /_(\d+)_(\d+)_TDOC/.exec(d.archivo);
        const delLote = m ? +m[1] === C.idLoteOrigen : (nombreLote && d.archivo.toUpperCase().includes(nombreLote.toUpperCase()) ? true : null);
        return { id: d.id, tipoDoc: d.tipoDoc, tipo: TIPOS_DOC[d.tipoDoc], archivo: d.archivo, fecha: isoFecha(d.modificado), titular: !!d.esTitularActual, delLote };
      })
      .sort((a, b) => (b.fecha || 0) - (a.fecha || 0));
    const ines = docs.filter((d) => d.tipoDoc === 2 && d.titular);
    const ctos = docs.filter((d) => CONTRATOS.includes(d.tipoDoc) && d.titular);
    // Ver detalles → MADERAS FLEX → Documentos del expediente: a veces el contrato final solo está aquí (CONTRATO_FISICO_EXPEDIENTE)
    const docsFlex = [...((j.expediente && j.expediente.documentos) || []), ...((j.caso && j.caso.documentos) || [])]
      .filter((d, i, a) => d && /CONTRATO_FISICO/i.test(d.tipo || '') && a.findIndex((x) => x && x.id === d.id) === i)
      .map((d) => ({ id: d.id, tipo: 'Contrato físico (Documentos del expediente de Flex)', archivo: d.nombreArchivo, fecha: isoFecha(d.fechaCreacion), url: d.url || null }))
      .sort((a, b) => (b.fecha || 0) - (a.fecha || 0));
    const VN = j.ventaNeodata && !j.ventaNeodata.error && j.ventaNeodata.encontrado ? j.ventaNeodata : null;
    const VL = VN ? VN.lote || {} : null;
    const neoFlex = VN ? {
      contrato: VN.contrato, cliente: (VN.crudo && VN.crudo.NombreCliente) || null, fecha: isoFecha(VN.fecha),
      capitalPagado: VL.totalPagadoCapital, interesPagado: VL.totalPagadoInteres, moratorioPagado: VL.totalPagadoIntMoratorio,
      precioTotalVenta: VL.precioTotalVenta, saldoTotal: VL.saldoTotal,
      planActual: VN.crudo ? VN.crudo.MensPlanPagoActualLote : null, mensVencidas: VN.crudo ? VN.crudo.MensVencidasLote : null,
      proxPendiente: VN.crudo ? isoFecha(VN.crudo.FechaProxPendPagoLote) : null,
    } : null;
    const excel = Array.isArray(j.corridaExcel) ? j.corridaExcel : [];
    return {
      idCaso: j.idCaso, folio: C.folio, etapa: C.etapaNombre, extraido: isoFecha(j.extraido),
      lote: nombreLote, idLote: C.idLoteOrigen, idCliente: C.idCliente, cliente: C.clienteNombre,
      tipoLote: /COMERCIAL/i.test(LO.condominioNombre || '') ? 'comercial' : 'habitacional',
      condominio: LO.condominioNombre, statusLote: LO.statusNombre,
      // Activo = el lote sigue a nombre del mismo cliente en el inventario del CRM. Otro nombre, vacío o sin dato → no activo (regla del 10%)
      // Se compara por número de cliente y, si no coincide, por nombre (una misma persona puede tener dos números de cliente)
      ...(() => {
        const norm = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z0-9Ñ ]/g, ' ').replace(/\s+/g, ' ').trim();
        const legacy = (j.expediente && j.expediente.documentosLegacyLote) || [];
        const docLote = legacy.find((d) => d.idCliente === LO.idCliente && d.titularNombre);
        const nombreInv = docLote ? docLote.titularNombre : (VN && VN.crudo && VN.crudo.NombreCliente) || null;
        const mismoId = C.idCliente != null && LO.idCliente === C.idCliente;
        const mismoNombre = !!nombreInv && norm(nombreInv) === norm(C.clienteNombre);
        return {
          clienteEsTitular: LO.idCliente != null && (mismoId || mismoNombre),
          clienteInventario: LO.idCliente == null ? 'sin cliente'
            : mismoId ? 'el mismo cliente'
            : mismoNombre ? `el mismo cliente por nombre (${nombreInv}, con otro número de cliente: ${LO.idCliente} vs ${C.idCliente})`
            : `otro cliente (${nombreInv || 'id ' + LO.idCliente})`,
        };
      })(),
      // Predial: el capturado en Flex (adeudoPredialCapturado); mantenimiento: adeudoMantenimiento
      adeudos: { predial: val(AP.adeudoPredialCapturado), mantenimiento: val(AP.adeudoMantenimiento), agua: val(AP.adeudoTomaAgua), predialSistema: val(AP.adeudoPredial) },
      aport: { capital: val(AP.montoAportadoCapital), interes: val(AP.montoAportadoInteresOrdinario), moratorio: val(AP.montoAportadoInteresMoratorio), bonificaciones: val(AP.bonificaciones) },
      contratoCRM: { superficie: val(LO.superficie), precioM2: val(LO.precio), precioTotal: val(LO.total), msi: val(LO.msi) },
      docs, docsFlex, tieneINE: ines.length > 0, tieneContrato: ctos.length > 0 || docsFlex.length > 0,
      // Si hay contrato en Documentos del expediente de Flex, el lote se confirma al leer el PDF
      contratoDelLote: docsFlex.length ? null : ctos.length ? ctos.some((d) => d.delLote === true) : null,
      corridasPrevias: excel.length, neoFlex,
    };
  }

  /** Arma un resumen tipo Neodata con lo que Flex consulta a Neodata (sin detalle de mensualidades). */
  function neoDesdeFlex(fx) {
    const n = fx && fx.neoFlex;
    if (!n) return null;
    // "PLAN DE CREDITO 1- 10" = la mensualidad 10 del plan 1 es la siguiente por pagar → 9 pagadas.
    // Solo se puede deducir en el plan 1; en planes posteriores hace falta el estado de cuenta.
    const m = /PLAN DE CREDITO\s*(\d+)\s*-\s*(\d+)/i.exec(n.planActual || '');
    const pagadas = m && +m[1] === 1 ? +m[2] - 1 : null;
    let ultima = null;
    if (pagadas > 0 && n.proxPendiente) { ultima = new Date(n.proxPendiente); ultima.setMonth(ultima.getMonth() - 1); }
    return {
      cliente: n.cliente, contrato: n.contrato, proyecto: null, desdeFlex: true,
      resumen: { totalCredito: n.precioTotalVenta, saldoPendiente: n.saldoTotal, capitalPagado: n.capitalPagado, interesPagado: n.interesPagado,
        totalPagado: round2((n.capitalPagado || 0) + (n.interesPagado || 0)), fechaSaldo: n.fecha,
        cuentasOrden: fx.aport ? fx.aport.bonificaciones : null, moratorios: n.moratorioPagado },
      mensualidades: [], planes: [], mensualidadesPagadas: pagadas, ultimaPagada: ultima, plazoNeodata: null, msiNeodata: null, primeraMensualidad: null, pagosSalteados: false,
    };
  }

  function evaluar(e) {
    const checks = [];
    const add = (grupo, nombre, estado, detalle, area) => checks.push({ grupo, nombre, estado, detalle, area: area || null });
    const neo = e.neo || {};
    const R = neo.resumen || {};
    const C = e.contrato || {};
    const hoy = e.fechaCorrida || new Date();
    const tipo = e.tipoLote || 'habitacional';
    const res = {};

    // A. Caso
    add('Caso', 'Corrida nueva', e.corridaNueva === false ? 'warn' : 'ok',
      e.corridaNueva === false ? 'Ya existe una corrida: este validador está hecho para primeras corridas.' : 'Sin corridas previas.');
    if (e.lote && neo.contrato) {
      const ok = e.lote.trim().toUpperCase() === neo.contrato.trim().toUpperCase();
      add('Caso', 'Lote Flex = contrato Neodata', ok ? 'ok' : 'fail', ok ? neo.contrato : `Flex: ${e.lote} · Neodata: ${neo.contrato}`, ok ? null : 'Revisar asignación');
    }

    // B. Documentos
    add('Documentos', 'INE disponible', e.tieneINE === false ? 'fail' : 'ok',
      e.tieneINE === false ? 'Sin INE en Flex ni CRM: no se puede validar la edad.' : 'Cargada.', e.tieneINE === false ? 'Comercialización' : null);
    add('Documentos', 'Contrato firmado disponible', e.tieneContrato === false ? 'fail' : 'ok',
      e.tieneContrato === false ? 'No se encontró el contrato firmado.' : 'Cargado.', e.tieneContrato === false ? 'Comercialización' : null);
    if (e.tieneContrato !== false) {
      add('Documentos', 'Contrato del lote correcto', e.contratoLoteCorrecto === false ? 'fail' : 'ok',
        e.contratoLoteCorrecto === false ? 'El contrato cargado es de otro lote.' : (e.contratoLeido && e.contratoLeido.esDelLote ? `Leído del contrato: lote ${e.contratoLeido.loteNumero}${e.contratoLeido.cluster ? ', ' + e.contratoLeido.cluster : ''}` : 'Confirmado por la analista.'), e.contratoLoteCorrecto === false ? 'Comercialización' : null);
      add('Documentos', 'Contrato completo', e.contratoCompleto === false ? 'fail' : 'ok',
        e.contratoCompleto === false ? 'Faltan hojas (datos, cláusulas, firma o tabla de pagos).' : 'Confirmado por la analista.', e.contratoCompleto === false ? 'Comercialización' : null);
    }

    // Nombre
    const nN = normNombre(neo.cliente), nI = normNombre(e.nombreINE), nF = normNombre(e.nombreFlex);
    if (nI || nF) {
      const difs = [];
      if (nI && nN && nI !== nN) difs.push(`INE ≠ Neodata (${neo.cliente})`);
      if (nF && nN && nF !== nN) difs.push(`Flex ≠ Neodata`);
      if (nI && nF && nI !== nF) difs.push('INE ≠ Flex');
      add('Documentos', 'Nombre igual en INE, Flex y Neodata', difs.length ? 'warn' : 'ok', difs.length ? difs.join(' · ') : neo.cliente);
    }

    // C. Adeudos y aportaciones
    const pred = e.adeudos ? num(e.adeudos.predial) : null;
    const mtto = e.adeudos ? num(e.adeudos.mantenimiento) : null;
    const adeudosVacios = pred == null || mtto == null;
    add('Adeudos y aportaciones', 'Adeudos registrados en Flex', adeudosVacios ? 'fail' : 'ok',
      adeudosVacios ? 'Predial o mantenimiento vacío (debe venir al menos un 0).' : `Predial ${fmtMoney(pred)} · Mantenimiento ${fmtMoney(mtto)}`,
      adeudosVacios ? 'Cobranza' : null);
    const adeudos = round2((pred || 0) + (mtto || 0));
    res.adeudos = adeudos;

    const F = e.flex || {};
    const comps = [['Monto total', num(F.total), R.totalCredito], ['Capital pagado', num(F.capital), R.capitalPagado], ['Interés pagado', num(F.interes), R.interesPagado]];
    const capturadas = comps.filter(([, f]) => f != null);
    if (capturadas.length) {
      const difs = capturadas.filter(([, f, n]) => n == null || Math.abs(f - n) > PARAM.tolAportacion);
      add('Adeudos y aportaciones', 'Aportaciones Flex = Neodata', difs.length ? 'fail' : 'ok',
        difs.length ? difs.map(([k, f, n]) => `${k}: Flex ${fmtMoney(f)} vs Neodata ${fmtMoney(n)}`).join(' · ') : capturadas.map(([k, , n]) => `${k} ${fmtMoney(n)}`).join(' · '),
        difs.length ? 'Administración Financiera' : null);
    } else {
      add('Adeudos y aportaciones', 'Aportaciones Flex = Neodata', 'warn', 'No se capturaron las aportaciones de Flex para comparar.');
    }
    if (R.cuentasOrden) add('Adeudos y aportaciones', 'Bonificaciones (cuentas de orden)', 'warn', `Neodata reporta ${fmtMoney(R.cuentasOrden)}: capturarla en Flex. Su efecto en la corrida está por confirmar.`);
    if (neo.pagosSalteados) add('Adeudos y aportaciones', 'Mensualidades pagadas consecutivas', 'warn', 'Hay mensualidades pagadas después de una sin pagar: revisar el conteo.');

    // D. Contrato
    const sup = num(C.superficie), pm2 = num(C.precioM2), ptC = num(C.precioTotal), msi = num(C.msi), plazoC = num(C.plazo);
    let precioTotal = null;
    if (sup != null && pm2 != null) {
      precioTotal = round2(sup * pm2);
      if (ptC != null) {
        const d = Math.abs(precioTotal - ptC);
        add('Contrato', 'Superficie × precio m² = precio del contrato', d <= PARAM.tolPrecio ? 'ok' : 'warn',
          `${fmtMoney(precioTotal)} calculado vs ${fmtMoney(ptC)} del contrato (dif. ${fmtMoney(d)})${d > PARAM.tolPrecio ? ' · consultar con la jefa' : ''}`);
      }
      if (R.totalCredito != null) {
        const d = Math.abs(precioTotal - R.totalCredito);
        add('Contrato', 'Precio calculado = total del crédito en Neodata', d <= PARAM.tolPrecio ? 'ok' : 'warn', `${fmtMoney(R.totalCredito)} en Neodata (dif. ${fmtMoney(d)})`);
      }
    } else {
      add('Contrato', 'Datos del contrato', 'fail', 'Faltan superficie o precio por m².', 'Captura');
    }
    res.precioTotal = precioTotal;
    if (msi != null && neo.planes && neo.planes.length) {
      add('Contrato', 'MSI del contrato = Neodata', msi === neo.msiNeodata ? 'ok' : 'warn', `Contrato ${msi} · Neodata ${neo.msiNeodata}`);
    }
    if (plazoC != null && neo.plazoNeodata) {
      add('Contrato', 'Plazo del contrato = mensualidades en Neodata', plazoC === neo.plazoNeodata ? 'ok' : 'warn',
        `Contrato ${plazoC} · Neodata ${neo.plazoNeodata} (${neo.planes.map((p) => `plan ${p.plan}: ${p.n}`).join(', ')})`);
    }
    // Contrato leído del PDF (texto u OCR)
    const CL = e.contratoLeido;
    if (CL) {
      const resumen = [`${CL.superficie ?? '—'} m²`, `${fmtMoney(CL.precioM2)}/m²`, `total ${fmtMoney(CL.precioTotal)}`, `${CL.plazo ?? '—'} mensualidades`, `${CL.msi ?? '—'} MSI`];
      add('Contrato', `Lectura del contrato (${CL.fuente})`, CL.verificado ? 'ok' : 'warn',
        resumen.join(' · ') + (CL.verificado ? ' · cifras comprobadas' : ' · revisar contra el PDF'));
      for (const c of CL.checks) add('Contrato', c.nombre, c.ok ? 'ok' : 'warn', c.detalle);
      if (CL.avisos.length) add('Contrato', 'Avisos de la lectura', 'warn', CL.avisos.join(' '));
      const camb = [['superficie', sup, CL.superficie], ['precio m²', pm2, CL.precioM2], ['precio total', ptC, CL.precioTotal], ['MSI', msi, CL.msi], ['plazo', plazoC, CL.plazo]]
        .filter(([, f, l]) => l != null && f != null && Math.abs(f - l) > 0.005);
      if (camb.length) add('Contrato', 'Datos capturados = contrato leído', 'warn', camb.map(([k, f, l]) => `${k}: capturado ${f} vs contrato ${l}`).join(' · '));
      const crm = e.flexApi && e.flexApi.contratoCRM;
      if (crm) {
        const difs = [['superficie', crm.superficie, CL.superficie], ['precio m²', crm.precioM2, CL.precioM2], ['MSI', crm.msi, CL.msi]]
          .filter(([, c, l]) => c != null && l != null && Math.abs(c - l) > 0.005);
        if (difs.length) add('Contrato', 'CRM = contrato', 'info', 'El CRM tiene otros datos (no se usan): ' + difs.map(([k, c, l]) => `${k} ${c} vs ${l}`).join(' · '));
      }
    }

    // E. Edad y plazo
    let nac = e.fechaNacimiento || null, fuenteNac = 'fecha capturada';
    const fc = fechaDeCurp(e.curp);
    if (e.curp && !fc) add('Edad', 'CURP válido', 'warn', 'El CURP no tiene un formato válido.');
    if (fc) {
      if (nac && nac.getTime() !== fc.getTime()) add('Edad', 'Fecha de nacimiento = CURP', 'warn', `CURP: ${fmtFecha(fc)} · capturada: ${fmtFecha(nac)}`);
      nac = nac || fc; fuenteNac = nac === fc ? 'CURP' : fuenteNac;
    }
    let edad = null, plazoMax = null;
    if (!nac) {
      add('Edad', 'Edad del cliente', 'fail', 'Sin CURP ni fecha de nacimiento.', 'Comercialización');
    } else {
      edad = edadCumplida(nac, hoy);
      plazoMax = plazoMaxPorEdad(edad);
      add('Edad', 'Plazo máximo por edad', plazoMax > 0 ? 'ok' : 'fail',
        `${edad} años (${fuenteNac}: ${fmtFecha(nac)}) → ${plazoMax > 0 ? plazoMax + ' meses' : 'sin plazo disponible (80 años o más)'}`,
        plazoMax > 0 ? null : 'Revisar con la jefa');
    }
    res.edad = edad; res.plazoMax = plazoMax;

    // F. Categoría, regla 20/10 y condonación
    const proy = (e.lote || neo.contrato || '').split('-')[0].trim().toUpperCase();
    const g = e.cat ? (e.cat[tipo] || {})[proy] : null;
    res.proyecto = proy; res.grupo = g || null;
    if (e.cat && e.catArchivo) {
      const mesesL = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
      const mes = mesesL[hoy.getMonth()];
      const ok = e.catArchivo.toLowerCase().includes(mes);
      add('Categoría', 'Tabla de categorías del mes', ok ? 'ok' : 'warn', ok ? e.catArchivo : `El archivo "${e.catArchivo}" no dice "${mes}": confirmar que es la tabla vigente.`);
    }
    if (!g) {
      add('Categoría', 'Proyecto en tabla de categorías', 'fail', `No se encontró ${proy || '(sin proyecto)'} en la tabla de lotes ${tipo}es.`, 'Revisar tabla de categorías');
    } else {
      add('Categoría', 'Categoría y precio de referencia', 'ok',
        `${proy} es ${g.categoria}. Precio más bajo del grupo: ${fmtMoney(g.min)} (${g.proyectoMin}).`);
    }

    let condona = null, capitalReconocido = null;
    const capital = R.capitalPagado;
    if (adeudosVacios) {
      // ya es rechazo; no se calcula
    } else if (adeudos === 0) {
      condona = false;
      add('Condonación', 'Regla de adeudos', 'ok', 'Sin adeudos: no aplica la regla del 20% / 10%.');
    } else if (!g || pm2 == null) {
      add('Condonación', 'Regla de adeudos', 'fail', 'Falta la categoría o el precio por m² para decidir.', 'Captura');
    } else if (e.clienteActivo !== 'si' && e.clienteActivo !== 'no') {
      add('Condonación', 'Cliente activo en inventario', 'fail', 'Indica si el lote sigue a nombre del cliente en el inventario del CRM.', 'Captura');
    } else {
      const activo = e.clienteActivo === 'si';
      const factor = activo ? PARAM.factorActivo : PARAM.factorInactivo;
      const tope = round2(pm2 * factor);
      condona = g.min <= tope;
      add('Condonación', `Regla del ${activo ? '20' : '10'}%`, activo ? 'ok' : 'warn',
        `Precio contrato ${fmtMoney(pm2)} × ${factor.toFixed(2)} = ${fmtMoney(tope)} vs referencia ${fmtMoney(g.min)} → ${condona ? 'SE CONDONA (100%)' : 'PENDIENTE POR PAGAR (se descuenta del capital)'}` +
        (activo ? '' : ' · La fórmula del 10% está por confirmar con la jefa.'));
      if (!activo && capital != null) {
        const diez = round2(((R.capitalPagado || 0) + (R.interesPagado || 0)) * 0.1);
        add('Condonación', 'Referencia del simulador: 10% del aportado', 'info',
          `10% de capital + interés = ${fmtMoney(diez)} vs adeudos ${fmtMoney(adeudos)} → ${diez - adeudos < 0 ? 'PENALIZAR' : 'OK'}`);
      }
    }
    res.condona = condona;

    if (capital == null) {
      add('Corrida', 'Capital pagado', 'fail', 'No se leyó el capital pagado de Neodata.', 'Captura');
    } else if (condona === true || condona === false) {
      const cobra = condona ? 0 : adeudos;
      if (cobra > capital) {
        add('Corrida', 'Capital alcanza para cubrir adeudos', 'fail', `Capital ${fmtMoney(capital)} < adeudos ${fmtMoney(cobra)}`, 'Por definir (preguntar a la jefa)');
      } else {
        capitalReconocido = round2(capital - cobra);
        if (cobra) add('Corrida', 'Capital alcanza para cubrir adeudos', 'ok', `${fmtMoney(capital)} − ${fmtMoney(cobra)} = ${fmtMoney(capitalReconocido)}`);
      }
    }
    res.adeudosCobrados = condona ? 0 : adeudos;
    res.capitalReconocido = capitalReconocido;

    // G. Corrida
    let corrida = null;
    if (precioTotal != null && capitalReconocido != null && plazoMax > 0) {
      const saldo = round2(precioTotal - capitalReconocido);
      const minM = PARAM.minMensualidad[tipo];
      const opciones = [];
      for (let p = plazoMax; p >= 12; p -= 12) opciones.push(p);
      const plazo = opciones.find((p) => round2(saldo / p) > minM);
      res.saldo = saldo; res.minMensualidad = minM;
      if (!plazo) {
        add('Corrida', 'Mensualidad mínima', 'fail', `Ni a 12 meses la mensualidad supera ${fmtMoney(minM)}.`, 'Revisar con la jefa');
      } else {
        const mens = round2(saldo / plazo);
        add('Corrida', 'Mensualidad mínima', plazo === plazoMax ? 'ok' : 'warn',
          plazo === plazoMax ? `${fmtMoney(mens)} > ${fmtMoney(minM)}` : `A ${plazoMax} meses salía de ${fmtMoney(round2(saldo / plazoMax))}; plazo reducido a ${plazo} → ${fmtMoney(mens)}`);
        const primera = edate(hoy, 1);
        if (hoy.getDate() > 28) add('Corrida', 'Día de pago', 'warn', `La corrida es día ${hoy.getDate()}: en meses cortos el pago cae el último día. Confirmar la regla.`);
        corrida = [];
        let s = saldo;
        for (let i = 1; i <= plazo; i++) {
          const pago = i < plazo ? mens : round2(s);
          const ini = s;
          s = round2(s - pago);
          corrida.push({ n: i, fecha: edate(primera, i - 1), saldoInicial: ini, pago, saldoFinal: s });
        }
        Object.assign(res, { plazo, mensualidad: mens, primera, ultima: corrida[corrida.length - 1].fecha, ultimoPago: corrida[corrida.length - 1].pago });
      }
    }

    // H. Datos traídos de Maderas Flex
    const fx = e.flexApi;
    if (fx) {
      if (fx.neoFlex && !neo.desdeFlex) {
        const n = fx.neoFlex, difs = [];
        if (fx.aport.capital != null && Math.abs(fx.aport.capital - n.capitalPagado) > PARAM.tolAportacion) difs.push(`capital Flex ${fmtMoney(fx.aport.capital)} vs ${fmtMoney(n.capitalPagado)}`);
        if (R.capitalPagado != null && Math.abs(R.capitalPagado - n.capitalPagado) > PARAM.tolAportacion) difs.push(`estado de cuenta ${fmtMoney(R.capitalPagado)} vs consulta de Flex ${fmtMoney(n.capitalPagado)}`);
        add('Adeudos y aportaciones', 'Capital = Neodata consultado por Flex', difs.length ? 'warn' : 'ok',
          difs.length ? difs.join(' · ') + ' (pueden ser pagos recientes: revisar fecha)' : `${fmtMoney(n.capitalPagado)} al ${fmtFecha(n.fecha)}`);
      }
      if (fx.neoFlex && fx.neoFlex.mensVencidas) add('Adeudos y aportaciones', 'Mensualidades vencidas en Neodata', 'warn', `${fx.neoFlex.mensVencidas} vencidas.`);
      if (fx.clienteEsTitular === false) add('Caso', 'Cliente titular del lote en el CRM', 'warn', `Cliente del lote en el inventario del CRM: ${fx.clienteInventario} → cliente NO activo → regla del 10%.`);
      else if (fx.clienteEsTitular) add('Caso', 'Cliente activo en inventario del CRM', 'ok', `Cliente del lote en el inventario del CRM: ${fx.clienteInventario} → regla del 20%.`);
      const cand = fx.docs.filter((d) => d.titular && (d.tipoDoc === 2 || CONTRATOS.includes(d.tipoDoc)));
      const ajenos = cand.filter((d) => CONTRATOS.includes(d.tipoDoc) && d.delLote === false);
      add('Documentos', 'Archivos del expediente (titular actual)', ajenos.length ? 'warn' : 'info',
        cand.map((d) => `${d.tipo}: ${d.archivo}${d.delLote === false && d.tipoDoc !== 2 ? ' (otro lote)' : ''}`).join(' · ') || 'Sin archivos.');
      if (fx.docsFlex && fx.docsFlex.length) {
        add('Documentos', 'Contrato en Documentos del expediente de Flex', 'info',
          fx.docsFlex.map((d) => `${d.archivo} (${fmtFecha(d.fecha)})`).join(' · ') + ' · Puede ser el contrato final: cárgalo en «Contrato (PDF)» y el validador confirma que sea del lote.');
      } else if (!cand.some((d) => CONTRATOS.includes(d.tipoDoc))) {
        add('Documentos', 'Contrato en Documentos del expediente de Flex', 'warn', 'Tampoco hay contrato en Ver detalles → MADERAS FLEX → Documentos del expediente.');
      }
      if (e.contratoPrecargado && !e.contratoConfirmado) {
        add('Contrato', 'Datos del contrato confirmados contra el PDF', 'warn', 'Superficie, precio y MSI vienen del CRM: confírmalos contra la cláusula Segunda del contrato.');
      }
    }

    // I. INE leída con OCR
    const io = e.ineOcr;
    if (io) {
      const det = [];
      det.push(io.curp ? `CURP ${io.curp} (dígito verificador correcto)` : 'CURP no legible');
      if (io.fechaNacimiento) det.push(`nacimiento ${fmtFecha(io.fechaNacimiento)} según ${io.fuenteFecha}`);
      if (io.nombre) det.push(`nombre: ${io.nombre.encontradas}/${io.nombre.total} palabras de Flex`);
      const otros = io.avisos.filter((a) => !/vencida/i.test(a));
      add('Documentos', 'Lectura de la INE (OCR)', io.util && !otros.length ? 'ok' : 'warn',
        det.join(' · ') + (otros.length ? ' · ' + otros.join(' ') : '') + (io.util ? '' : ' · Capturar a mano.'));
      if (io.vigencia) {
        const vencida = io.vigencia < hoy;
        add('Documentos', 'INE vigente', vencida ? 'warn' : 'ok', vencida ? `Vencida (vigencia ${io.vigencia.getFullYear()}): confirmar si se acepta.` : `Vigente hasta ${io.vigencia.getFullYear()}.`);
      }
    }

    // Dictamen
    const fails = checks.filter((c) => c.estado === 'fail');
    const warns = checks.filter((c) => c.estado === 'warn');
    let dictamen;
    if (fails.length) {
      const areas = [...new Set(fails.map((c) => c.area).filter(Boolean))];
      dictamen = { estado: 'fail', titulo: 'Rechazar / retroceder', areas,
        comentario: 'RECHAZO: ' + fails.map((c) => c.detalle).join(' | ') + (areas.length ? ` → Regresar a: ${areas.join(', ')}` : '') };
    } else if (warns.length) {
      dictamen = { estado: 'warn', titulo: 'Revisar antes de generar', areas: [], comentario: 'REVISAR: ' + warns.map((c) => `${c.nombre}: ${c.detalle}`).join(' | ') };
    } else {
      dictamen = { estado: 'ok', titulo: 'Listo para generar la corrida', areas: [],
        comentario: `OK: corrida de ${res.plazo} mensualidades de ${fmtMoney(res.mensualidad)}, primera ${fmtFecha(res.primera)}` };
    }

    // Datos para capturar en Maderas Flex › Generar corrida
    const captura = [
      ['Precio m² contrato', pm2, 'money'], ['Superficie', sup, 'num'], ['Meses sin intereses (contrato)', msi, 'int'],
      ['Plazo total del contrato', plazoC, 'int'], ['Mensualidades pagadas', neo.mensualidadesPagadas, 'int'],
      ['Día de pago', res.primera ? res.primera.getDate() : null, 'int'], ['Primera mensualidad', res.primera, 'date'],
      ['Categoría', g ? g.categoria : null, 'text'],
    ];
    const comparar = [
      ['Costo total del lote', precioTotal, 'money'], ['Capital reconocido', R.capitalPagado, 'money'],
      ['Interés reconocido', R.interesPagado, 'money'], ['Predial', pred, 'money'], ['Mantenimiento', mtto, 'money'],
      ['Adeudos por cobrar', res.adeudosCobrados, 'money'], ['Capital neto', capitalReconocido, 'money'],
      ['Saldo a financiar', res.saldo, 'money'], ['Plazo máximo por edad', plazoMax, 'int'], ['Plazo', res.plazo, 'int'],
      ['Mensualidad', res.mensualidad, 'money'], ['Última mensualidad', res.ultima, 'date'], ['Último pago', res.ultimoPago, 'money'],
    ];

    return { checks, res, corrida, dictamen, captura, comparar };
  }

  const Motor = { PARAM, plazoMaxPorEdad, parseNeodata, parseCategorias, parseFlex, neoDesdeFlex, evaluar, fechaDeCurp, edadCumplida, edate, parseFecha, fmtFecha, fmtMoney, num, round2, normNombre };
  if (typeof module !== 'undefined' && module.exports) module.exports = Motor;
  else root.Motor = Motor;
})(typeof window !== 'undefined' ? window : globalThis);
