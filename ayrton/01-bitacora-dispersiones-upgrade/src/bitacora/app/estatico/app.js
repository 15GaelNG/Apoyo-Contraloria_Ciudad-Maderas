/* Bitácora Upgrade — lógica del panel (Alpine.js). Sin build: este archivo se sirve tal cual.
   Para agregar una página: una entrada en PAGINAS, su bloque <template x-if="ruta==='…'"> en index.html
   y, si necesita datos, una ruta /api/… en servidor.py. */
(() => {
  'use strict';

  const ICONOS = window.GT_ICONS || {};
  const svg = (n) => `<svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" `
    + `stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICONOS[n] || ''}</svg>`;

  const PAGINAS = {
    inicio: 'Inicio', generar: 'Generar la hoja del día', historial: 'Historial',
    conexiones: 'Conexiones', ayuda: 'Ayuda', programa: 'Programa',
  };
  const PASOS = [
    ['revisar', 'Revisar conexiones', 'plug-zap'],
    ['lotes', 'Leer tu bitácora', 'file-spreadsheet'],
    ['costo', 'Calcular cuánto descargar', 'list-checks'],
    ['descargar', 'Descargar del CRM', 'cloud'],
    ['generar', 'Armar la hoja', 'sparkles'],
    ['publicar', 'Publicar en Google Sheets', 'external-link'],
  ];
  const COMO_COPIAR = {
    neo: ['Abre <b>Neodata</b> en tu Chrome y entra como siempre.',
          'Presiona <b>F12</b> → pestaña <b>Application</b> → <b>Cookies</b> → <code>bi-maderas.gphsis.com</code>.',
          'Copia el <b>Value</b> de <code>ci_session</code> y pégalo aquí abajo.'],
    gph: ['Abre <b>clientes.gphsis.com</b> en tu Chrome y entra como siempre.',
          'Presiona <b>F12</b> → pestaña <b>Application</b> → <b>Local Storage</b> → <code>clientes.gphsis.com</code>.',
          'Copia el valor de <code>token</code> y pégalo aquí abajo.'],
    crm: ['Abre el <b>CRM</b> en tu Chrome y entra como siempre.',
          'Presiona <b>F12</b> → <b>Application</b> → <b>Cookies</b> → <code>maderascrm.gphsis.com</code>.',
          'Copia el <b>Value</b> de <code>session_sisfusion</code> y pégalo aquí abajo.'],
  };
  const MAXIMO = { v: 0 };   // el % más alto mostrado: la barra nunca retrocede
  const ICONO_CONEXION = { google: 'cloud', crm: 'database', neo: 'key-round', gph: 'key-round' };

  async function api(ruta, cuerpo) {
    const opt = cuerpo === undefined ? {} :
      { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(cuerpo) };
    let r;
    try { r = await fetch(ruta, opt); }
    catch (e) { window.dispatchEvent(new CustomEvent('bit-offline')); throw e; }
    const datos = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(datos.error || `Error ${r.status}`);
    return datos;
  }

  const fecha = (iso) => {
    if (!iso) return '';
    const d = new Date(iso.length <= 10 ? iso + 'T12:00:00' : iso);
    return d.toLocaleDateString('es-MX', { weekday: 'short', day: 'numeric', month: 'short' })
      + (iso.length > 10 ? ' · ' + d.toLocaleTimeString('es-MX', { hour: '2-digit', minute: '2-digit' }) : '');
  };

  document.addEventListener('alpine:init', () => {
    Alpine.directive('icon', (el, { expression }, { effect, evaluateLater }) => {
      const leer = evaluateLater(expression);
      effect(() => leer((n) => { el.innerHTML = svg(n); }));
    });

    Alpine.data('bit', () => ({
      cargando: true, sinConexion: false, cerrada: false, menu: false, confirmarCierre: false,
      ruta: 'inicio', tema: localStorage.getItem('bit-tema') || 'auto',
      st: null, res: null, corridas: [], toasts: [], modo: '', entrando: null,
      // corrida
      fase: 'libre', pasos: {}, fuentes: [], plan: null, final: null, log: [], fuente: null, ultimo: -1,
      inicioCorrida: null, ahora: Date.now(),
      // conexiones
      pegar: { id: null, valor: '' }, crm: { abierto: false, usuario: '', clave: '', guardando: false }, actualizando: false, actualizacion: null, paquete: null,
      // modo técnico (costos, fuentes y bitácora de la terminal): apagado = la experiencia sencilla de Bere
      tecnico: localStorage.getItem('bit-tecnico') === '1',
      // vista sencilla: lote en curso, últimos lotes, ritmo real (para el tiempo restante)
      loteActual: '', filasActual: null, recientes: [], ritmo: [], ultimoPulso: Date.now(),
      PASOS, PAGINAS,

      async init() {
        this.aplicarTema();
        window.addEventListener('hashchange', () => this.leerRuta());
        window.addEventListener('bit-offline', () => { if (!this.cerrada) this.sinConexion = true; });
        this.leerRuta();
        this.reiniciarPasos();
        await this.refrescar();
        this.cargando = false;
        if (['calculando', 'esperando_si', 'trabajando'].includes(this.st?.fase)) this.escuchar();
        setInterval(() => { this.ahora = Date.now(); }, 1000);
        setInterval(() => { if (!this.enCurso()) this.refrescar(); }, 45000);
      },

      // ── navegación ──
      leerRuta() { const r = (location.hash || '#/inicio').replace('#/', ''); this.ruta = PAGINAS[r] ? r : 'inicio'; this.menu = false; },
      ir(r) { location.hash = '#/' + r; },
      titulo() { return PAGINAS[this.ruta] || ''; },

      // ── tema ──
      aplicarTema() {
        if (this.tema === 'auto') document.documentElement.removeAttribute('data-theme');
        else document.documentElement.setAttribute('data-theme', this.tema);
      },
      cambiarTema() {
        this.tema = { auto: 'light', light: 'dark', dark: 'auto' }[this.tema];
        localStorage.setItem('bit-tema', this.tema); this.aplicarTema();
      },
      nombreTema() { return { auto: 'Tema: automático', light: 'Tema: claro', dark: 'Tema: oscuro' }[this.tema]; },
      iconoTema() { return { auto: 'monitor', light: 'sun', dark: 'moon' }[this.tema]; },

      // ── datos ──
      async refrescar() {
        try {
          const [st, res, cor] = await Promise.all([api('/api/estado'), api('/api/resumen'), api('/api/corridas')]);
          this.st = st; this.res = res; this.corridas = cor; this.sinConexion = false;
          if (!this.enCurso() && st.fase && st.fase !== 'libre' && this.fase === 'libre') this.fase = st.fase;
        } catch (e) { /* el aviso de sin conexión lo pone api() */ }
      },
      saludo() {
        const h = new Date().getHours();
        const quien = (this.st?.persona || '').toLowerCase().replace(/^./, (c) => c.toUpperCase());
        return (h < 12 ? 'Buenos días' : h < 19 ? 'Buenas tardes' : 'Buenas noches') + (quien ? `, ${quien}` : '');
      },
      // La pestaña de hoy ya existe en el libro de Bere: «Generar» la ACTUALIZA (mientras corre, se queda el modo del clic).
      actualiza() { return this.modo ? this.modo === 'actualizar' : this.st?.libro_bere?.existe === true; },
      verbo() { return this.modo === 'actualizar' ? 'Actualizando' : 'Generando'; },
      hojaDeHoy() { const u = this.st?.ultima; return u && u.dia === this.st.hoy && u.resultado === 'ok'; },
      problemas() { return (this.st?.conexiones || []).filter((c) => c.nivel === 'bad').length + (this.st?.faltan?.length || 0); },
      nivelConexiones() {
        const n = (this.st?.conexiones || []).map((c) => c.nivel);
        return n.includes('bad') ? 'bad' : n.includes('warn') ? 'warn' : 'ok';
      },
      fecha, fmt(n) { return (n ?? 0).toLocaleString('es-MX'); },
      pct(n) { const t = Math.max(...Object.values(this.res?.etiquetas || { a: 1 })); return Math.round((n / t) * 100); },
      iconoConexion(id) { return ICONO_CONEXION[id] || 'plug-zap'; },
      comoCopiar(id) { return COMO_COPIAR[id] || []; },
      aviso(texto, malo = false) {
        const t = { id: Date.now() + Math.random(), texto, malo };
        this.toasts.push(t); setTimeout(() => { this.toasts = this.toasts.filter((x) => x.id !== t.id); }, 5000);
      },

      // ── corrida ──
      enCurso() { return ['calculando', 'esperando_si', 'trabajando'].includes(this.fase); },
      reiniciarPasos() { this.pasos = Object.fromEntries(PASOS.map(([k]) => [k, { estado: '', mensaje: '' }])); },
      async generar() {
        this.reiniciarPasos(); this.fuentes = []; this.plan = null; this.final = null; this.log = []; this.ultimo = -1;
        this.recientes = []; this.loteActual = ''; this.ritmo = []; MAXIMO.v = 0; this.ultimoPulso = Date.now();
        this.inicioCorrida = Date.now(); document.title = 'Bitácora Upgrade';
        this.modo = this.st?.libro_bere?.existe === true ? 'actualizar' : 'crear';
        // Pedir permiso para avisar al terminar (tiene que ser con el clic de la persona).
        try { if ('Notification' in window && Notification.permission === 'default') Notification.requestPermission(); } catch (e) { /* sin avisos */ }
        if (this.fuente) { this.fuente.close(); this.fuente = null; }
        this.ir('generar');
        const r = await api('/api/costo', {});
        if (!r.ok) { this.aviso(r.mensaje || 'Ya hay una corrida en curso', true); }
        this.fase = 'calculando';
        this.escuchar();
      },
      escuchar() {
        if (this.fuente) return;
        this.fuente = new EventSource('/api/eventos?desde=0');
        this.fuente.onmessage = (m) => this.evento(JSON.parse(m.data));
      },
      evento(ev) {
        if (ev.n <= this.ultimo) return;
        this.ultimo = ev.n;
        this.ultimoPulso = Date.now();
        this.log.push(`[${(ev.t || '').slice(11)}] ${ev.paso}: ${ev.mensaje}`);
        if (this.log.length > 800) this.log.splice(0, 200);
        if (!this.inicioCorrida && ev.t) this.inicioCorrida = new Date(ev.t).getTime();

        if (ev.paso === 'sesion') {
          if (ev.estado === 'inicio') { this.entrando = ev.sistema; this.aviso(ev.mensaje); return; }
          this.entrando = null;
          this.aviso((ev.estado === 'ok' ? '✓ ' : '') + ev.mensaje, ev.estado !== 'ok');
          if (ev.estado === 'ok') { this.pegar = { id: null, valor: '' }; setTimeout(() => this.refrescar(), 400); }
          return;
        }
        if (ev.paso === 'google') {
          if (ev.estado !== 'inicio') { this.aviso(ev.mensaje, ev.estado !== 'ok'); this.refrescar(); }
          return;
        }
        if (ev.paso === 'costo' && ev.plan) {           // 'pregunta' (modo técnico) o aprobado solo (modo sencillo)
          this.plan = ev.plan;
          this.pasos.costo = { estado: 'ok', mensaje: `~${this.fmt(ev.plan.peticiones)} peticiones` };
          if (!this.fuentes.length) this.fuentes = ev.plan.pasos.map((p) => ({
            titulo: p.titulo, estado: '', mensaje: p.costo, linea: '', hechos: 0,
            peticiones: Math.max(1, p.peticiones || 1), total: Math.max(1, (p.peticiones || 2) - 1) }));
          if (ev.estado === 'pregunta') {
            // Modo sencillo: presionar «Generar» ya fue el «sí» (por si el servidor todavía es de antes y pregunta).
            // Solo si la pregunta está esperando AHORA (al recargar la página se repiten los eventos viejos).
            const viva = this.fase === 'calculando' || this.st?.fase === 'esperando_si';
            this.fase = 'esperando_si';
            if (!this.tecnico && viva) this.decidir(true);
          } else {
            this.fase = 'trabajando';
          }
          return;
        }
        if (ev.paso === 'descargar') {
          const f = ev.i ? this.fuentes[ev.i - 1] : this.fuentes.find((x) => x.estado === 'inicio');
          if (ev.estado === 'lotes') {                    // cuántos lotes trae esta descarga (para el % real)
            if (f) f.total = Math.max(1, ev.total || 1);
            return;
          }
          if (ev.estado === 'info') {
            if (f) f.linea = ev.mensaje;
            // Al empezar, dl dice «elementos N» y «por bajar M»: lo demás ya se bajó hoy (se retoma, no se repite).
            // La barra de ese paso cuenta solo lo que falta, y se avisa cuánto se aprovechó.
            const el = String(ev.mensaje || '').match(/^\s*elementos\s+([\d,]+)\s*$/);
            const pb = String(ev.mensaje || '').match(/^\s*por bajar\s+([\d,]+)\s*$/);
            if (f && el) f.elementos = +el[1].replace(/,/g, '');
            if (f && pb) {
              const falta = +pb[1].replace(/,/g, '');
              f.total = Math.max(1, falta);
              const ya = (f.elementos || 0) - falta;
              if (ya > 0) {
                f.retomados = ya;
                f.linea = `Retomando: ${this.fmt(ya)} de ${this.fmt(f.elementos)} ya estaban de hoy`;
                this.aviso(`${f.titulo}: se retoma donde se quedó (${this.fmt(ya)} ya estaban, faltan ${this.fmt(falta)})`);
              }
            }
            // dl imprime una línea por lote terminado: «✓ CNCQRO-ORTH-144   38 filas»
            const m = String(ev.mensaje || '').match(/^[✓✔✗×!]\s+([A-ZÑ0-9]+-[A-ZÑ0-9]+-[A-ZÑ0-9]+)(?:\s+(\d+)\s+fila)?/);
            if (m && f) {
              f.hechos = (f.hechos || 0) + 1;
              this.loteActual = m[1];
              this.filasActual = m[2] ? +m[2] : null;
              this.recientes.unshift({ lote: m[1], k: ev.n });
              if (this.recientes.length > 14) this.recientes.pop();
              if (ev.t) { this.ritmo.push(new Date(ev.t).getTime()); if (this.ritmo.length > 40) this.ritmo.shift(); }
            }
          } else if (f) {
            f.estado = ev.estado; f.mensaje = ev.mensaje; f.linea = '';
            // Falla pasajera: el motor espera y reintenta solo (no hay que hacer nada)
            if (ev.estado === 'espera' && Date.now() - (ev.t ? new Date(ev.t).getTime() : 0) < 60000) this.aviso(ev.mensaje);
          }
          if (ev.estado !== 'info') {
            const hechos = this.fuentes.filter((x) => ['ok', 'aviso'].includes(x.estado)).length;
            this.pasos.descargar = { estado: hechos === this.fuentes.length ? 'ok' : 'inicio',
                                     mensaje: `${hechos} de ${this.fuentes.length} fuentes` };
          }
          return;
        }
        if (ev.paso === 'fin') { this.terminar(ev); return; }
        if (this.pasos[ev.paso]) {
          if (ev.estado === 'info') { if (this.pasos[ev.paso].estado !== 'ok') this.pasos[ev.paso].mensaje = ev.mensaje; }
          else this.pasos[ev.paso] = { estado: ev.estado, mensaje: ev.mensaje };
          if (ev.paso !== 'costo' && ev.estado === 'inicio') this.fase = this.plan ? 'trabajando' : 'calculando';
        }
      },
      async decidir(si) {
        this.fase = si ? 'trabajando' : 'fin';
        if (si) this.pasos.descargar = { estado: 'inicio', mensaje: 'Empezando…' };
        await api('/api/confirmar', { si });
      },
      terminar(ev) {
        this.fase = ev.estado === 'error' ? 'error' : 'fin';
        this.final = ev;
        this.modo = '';   // terminó: «¿ya existe?» vuelve a salir del estado del servidor (la pestaña pudo crearse)
        this.refrescar();
        if (ev.url) {
          document.title = '✓ Tu hoja está lista · Bitácora';
          const vivo = Date.now() - (ev.t ? new Date(ev.t).getTime() : 0) < 120000;   // no festejar al recargar días después
          if (vivo) {
            this.confeti();
            this.avisarWindows(ev.modo === 'actualizada' ? '¡Tu hoja quedó actualizada! 🎉' : '¡Tu hoja está lista! 🎉', 'Ya la puedes abrir desde la Bitácora.');
          }
        } else if (ev.estado === 'error' && Date.now() - (ev.t ? new Date(ev.t).getTime() : 0) < 120000) {
          document.title = '⚠ La Bitácora necesita tu ayuda';
          this.avisarWindows('La Bitácora necesita tu ayuda', String(ev.mensaje || 'No se pudo terminar.').slice(0, 180));
        }
        for (const k of Object.keys(this.pasos)) if (this.pasos[k].estado === 'inicio') this.pasos[k].estado = ev.estado === 'error' ? 'error' : 'ok';
        if (this.fuente) { this.fuente.close(); this.fuente = null; }
        this.refrescar();
      },
      transcurrido() {
        if (!this.inicioCorrida) return '';
        const s = Math.max(0, Math.round((this.ahora - this.inicioCorrida) / 1000));
        const h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), x = s % 60;
        return (h ? `${h}:` : '') + `${String(m).padStart(h ? 2 : 1, '0')}:${String(x).padStart(2, '0')}`;
      },
      // ── modo sencillo: una sola barra y frases amables ──
      progreso() {
        // % real, ponderado por cuántas peticiones lleva cada descarga, y que NUNCA retrocede
        // (una barra que regresa o se frena al final hace que la espera se sienta más larga).
        let v = 1;
        if (this.final?.url) v = 100;
        else {
          const p = this.pasos, ok = (k) => p[k].estado === 'ok', va = (k) => !!p[k].estado;
          if (va('publicar')) v = ok('publicar') ? 100 : 97;
          else if (va('generar')) v = ok('generar') ? 95 : 91;
          else if (this.fuentes.length && (va('descargar') || this.fase === 'trabajando')) {
            let hecho = 0, total = 0;
            for (const f of this.fuentes) {
              const w = f.peticiones || 1;
              total += w;
              if (['ok', 'aviso'].includes(f.estado)) hecho += w;
              else if (f.estado === 'inicio') hecho += w * Math.min(0.99, (f.hechos || 0) / Math.max(1, f.total || 1));
            }
            v = 8 + 82 * hecho / Math.max(1, total);
          } else if (ok('costo')) v = 8;
          else if (ok('lotes')) v = 6;
          else if (va('lotes')) v = 4;
          else if (ok('revisar')) v = 2;
        }
        MAXIMO.v = Math.max(MAXIMO.v, Math.round(v));   // fuera del estado reactivo: no dispara redibujos en cadena
        return MAXIMO.v;
      },
      etapas() {
        const p = this.pasos, est = (...ks) => ks.every((k) => p[k].estado === 'ok') ? 'ok'
          : ks.some((k) => p[k].estado) ? 'va' : '';
        return [
          { nombre: 'Preparar', icono: 'plug-zap', estado: est('revisar', 'lotes', 'costo') },
          { nombre: 'Traer lo nuevo del CRM', icono: 'cloud', estado: this.fuentes.length && this.fuentes.every((f) => ['ok', 'aviso'].includes(f.estado)) ? 'ok' : (p.descargar.estado ? 'va' : '') },
          { nombre: 'Revisar lote por lote', icono: 'sparkles', estado: est('generar') },
          { nombre: this.modo === 'actualizar' ? 'Actualizar tu hoja' : 'Publicar tu hoja', icono: 'file-spreadsheet', estado: est('publicar') },
        ];
      },
      fuenteActual() { return this.fuentes.find((f) => f.estado === 'inicio') || null; },
      avanceFuente() { const f = this.fuenteActual(); return f ? Math.min(100, Math.round(100 * (f.hechos || 0) / Math.max(1, f.total || 1))) : 0; },
      lotesHechos() { return this.fuentes.reduce((a, f) => a + (f.hechos || 0), 0); },
      nombreAmable(t) {
        const s = String(t || '');
        if (/Ventanita/i.test(s)) return 'Revisando cuánto dinero tiene cada lote';
        if (/proceso/i.test(s)) return 'Buscando la fecha de jurídico';
        if (/contrataci/i.test(s)) return 'Revisando el historial de contratación';
        if (/Estados de cuenta/i.test(s)) return 'Contando mensualidades';
        if (/montos/i.test(s)) return 'Verificando montos';
        if (/Panel/i.test(s)) return 'Abriendo el panel de dispersión';
        if (/Reporte/i.test(s)) return 'Leyendo el reporte de ventas';
        return s;
      },
      detalleActual() {
        const f = this.fuenteActual();
        if (!f) return this.pasos.generar.estado ? 'Aplicando las reglas a cada lote' : 'Revisando conexiones y tu bitácora';
        const n = Math.min(f.hechos || 0, f.total || 0);
        return this.nombreAmable(f.titulo) + (f.total > 1 ? ` · lote ${this.fmt(n)} de ${this.fmt(f.total)}` : '');
      },
      segPorPeticion() {
        // El ritmo REAL (lotes recientes); si aún no hay, el de la configuración (~5 s).
        const r = this.ritmo;
        if (r.length >= 5) return Math.max(1, (r[r.length - 1] - r[0]) / 1000 / (r.length - 1));
        if (this.plan && this.plan.peticiones) return Math.max(1, (this.plan.minutos * 60) / this.plan.peticiones);
        return 5.25;
      },
      restante() {
        if (!this.fuentes.length) return '…';
        let pend = 0;
        for (const f of this.fuentes) {
          if (['ok', 'aviso'].includes(f.estado)) continue;
          pend += f.estado === 'inicio' ? Math.max(0, (f.total || 0) - (f.hechos || 0)) : (f.peticiones || 1);
        }
        const s = pend * this.segPorPeticion() + (this.pasos.publicar.estado ? 15 : 60);
        if (s < 60) return '< 1 min';
        if (s < 3600) return `~${Math.round(s / 60)} min`;
        return `~${Math.floor(s / 3600)} h ${Math.round((s % 3600) / 60)} min`;
      },
      estancado() { return this.enCurso() && this.fase === 'trabajando' && Date.now() - this.ultimoPulso > 45000 && this.ahora > 0 && !this.enEspera(); },
      hoyLargo() { return new Date().toLocaleDateString('es-MX', { weekday: 'long', day: 'numeric', month: 'long' }); },
      mensajeDivertido() {
        // Cambia cada ~9 s: algo que leer mientras espera (la atención se va a la retroalimentación, no a la espera).
        const n = this.lotesHechos(), l = this.loteActual, r = this.res;
        const lista = [
          'Consultando la información en el CRM 📡',
          'Vamos a un ritmo cuidadoso para no saturar el sistema ✨',
          l ? `${l} revisado ✅` : 'Preparando la revisión 🔧',
          n ? `${this.fmt(n)} lotes revisados hasta ahora. Todo en orden 💪` : 'Organizando la lista de lotes 📋',
          'Puedes seguir con tus pendientes; aquí avanzamos ☕',
          'Revisamos cada lote a detalle para que tú te enfoques en decidir 🎯',
          r && r.hay ? `En la última hoja quedaron ${this.fmt(r.dispersar)} lotes listos para dispersar 💸` : 'Validando dinero nuevo, mensualidades y comisionistas 🔍',
          'Puedes minimizar esta ventana: te avisamos al terminar 🔔',
          'Separando lo que ya se puede dispersar de lo que requiere revisión 🗂️',
        ];
        return lista[Math.floor(this.ahora / 9000) % lista.length];
      },
      confeti() {
        const colores = ['#B4A169', '#CDBB86', '#06263A', '#2E7D4F', '#006699', '#E1D3A8'];
        const capa = document.createElement('div');
        capa.className = 'confeti';
        for (let i = 0; i < 110; i++) {
          const c = document.createElement('i');
          c.style.left = Math.random() * 100 + 'vw';
          c.style.background = colores[i % colores.length];
          c.style.animationDelay = Math.random() * 0.6 + 's';
          c.style.animationDuration = 2.2 + Math.random() * 1.6 + 's';
          c.style.transform = `rotate(${Math.random() * 360}deg)`;
          capa.appendChild(c);
        }
        document.body.appendChild(capa);
        setTimeout(() => capa.remove(), 4500);
      },
      enEspera() { return this.final ? null : this.fuentes.find((f) => f.estado === 'espera') || null; },
      avisarWindows(titulo, cuerpo) {
        // Notificación de Windows (con su sonido). Solo si la persona no está viendo la ventana.
        try {
          if (document.hasFocus() && !document.hidden) return;
          if ('Notification' in window && Notification.permission === 'granted')
            new Notification(titulo, { body: cuerpo, icon: 'icono-192.png', requireInteraction: true });
        } catch (e) { /* sin avisos */ }
      },
      frase() {
        const p = this.pasos, va = (k) => !!p[k].estado;
        if (this.final) return this.final.url ? '¡Tu hoja está lista!' : (this.final.estado === 'error' ? 'No se pudo terminar' : 'Listo');
        if (va('publicar')) return 'Publicando tu hoja en Google Sheets…';
        if (va('generar')) return 'Revisando lote por lote…';
        if (this.enEspera()) return 'Esperando al CRM para reintentar…';
        if (this.fuentes.length && this.fase === 'trabajando') return 'Trayendo lo nuevo del CRM…';
        return 'Revisando tus conexiones y tu bitácora…';
      },
      cambiarTecnico() {
        this.tecnico = !this.tecnico;
        localStorage.setItem('bit-tecnico', this.tecnico ? '1' : '0');
      },
      iconoPaso(estado, icono) {
        return { ok: 'check', error: 'x', aviso: 'triangle-alert', espera: 'timer', inicio: 'loader-circle', info: 'loader-circle' }[estado] || icono;
      },
      ayudaError() {
        const s = this.final?.sistema;
        if (s === 'neo' || s === 'gph') return 'Pega tu sesión de nuevo en Conexiones y vuelve a generar: lo ya descargado no se repite.';
        if (s === 'crm') return 'Revisa tu usuario y contraseña del CRM.';
        if ((this.final?.mensaje || '').includes('Generar')) return 'Si vuelve a fallar, ve a Ayuda y presiona «Mandar error a Ayrton».';
        return 'Puedes volver a presionar «Generar»: lo ya descargado hoy no se repite. Si sigue fallando, ve a Ayuda y presiona «Mandar error a Ayrton».';
      },

      // ── conexiones ──
      abrirPegar(id) { this.pegar = this.pegar.id === id ? { id: null, valor: '' } : { id, valor: '' }; },
      async guardarSesion() {
        if (!this.pegar.valor.trim()) return;
        this.escuchar();
        const valor = this.pegar.valor; this.pegar.valor = '';
        await api('/api/sesion', { sistema: this.pegar.id, valor });
      },
      abrirCrm(c) { this.crm = { abierto: !this.crm.abierto || false, usuario: (c && c.usuario) || '', clave: '', guardando: false }; },
      async guardarCrm() {
        if (!this.crm.usuario.trim()) { this.aviso('Escribe tu usuario del CRM', true); return; }
        this.escuchar(); this.crm.guardando = true;
        const clave = this.crm.clave; this.crm.clave = '';
        try {
          const r = await api('/api/crm', { usuario: this.crm.usuario, clave });
          if (r.ok) { this.crm.abierto = false; this.aviso('Usuario del CRM guardado'); await this.refrescar(); }
        } finally { this.crm.guardando = false; }
      },
      // Entrar a CRM / Neodata / GPH con su cuenta de Google (el Downloader abre la ventana y guarda la sesión)
      async entrar(id) { this.escuchar(); this.entrando = id; await api('/api/sistema/login', { sistema: id }); },
      pendientes() { return (this.st?.conexiones || []).filter((c) => c.nivel === 'bad'); },
      async conectarGoogle() { this.escuchar(); await api('/api/google/login', {}); this.aviso('Se abrió una pestaña para entrar con Google'); },

      // ── programa / ayuda ──
      hayNovedades() { return Object.keys(this.st?.novedades || {}).length > 0; },
      textoNovedades() {
        return Object.entries(this.st?.novedades || {})
          .map(([n, v]) => `${n}: ${v.faltan} ${v.faltan === 1 ? 'cambio' : 'cambios'}`).join(' · ');
      },
      async actualizar() {
        this.actualizando = true; this.actualizacion = null;
        try { this.actualizacion = await api('/api/actualizar', {}); } finally { this.actualizando = false; }
      },
      async mandarError() { this.paquete = await api('/api/error', {}); },
      async abrirCarpeta(que) { const r = await api('/api/abrir', { que }); if (!r.ok) this.aviso('No se pudo abrir la carpeta', true); },
      async cerrar() {
        const r = await api('/api/apagar', {});
        if (!r.ok) { this.aviso(r.mensaje, true); this.confirmarCierre = false; return; }
        this.cerrada = true;
      },
    }));
  });
})();
