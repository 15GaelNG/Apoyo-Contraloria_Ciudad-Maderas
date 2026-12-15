/* Eficiencia — lógica del panel (Alpine.js). Sin build: este archivo se sirve tal cual. */
(() => {
  'use strict';

  const ICONOS = window.GT_ICONS || {};
  const svg = (n) => `<svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" `
    + `stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICONOS[n] || ''}</svg>`;
  const PAGINAS = { inicio: 'Meses', avance: 'Avance', conexiones: 'Conexiones', ayuda: 'Ayuda' };
  const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre',
    'Noviembre', 'Diciembre'];
  const PASOS = [
    ['revisar', 'Revisar conexiones', 'plug-zap'],
    ['base', 'Usuarios y ventas del cierre', 'database'],
    ['costo', 'Calcular qué falta bajar', 'list-checks'],
    ['descargar', 'Descargar del CRM', 'cloud'],
    ['foto', 'Foto del mes', 'hard-drive'],
    ['sheet', 'Tus excepciones del Sheet', 'file-spreadsheet'],
    ['generar', 'Armar el reporte y el Excel', 'sparkles'],
    ['publicar', 'Publicar en el Sheet', 'external-link'],
  ];

  async function api(ruta, cuerpo) {
    const opt = cuerpo === undefined ? {} :
      { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(cuerpo) };
    let r;
    try { r = await fetch(ruta, opt); }
    catch (e) { window.dispatchEvent(new CustomEvent('efi-offline')); throw e; }
    const datos = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(datos.error || datos.mensaje || `Error ${r.status}`);
    return datos;
  }

  document.addEventListener('alpine:init', () => {
    Alpine.directive('icon', (el, { expression }, { effect, evaluateLater }) => {
      const leer = evaluateLater(expression);
      effect(() => leer((n) => { el.innerHTML = svg(n); }));
    });

    Alpine.data('efi', () => ({
      PASOS, cargando: true, sinConexion: false, cerrada: false, menu: false, ruta: 'inicio',
      st: null, meses: [], fase: 'libre', mesEnCurso: '', plan: null,
      eventos: [], pasos: {}, log: [], final: null, error: false,
      crm: { usuario: '', clave: '' }, toasts: [], confirmarCierre: false, otroMes: '', _es: null, _n: 0,

      async init() {
        const leerRuta = () => { this.ruta = (location.hash.replace('#/', '') || 'inicio'); this.menu = false; };
        window.addEventListener('hashchange', leerRuta);
        window.addEventListener('efi-offline', () => { this.sinConexion = true; });
        leerRuta();
        await this.refrescar();
        this.cargando = false;
        this.escuchar();
        setInterval(() => this.refrescar(), 20000);
      },

      async refrescar(fuerte) {
        try {
          const [st, meses] = await Promise.all([api('/api/estado'), api('/api/meses')]);
          this.st = st; this.meses = meses; this.fase = st.fase; this.plan = st.plan;
          if (st.mes_en_curso) this.mesEnCurso = st.mes_en_curso;
          if (!this.crm.usuario) this.crm.usuario = st.usuario_crm || '';
          if (!this.otroMes) this.otroMes = st.sugerido;
          this.sinConexion = false;
          if (fuerte) this.aviso('Conexiones revisadas');
        } catch (e) { /* el aviso de sin conexión lo pone api() */ }
      },

      escuchar() {
        if (this._es) this._es.close();
        this._es = new EventSource('/api/eventos?desde=' + this._n);
        this._es.onmessage = (m) => {
          const ev = JSON.parse(m.data);
          this._n = ev.n + 1;
          this.recibir(ev);
        };
        this._es.onerror = () => {
          this._es.close();
          setTimeout(() => fetch('/api/ping').then(() => this.escuchar()).catch(() => { this.sinConexion = true; }), 3000);
        };
      },

      recibir(ev) {
        if (ev.paso === 'sesion' || ev.paso === 'google') {
          this.aviso(ev.mensaje, ev.estado === 'error');
          if (ev.estado !== 'inicio') this.refrescar();
          return;
        }
        if (ev.n === 0 || (ev.paso === 'revisar' && ev.estado === 'inicio') || (ev.paso === 'sheet' && ev.estado === 'inicio' && !this.eventos.length)) {
          this.eventos = []; this.pasos = {}; this.log = []; this.final = null; this.error = false;
        }
        if (ev.mes) this.mesEnCurso = ev.mes;
        this.eventos.push(ev);
        if (ev.mensaje) this.log.push(`${(ev.t || '').slice(11)}  ${ev.paso}  ${ev.mensaje}`);
        if (this.log.length > 400) this.log.splice(0, this.log.length - 400);
        if (ev.paso === 'costo' && ev.estado === 'pregunta') {
          this.plan = ev.plan; this.fase = 'esperando_si'; this.ir('avance');
          return;
        }
        if (ev.paso === 'fin') {
          this.final = ev; this.error = ev.estado === 'error'; this.fase = this.error ? 'error' : 'fin';
          this.plan = null;
          this.refrescar();
          return;
        }
        const paso = PASOS.find(([k]) => k === ev.paso);
        if (!paso) return;
        const prev = this.pasos[ev.paso] || {};
        if (ev.estado === 'info' && prev.estado && prev.estado !== 'inicio') return;
        const msj = ev.estado === 'info' && ev.paso === 'descargar' ? (prev.mensaje || '') + '' : ev.mensaje;
        this.pasos = { ...this.pasos, [ev.paso]: { estado: ev.estado === 'info' ? (prev.estado || 'inicio') : ev.estado,
          mensaje: ev.estado === 'info' && ev.paso === 'descargar' ? this.lineaDescarga(ev.mensaje, prev.mensaje) : msj } };
      },

      lineaDescarga(linea, previo) {
        const m = /(\d+)\s*\/\s*(\d+)/.exec(linea || '');
        return m ? `${previo ? previo.split(' · ')[0] : ''} · ${m[1]} de ${m[2]}` : (previo || linea);
      },

      // ----- acciones
      async generar(mes) {
        if (!mes) return;
        const r = await api('/api/generar', { mes });
        if (!r.ok) return this.aviso(r.mensaje || 'No se pudo empezar', true);
        this.mesEnCurso = mes; this.fase = 'trabajando'; this.ir('avance');
      },
      async regenerar(mes) {
        const r = await api('/api/regenerar', { mes });
        if (!r.ok) return this.aviso(r.mensaje || 'No se pudo empezar', true);
        this.mesEnCurso = mes; this.fase = 'trabajando'; this.ir('avance');
      },
      async confirmar(si) { await api('/api/confirmar', { si }); this.plan = null; this.fase = si ? 'trabajando' : 'fin'; },
      async guardarCrm() {
        await api('/api/crm', { usuario: this.crm.usuario, clave: this.crm.clave });
        this.crm.clave = '';
      },
      async conectarGoogle() { await api('/api/google/login', {}); },
      async abrir(que) { const r = await api('/api/abrir', { que }); if (!r.ok) this.aviso(r.mensaje || 'No se pudo abrir', true); },
      async abrirExcel(mes) { const r = await api('/api/abrir', { que: 'excel', mes }); if (!r.ok) this.aviso(r.mensaje || 'No se pudo abrir', true); },
      async mandarError() { const r = await api('/api/error', {}); this.aviso(r.ok ? 'Listo: quedó en tu Escritorio → ' + r.archivo.split('\\').pop() : 'No se pudo', !r.ok); },
      async apagar() {
        const r = await api('/api/apagar', {});
        if (!r.ok) { this.confirmarCierre = false; return this.aviso(r.mensaje, true); }
        this.cerrada = true; this.confirmarCierre = false;
      },
      ir(r) { location.hash = '#/' + r; },
      aviso(texto, malo) {
        const id = Date.now() + Math.random();
        this.toasts.push({ id, texto, malo });
        setTimeout(() => { this.toasts = this.toasts.filter((t) => t.id !== id); }, malo ? 9000 : 4500);
      },

      // ----- lectura
      titulo() { return PAGINAS[this.ruta] || ''; },
      enCurso() { return this.fase === 'trabajando' || this.fase === 'esperando_si'; },
      problemas() { return !this.st || this.st.conexiones.some((c) => c.nivel === 'bad') || (this.st.faltan || []).length > 0; },
      nivelConexiones() {
        if (!this.st) return '';
        const n = this.st.conexiones.map((c) => c.nivel);
        return n.includes('bad') ? 'bad' : n.includes('warn') ? 'warn' : 'ok';
      },
      sugerido() { return this.st && this.meses.find((m) => m.clave === this.st.sugerido); },
      mesesElegibles() {
        const out = []; const [a, m] = (this.st ? this.st.sugerido : '2026-01').split('-').map(Number);
        for (let i = 0; i < 12; i++) { const d = new Date(a, m - 1 - i, 1); out.push(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`); }
        return out;
      },
      nombreMes(c) { if (!c) return ''; const [a, m] = c.split('-').map(Number); return `${MESES[m - 1]} ${a}`; },
      textoFase() { return { libre: 'Sin corrida', trabajando: 'Trabajando…', esperando_si: 'Esperando tu «sí»', fin: 'Terminó', error: 'Se detuvo' }[this.fase] || this.fase; },
      iconoPaso(estado, icono) { return { ok: 'check', error: 'x', aviso: 'triangle-alert', espera: 'timer', inicio: 'loader-circle' }[estado] || icono; },
      saludo() { const h = new Date().getHours(); const n = this.st && this.st.persona ? ', ' + this.st.persona.charAt(0) + this.st.persona.slice(1).toLowerCase() : ''; return (h < 12 ? 'Buenos días' : h < 19 ? 'Buenas tardes' : 'Buenas noches') + n; },
      fecha(iso) { if (!iso) return ''; const d = new Date(iso); return d.toLocaleDateString('es-MX', { day: 'numeric', month: 'short', year: 'numeric' }) + ' · ' + d.toLocaleTimeString('es-MX', { hour: '2-digit', minute: '2-digit' }); },
      fmt(n) { return Number(n || 0).toLocaleString('es-MX'); },
      dinero(n) { return '$' + Number(n || 0).toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); },
      duracion(min) { return min >= 60 ? `${Math.floor(min / 60)} h ${min % 60} min` : `${min} min`; },
    }));
  });
})();
