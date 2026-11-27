// ==UserScript==
// @name         Calendario Fiscalización — Importar programación desde Excel
// @namespace    coyote.dgfis
// @version      1.2.0
// @description  Carga masiva de actividades en el Calendario Dinámico desde un Excel, con repeticiones por días de la semana, vista previa y control de duplicados.
// @match        https://calendario-fiscalizacion.web.app/*
// @homepageURL  https://github.com/search00-sketch/calendario-importador
// @updateURL    https://raw.githubusercontent.com/search00-sketch/calendario-importador/main/calendario-importador-excel.user.js
// @downloadURL  https://raw.githubusercontent.com/search00-sketch/calendario-importador/main/calendario-importador-excel.user.js
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// @grant        none
// @run-at       document-idle
// ==/UserScript==

(function () {
  'use strict';

  /* ============ constantes ============ */
  const FB = 'https://www.gstatic.com/firebasejs/12.4.0/';
  const DIAS = ['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'];
  const LOTE = 200;                 // actividades por lote (cada una = 2 escrituras; tope Firestore 500)
  const MAX_DIAS_RANGO = 370;
  const MAX_TOTAL = 3000;
  const KEY_ULT = 'calImport.ultima';
  const KEY_GEO = 'calImport.geo';

  const COLS = {
    tipo: ['tipo de trabajo', 'tipo', 'trabajo', 'actividad'],
    lugar: ['lugar', 'direccion', 'ubicacion'],
    poligono: ['poligono', 'poligonos', 'poligono vna', 'zona', 'zonas'],
    fecha: ['fecha', 'fechas'],
    desde: ['fecha desde', 'desde', 'fecha inicio', 'inicio'],
    hasta: ['fecha hasta', 'hasta', 'fecha fin', 'fin'],
    dias: ['dias', 'dias de la semana', 'repetir', 'repite'],
    excluir: ['excluir', 'excepto', 'salvo', 'feriados'],
    hora: ['hora desde', 'hora', 'hora inicio', 'horario desde'],
    horaFin: ['hora hasta', 'hora fin', 'horario hasta'],
    equipos: ['equipos', 'equipos asignados', 'equipo'],
    obs: ['observaciones', 'obs', 'observacion', 'notas'],
    noProg: ['no programada', 'no programado', 'no prog', 'noprog']
  };

  /* ============ utilidades puras (testeables) ============ */
  const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().replace(/\s+/g, ' ').trim();
  const pad = n => String(n).padStart(2, '0');
  const ymdUTC = d => `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  const deYMD = s => { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); };
  const ddmm = s => { const [y, m, d] = s.split('-'); return `${d}/${m}/${y}`; };
  const diaSemana = s => deYMD(s).getUTCDay();

  function valida(y, mo, d) {
    const dt = new Date(Date.UTC(y, mo - 1, d));
    return dt.getUTCFullYear() === y && dt.getUTCMonth() === mo - 1 && dt.getUTCDate() === d ? ymdUTC(dt) : null;
  }
  function anioPorDefecto(mes, hoy) {
    // dd/mm sin año: año actual, salvo que el mes haya quedado más de 2 meses atrás (entonces el que viene)
    const y = hoy.getFullYear();
    return mes < hoy.getMonth() + 1 - 2 ? y + 1 : y;
  }
  function parseFecha(v, hoy = new Date()) {
    if (v === '' || v == null) return null;
    if (typeof v === 'number') {
      if (v > 20000 && v < 80000) return ymdUTC(new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000));
      return null;
    }
    if (v instanceof Date) return `${v.getFullYear()}-${pad(v.getMonth() + 1)}-${pad(v.getDate())}`;
    const s = String(v).trim();
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) return valida(+m[1], +m[2], +m[3]);
    m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})(?:[\/.\-](\d{2,4}))?$/);
    if (m) {
      let y = m[3] ? +m[3] : anioPorDefecto(+m[2], hoy);
      if (y < 100) y += 2000;
      return valida(y, +m[2], +m[1]);
    }
    return null;
  }
  // Devuelve { fechas: [...], malas: [...] }
  function parseListaFechas(v, hoy) {
    if (v === '' || v == null) return { fechas: [], malas: [] };
    if (typeof v !== 'string') { const f = parseFecha(v, hoy); return f ? { fechas: [f], malas: [] } : { fechas: [], malas: [String(v)] }; }
    const fechas = [], malas = [];
    v.split(/[;,\n]|\s+y\s+/).map(x => x.trim()).filter(Boolean).forEach(x => {
      const f = parseFecha(x, hoy); if (f) fechas.push(f); else malas.push(x);
    });
    return { fechas, malas };
  }

  function parseHora(v) {
    if (v === '' || v == null) return '';
    let min = null;
    if (typeof v === 'number') {
      if (v >= 0 && v < 1) min = Math.round(v * 1440);
      else if (Number.isInteger(v) && v >= 0 && v <= 23) min = v * 60;
      else if (v > 1 && v % 1) min = Math.round((v % 1) * 1440);   // fecha + hora en la misma celda
    } else if (v instanceof Date) {
      min = v.getHours() * 60 + v.getMinutes();
    } else {
      const s = norm(v).replace(/\s*(hs|h|hrs|horas)\.?$/, '');
      const m = s.match(/^(\d{1,2})(?:[:.](\d{2}))?$/);
      if (m && +m[1] <= 23 && (!m[2] || +m[2] <= 59)) min = +m[1] * 60 + (m[2] ? +m[2] : 0);
    }
    if (min == null) return null;
    if (min >= 1440) min = 1439;
    return `${pad(Math.floor(min / 60))}:${pad(min % 60)}`;
  }

  const TOK = {
    d: 0, do: 0, dom: 0, domingo: 0, domingos: 0,
    l: 1, lu: 1, lun: 1, lunes: 1,
    m: 2, ma: 2, mar: 2, martes: 2,
    x: 3, mi: 3, mie: 3, miercoles: 3,
    j: 4, ju: 4, jue: 4, jueves: 4,
    v: 5, vi: 5, vie: 5, viernes: 5,
    s: 6, sa: 6, sab: 6, sabado: 6, sabados: 6
  };
  // null = todos los días; array de números (0=domingo); { error }
  function parseDias(v) {
    const s = norm(v).replace(/\./g, '');
    if (!s) return null;
    if (/^(todos|todos los dias|diario|todos los dias de la semana)$/.test(s)) return [0, 1, 2, 3, 4, 5, 6];
    if (/^(sadofe|fin de semana|finde|fines de semana)$/.test(s)) return [6, 0];
    if (/^(lav|habiles|dias habiles)$/.test(s)) return [1, 2, 3, 4, 5];
    const set = new Set();
    if (/^[lmxjvsd]{2,7}$/.test(s)) { for (const c of s) set.add(TOK[c]); return [...set].sort(); }
    const t = s.replace(/-/g, ' a ').split(/[\s,;\/+]+/).filter(x => x && x !== 'y' && x !== 'e');
    for (let i = 0; i < t.length; i++) {
      if (t[i] === 'a' || t[i] === 'al') {
        const a = TOK[t[i - 1]], b = TOK[t[i + 1]];
        if (a == null || b == null) return { error: `no entiendo el rango "${v}"` };
        for (let k = a; ; k = (k + 1) % 7) { set.add(k); if (k === b) break; }
        i++; continue;
      }
      const n = TOK[t[i]];
      if (n == null) return { error: `no entiendo "${t[i]}" en días` };
      set.add(n);
    }
    return [...set].sort();
  }

  function siNo(v) {
    if (typeof v === 'boolean') return v;
    return /^(si|s|x|true|verdadero|1)$/.test(norm(v));
  }

  // Polígonos: mismo texto de "lugar" que arma la página (textoZonas)
  function textoPol(nombres) {
    const unir = l => (l.length === 1 ? l[0] : `${l.slice(0, -1).join(', ')} y ${l[l.length - 1]}`);
    let s = unir(nombres);
    for (let n = nombres.length - 1; s.length > 200 && n > 0; n--) s = `${nombres.slice(0, n).join(', ')} y ${nombres.length - n} más`;
    return s.slice(0, 200);
  }
  // polis = contenido de data/poligonos_vna.json ([{id, nombre, centro:[lat,lng]}]), en el orden del archivo
  function resolverPoligonos(txt, polis) {
    const idx = new Map();
    polis.forEach((p, i) => { idx.set(norm(p.nombre), i); idx.set(norm(p.id), i); });
    const malos = [], elegidos = new Set();
    String(txt).split(/[;,\n]|\s+y\s+/).map(x => x.trim()).filter(Boolean).forEach(x => {
      const i = idx.get(norm(x));
      if (i == null) malos.push(x); else elegidos.add(i);
    });
    const orden = [...elegidos].sort((a, b) => a - b);
    return {
      malos,
      ids: orden.map(i => polis[i].id),
      nombres: orden.map(i => polis[i].nombre),
      centro: orden.length ? polis[orden[0]].centro : null
    };
  }

  // Busca la fila de encabezados y arma { campo: índiceDeColumna }
  function mapearEncabezados(filas) {
    for (let r = 0; r < Math.min(filas.length, 10); r++) {
      const map = {};
      (filas[r] || []).forEach((h, c) => {
        const n = norm(h).replace(/\*/g, '').trim();
        for (const [campo, alias] of Object.entries(COLS)) if (alias.includes(n) && map[campo] == null) map[campo] = c;
      });
      if (map.tipo != null && (map.lugar != null || map.poligono != null)) return { fila: r, map };
    }
    return null;
  }

  // filas = array de arrays (sheet_to_json header:1 raw:true). Devuelve el plan expandido.
  // polis: lista de polígonos si el usuario puede usarlos (VNA); null si no.
  function armarPlan(filas, hoy = new Date(), polis = null) {
    const enc = mapearEncabezados(filas);
    if (!enc) return { error: 'No encontré los encabezados. Tiene que haber al menos las columnas "Tipo de trabajo" y "Lugar" (o "Polígono").' };
    const { map } = enc;
    const cel = (row, campo) => (map[campo] == null ? '' : row[map[campo]]);
    const plan = [];
    for (let r = enc.fila + 1; r < filas.length; r++) {
      const row = filas[r] || [];
      if (!row.some(x => String(x == null ? '' : x).trim() !== '')) continue;
      const nroFila = r + 1;
      const base = {
        fila: nroFila,
        tipo: String(cel(row, 'tipo') || '').trim(),
        lugar: String(cel(row, 'lugar') || '').trim(),
        equipos: String(cel(row, 'equipos') || '').trim(),
        obs: String(cel(row, 'obs') || '').trim(),
        noProg: siNo(cel(row, 'noProg'))
      };
      const errores = [];
      if (!base.tipo) errores.push('falta el tipo de trabajo');
      base.poligonos = null; base.centro = null;
      const polRaw = String(cel(row, 'poligono') || '').trim();
      if (polRaw) {
        if (!polis) errores.push('los polígonos solo se pueden usar con el usuario de Venta No Autorizada');
        else {
          const rp = resolverPoligonos(polRaw, polis);
          if (rp.malos.length) errores.push(`polígono desconocido: ${rp.malos.join(', ')}`);
          else if (rp.ids.length) { base.poligonos = rp.ids; base.lugar = textoPol(rp.nombres); base.centro = rp.centro; }
        }
      } else if (!base.lugar) errores.push('falta el lugar o el polígono');
      const hora = parseHora(cel(row, 'hora'));
      const horaFin = parseHora(cel(row, 'horaFin'));
      if (hora === null) errores.push(`hora desde inválida ("${cel(row, 'hora')}")`);
      if (horaFin === null) errores.push(`hora hasta inválida ("${cel(row, 'horaFin')}")`);
      if (hora && horaFin && horaFin < hora) errores.push('la hora hasta es anterior a la hora desde');
      base.hora = hora || ''; base.horaFin = horaFin || '';

      // fechas
      let fechas = [];
      const lf = parseListaFechas(cel(row, 'fecha'), hoy);
      if (lf.malas.length) errores.push(`fecha inválida: ${lf.malas.join(', ')}`);
      if (lf.fechas.length) fechas = lf.fechas;
      else if (!lf.malas.length) {
        const dRaw = cel(row, 'desde'), hRaw = cel(row, 'hasta');
        const d = parseFecha(dRaw, hoy), h = parseFecha(hRaw, hoy);
        if (!dRaw && !hRaw) errores.push('falta la fecha (o el rango desde/hasta)');
        else if (!d) errores.push(`fecha desde inválida ("${dRaw}")`);
        else if (!h) errores.push(hRaw ? `fecha hasta inválida ("${hRaw}")` : 'falta la fecha hasta');
        else if (h < d) errores.push('la fecha hasta es anterior a la fecha desde');
        else {
          const dias = parseDias(cel(row, 'dias'));
          if (dias && dias.error) errores.push(dias.error);
          else {
            const n = Math.round((deYMD(h) - deYMD(d)) / 86400000) + 1;
            if (n > MAX_DIAS_RANGO) errores.push(`el rango es de ${n} días (máximo ${MAX_DIAS_RANGO})`);
            else for (let i = 0; i < n; i++) {
              const f = ymdUTC(new Date(deYMD(d).getTime() + i * 86400000));
              if (!dias || dias.includes(diaSemana(f))) fechas.push(f);
            }
          }
        }
      }
      const ex = parseListaFechas(cel(row, 'excluir'), hoy);
      if (ex.malas.length) errores.push(`fecha a excluir inválida: ${ex.malas.join(', ')}`);
      const exSet = new Set(ex.fechas);
      fechas = [...new Set(fechas)].filter(f => !exSet.has(f)).sort();
      if (!errores.length && !fechas.length) errores.push('con esos días y exclusiones no queda ninguna fecha');

      if (errores.length) plan.push({ ...base, fecha: '', estado: 'error', msg: errores.join('; ') });
      else fechas.forEach(f => plan.push({ ...base, fecha: f, estado: 'nueva', msg: '' }));
    }
    const validas = plan.filter(p => p.estado === 'nueva').length;
    if (validas > MAX_TOTAL) return { error: `El archivo genera ${validas} actividades. El máximo por importación es ${MAX_TOTAL}; partilo en varios.` };
    // repetidas dentro del mismo archivo
    const vistos = new Set();
    plan.forEach(p => {
      if (p.estado !== 'nueva') return;
      const k = clave(p);
      if (vistos.has(k)) { p.estado = 'repetida'; p.msg = 'repetida dentro del archivo'; } else vistos.add(k);
    });
    return { plan };
  }
  const clave = p => [p.fecha, norm(p.tipo), norm(p.lugar), p.hora || ''].join('|');

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = { parseFecha, parseListaFechas, parseHora, parseDias, armarPlan, mapearEncabezados, textoPol, resolverPoligonos };
  }
  if (typeof document === 'undefined') return;

  /* ============ Firebase (reusa la sesión abierta en la página) ============ */
  let fb = null;
  async function conectar() {
    if (fb) return fb;
    const A = await import(FB + 'firebase-app.js');
    const Au = await import(FB + 'firebase-auth.js');
    const F = await import(FB + 'firebase-firestore.js');
    const cfg = await import(location.origin + '/js/firebase-config.js');
    const app = A.getApps().length ? A.getApp() : A.initializeApp(cfg.firebaseConfig);
    const auth = Au.getAuth(app);
    await auth.authStateReady();
    fb = { auth, db: F.getFirestore(app), F, cfg };
    return fb;
  }
  function usuario() {
    const u = fb.auth.currentUser;
    if (!u) return null;
    const x = (fb.cfg.USUARIOS || []).find(z => norm(z.email) === norm(u.email));
    return { email: u.email, area: x ? x.area : null, nombre: x ? x.nombre : u.email };
  }

  /* ============ geolocalización (mismo criterio que la página) ============ */
  let geoCache = {};
  try { geoCache = JSON.parse(localStorage.getItem(KEY_GEO) || '{}'); } catch (e) { geoCache = {}; }
  let ultimoGeo = 0;
  async function geocode(lugar) {
    const k = norm(lugar);
    if (geoCache[k]) return geoCache[k];
    const espera = 1100 - (Date.now() - ultimoGeo);
    if (espera > 0) await new Promise(r => setTimeout(r, espera));
    ultimoGeo = Date.now();
    const q = lugar.replace(/,\s*comuna\s*\d+/i, '') + ', Ciudad Autónoma de Buenos Aires, Argentina';
    try {
      const r = await fetch('https://nominatim.openstreetmap.org/search?format=json&limit=1&q=' + encodeURIComponent(q));
      if (!r.ok) return null;
      const j = await r.json();
      const res = j[0] ? { lat: +(+j[0].lat).toFixed(6), lng: +(+j[0].lon).toFixed(6) } : 'fail';
      geoCache[k] = res;
      try { localStorage.setItem(KEY_GEO, JSON.stringify(geoCache)); } catch (e) { }
      return res;
    } catch (e) { return null; }
  }

  /* ============ interfaz ============ */
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const css = `
  #ci-btn{position:fixed;left:16px;bottom:16px;z-index:9998;background:#1f3347;color:#fff;border:0;border-radius:22px;padding:10px 16px;font:600 14px system-ui,sans-serif;box-shadow:0 3px 10px rgba(0,0,0,.25);cursor:pointer}
  #ci-btn:hover{background:#2e9aa6}
  #ci-ov{position:fixed;inset:0;z-index:9999;background:rgba(10,20,30,.55);display:flex;align-items:center;justify-content:center;font:14px system-ui,sans-serif;color:#1d2733}
  #ci-box{background:#fff;border-radius:12px;width:min(1100px,96vw);max-height:92vh;display:flex;flex-direction:column;box-shadow:0 10px 40px rgba(0,0,0,.35)}
  #ci-box header{padding:14px 18px;border-bottom:1px solid #e3e8ee;display:flex;justify-content:space-between;align-items:center;gap:12px}
  #ci-box header h2{margin:0;font-size:17px}
  #ci-box .ci-sub{color:#5e7f96;font-size:12.5px}
  #ci-body{padding:14px 18px;overflow:auto;flex:1}
  #ci-box footer{padding:12px 18px;border-top:1px solid #e3e8ee;display:flex;gap:10px;justify-content:space-between;align-items:center;flex-wrap:wrap}
  .ci-b{border:1px solid #c9d3dd;background:#fff;border-radius:8px;padding:8px 13px;font:600 13px system-ui,sans-serif;cursor:pointer;color:#1f3347}
  .ci-b.pri{background:#1f3347;color:#fff;border-color:#1f3347}
  .ci-b.pel{color:#b3261e;border-color:#e3b3ae}
  .ci-b:disabled{opacity:.45;cursor:default}
  .ci-x{background:none;border:0;font-size:22px;cursor:pointer;color:#5e7f96}
  .ci-row{display:flex;gap:16px;align-items:center;flex-wrap:wrap;margin-bottom:10px}
  .ci-row label{display:flex;gap:6px;align-items:center}
  .ci-res{display:flex;gap:8px;flex-wrap:wrap;margin:10px 0}
  .ci-chip{border-radius:14px;padding:4px 10px;font-weight:600;font-size:12.5px}
  .c-nueva{background:#e2f4ea;color:#17663a}.c-existe{background:#eef1f4;color:#5e6b78}.c-repetida{background:#fff4d6;color:#7a5a00}.c-error{background:#fde7e5;color:#b3261e}
  #ci-tab{border-collapse:collapse;width:100%;font-size:12.5px}
  #ci-tab th{position:sticky;top:0;background:#f4f7fa;text-align:left;padding:6px 8px;border-bottom:1px solid #dbe2e9}
  #ci-tab td{padding:5px 8px;border-bottom:1px solid #eef1f4;vertical-align:top}
  #ci-tab tr.error td{background:#fff8f7}
  #ci-tab tr.existe td,#ci-tab tr.repetida td{color:#8a96a3}
  .ci-msg{padding:10px 12px;border-radius:8px;margin:8px 0}
  .ci-msg.ok{background:#e2f4ea;color:#17663a}.ci-msg.err{background:#fde7e5;color:#b3261e}.ci-msg.inf{background:#eef4f8;color:#1f3347}
  .ci-conf{background:#fff4d6;border-radius:8px;padding:10px 12px;display:flex;gap:10px;align-items:center;flex-wrap:wrap}
  `;

  let plan = [], archivo = '', yo = null, coordsExistentes = {}, ocupado = false;

  function montar() {
    if (document.getElementById('ci-btn')) return;
    const st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);
    const b = document.createElement('button');
    b.id = 'ci-btn'; b.type = 'button'; b.textContent = '📥 Importar Excel';
    b.addEventListener('click', abrir);
    document.body.appendChild(b);
  }

  async function abrir() {
    let ov = document.getElementById('ci-ov');
    if (ov) ov.remove();
    ov = document.createElement('div'); ov.id = 'ci-ov';
    ov.innerHTML = `
      <div id="ci-box">
        <header><div><h2>Importar programación desde Excel</h2><div class="ci-sub" id="ci-who">Conectando…</div></div>
          <button class="ci-x" id="ci-cerrar" title="Cerrar">×</button></header>
        <div id="ci-body">
          <div class="ci-row">
            <input type="file" id="ci-file" accept=".xlsx,.xls,.xlsm,.csv">
            <button class="ci-b" id="ci-plant" type="button">Descargar plantilla</button>
          </div>
          <div class="ci-row">
            <label><input type="checkbox" id="ci-geo" checked> Ubicar los lugares en el mapa (≈1 seg. por lugar nuevo)</label>
            <label><input type="checkbox" id="ci-dup" checked> Saltear las que ya están cargadas (misma fecha, tipo, lugar y hora)</label>
          </div>
          <div id="ci-out"><div class="ci-msg inf">Elegí el archivo. El lugar va por <b>Polígono</b> (uno o varios, separados por coma) o como dirección en <b>Lugar</b>. Cada fila puede ser una fecha suelta, varias fechas separadas por coma, o un rango <b>Fecha desde / Fecha hasta</b> con los <b>Días</b> en que se repite (ej. <i>L a V</i>, <i>lun, mié, vie</i>, <i>SADOFE</i>, <i>todos</i>).</div></div>
        </div>
        <footer><div id="ci-undo"></div><div id="ci-acc"></div></footer>
      </div>`;
    document.body.appendChild(ov);
    ov.querySelector('#ci-cerrar').onclick = () => { if (!ocupado) ov.remove(); };
    ov.addEventListener('click', e => { if (e.target === ov && !ocupado) ov.remove(); });
    ov.querySelector('#ci-plant').onclick = descargarPlantilla;
    ov.querySelector('#ci-file').onchange = e => leerArchivo(e.target.files[0]);
    ov.querySelector('#ci-dup').onchange = () => { if (plan.length) marcarExistentes().then(render); };
    pintarDeshacer();
    try {
      await conectar();
      yo = usuario();
      const who = ov.querySelector('#ci-who');
      if (!yo) who.innerHTML = '<b style="color:#b3261e">No hay sesión iniciada.</b> Entrá con el usuario de tu área y volvé a abrir esto.';
      else if (!yo.area) who.innerHTML = `Usuario <b>${esc(yo.nombre)}</b>: no tiene un área asignada, así que no puede cargar actividades.`;
      else who.innerHTML = `Se va a cargar como <b>${esc(yo.nombre)}</b> (${esc(yo.email)})`;
    } catch (e) {
      console.error(e);
      ov.querySelector('#ci-who').textContent = 'No pude conectar con la base: ' + e.message;
    }
  }

  function descargarPlantilla() {
    const aoa = [
      ['Tipo de trabajo', 'Polígono', 'Lugar', 'Fecha', 'Fecha desde', 'Fecha hasta', 'Días', 'Excluir', 'Hora desde', 'Hora hasta', 'Equipos', 'Observaciones', 'No programada'],
      ['manteros avellaneda', 'Avellaneda', '', '', '01/12/2026', '31/12/2026', 'L a V', '08/12/2026, 25/12/2026', '07:00', '18:00', '', '', ''],
      ['recorrida', 'Once', '', '', '01/12/2026', '31/12/2026', 'SADOFE', '', '10:00', '16:00', '', '', ''],
      ['operativo especial', '', 'Plaza Miserere', '05/12/2026, 12/12/2026', '', '', '', '', '09:00', '13:00', 'Equipo 2', 'con Logística', 'NO']
    ];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = [22, 26, 28, 22, 12, 12, 12, 22, 10, 10, 14, 22, 13].map(w => ({ wch: w }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Programación');
    XLSX.writeFile(wb, 'Plantilla_Programacion_Calendario.xlsx');
  }

  function leerArchivo(file) {
    if (!file) return;
    archivo = file.name;
    const out = document.getElementById('ci-out');
    out.innerHTML = '<div class="ci-msg inf">Leyendo…</div>';
    const fr = new FileReader();
    fr.onload = async () => {
      try { await procesarBuffer(fr.result); }
      catch (e) { console.error(e); out.innerHTML = `<div class="ci-msg err">No pude leer el archivo: ${esc(e.message)}</div>`; }
    };
    fr.readAsArrayBuffer(file);
  }

  async function procesarBuffer(buf) {
    const out = document.getElementById('ci-out');
    const wb = XLSX.read(buf, { type: 'array', cellDates: false });
    const nombre = wb.SheetNames.find(n => /programaci/i.test(n)) || wb.SheetNames[0];
    const filas = XLSX.utils.sheet_to_json(wb.Sheets[nombre], { header: 1, raw: true, defval: '' });
    const r = armarPlan(filas, new Date(), await poligonosDelUsuario());
    if (r.error) { plan = []; out.innerHTML = `<div class="ci-msg err">${esc(r.error)}</div>`; pintarAcciones(); return; }
    plan = r.plan;
    out.innerHTML = '<div class="ci-msg inf">Revisando qué ya está cargado…</div>';
    await marcarExistentes();
    render();
  }

  // La página solo ofrece polígonos al área VNA (ZONAS.pol.areas)
  let polisCache = null;
  async function poligonosDelUsuario() {
    if (!yo || yo.area !== 'VNA') return null;
    if (!polisCache) {
      const r = await fetch(location.origin + '/data/poligonos_vna.json');
      if (!r.ok) throw new Error('no pude leer la lista de polígonos (' + r.status + ')');
      polisCache = await r.json();
    }
    return polisCache;
  }

  async function marcarExistentes() {
    plan.forEach(p => { if (p.estado === 'existe' && !p.cargada) { p.estado = 'nueva'; p.msg = ''; } });
    const fechas = plan.filter(p => p.fecha).map(p => p.fecha).sort();
    coordsExistentes = {};
    if (!fechas.length || !fb || !yo || !yo.area) return;
    const { F, db } = fb;
    const s = await F.getDocs(F.query(F.collection(db, 'actividades'),
      F.where('fecha', '>=', fechas[0]), F.where('fecha', '<=', fechas[fechas.length - 1])));
    const ya = new Set();
    s.docs.forEach(d => {
      const a = d.data();
      if (typeof a.lat === 'number' && a.lugar) coordsExistentes[norm(a.lugar)] = { lat: a.lat, lng: a.lng };
      if (a.area === yo.area) ya.add(clave(a));
    });
    if (!document.getElementById('ci-dup').checked) return;
    plan.forEach(p => { if (p.estado === 'nueva' && ya.has(clave(p))) { p.estado = 'existe'; p.msg = 'ya está en el calendario'; } });
  }

  function render() {
    const out = document.getElementById('ci-out');
    const cuenta = { nueva: 0, existe: 0, repetida: 0, error: 0 };
    plan.forEach(p => cuenta[p.estado]++);
    const filasErr = new Set(plan.filter(p => p.estado === 'error').map(p => p.fila)).size;
    const lugaresNuevos = new Set(plan.filter(p => p.estado === 'nueva' && !p.poligonos && !coordsExistentes[norm(p.lugar)] && !geoCache[norm(p.lugar)]).map(p => norm(p.lugar))).size;
    const MAXV = 600;
    const filas = plan.slice(0, MAXV).map(p => `
      <tr class="${p.estado}">
        <td>${p.fila}</td>
        <td>${p.fecha ? `${DIAS[diaSemana(p.fecha)].slice(0, 3)} ${ddmm(p.fecha)}` : '—'}</td>
        <td>${esc(p.hora)}${p.horaFin ? '–' + esc(p.horaFin) : ''}</td>
        <td>${esc(p.tipo)}</td><td>${esc(p.lugar)}${p.poligonos ? ' <span class="ci-chip c-existe" style="padding:1px 7px;font-size:11px">polígono</span>' : ''}</td><td>${esc(p.equipos)}</td>
        <td>${{ nueva: 'Nueva', existe: 'Ya existe', repetida: 'Repetida', error: 'Error' }[p.estado]}${p.msg ? ` <span style="color:#8a96a3">· ${esc(p.msg)}</span>` : ''}</td>
      </tr>`).join('');
    out.innerHTML = `
      <div class="ci-sub">Archivo: <b>${esc(archivo)}</b></div>
      <div class="ci-res">
        <span class="ci-chip c-nueva">${cuenta.nueva} para cargar</span>
        ${cuenta.existe ? `<span class="ci-chip c-existe">${cuenta.existe} ya existen</span>` : ''}
        ${cuenta.repetida ? `<span class="ci-chip c-repetida">${cuenta.repetida} repetidas en el archivo</span>` : ''}
        ${cuenta.error ? `<span class="ci-chip c-error">${filasErr} fila${filasErr > 1 ? 's' : ''} con error (no se cargan)</span>` : ''}
        ${lugaresNuevos && document.getElementById('ci-geo').checked ? `<span class="ci-chip c-existe">${lugaresNuevos} lugar${lugaresNuevos > 1 ? 'es' : ''} a ubicar</span>` : ''}
      </div>
      <table id="ci-tab"><thead><tr><th>Fila</th><th>Fecha</th><th>Horario</th><th>Tipo</th><th>Lugar</th><th>Equipos</th><th>Estado</th></tr></thead>
      <tbody>${filas}</tbody></table>
      ${plan.length > MAXV ? `<div class="ci-sub" style="margin-top:6px">Se muestran las primeras ${MAXV} de ${plan.length}.</div>` : ''}`;
    pintarAcciones();
  }

  function pintarAcciones(html) {
    const acc = document.getElementById('ci-acc');
    if (!acc) return;
    if (html != null) { acc.innerHTML = html; return; }
    const n = plan.filter(p => p.estado === 'nueva').length;
    const puede = n && yo && yo.area && !ocupado;
    acc.innerHTML = `<button class="ci-b pri" id="ci-go" ${puede ? '' : 'disabled'}>Cargar ${n} actividad${n === 1 ? '' : 'es'}</button>`;
    const go = document.getElementById('ci-go');
    if (go) go.onclick = () => confirmarCarga(n);
  }

  function confirmarCarga(n) {
    pintarAcciones(`<div class="ci-conf">Se van a crear <b>${n}</b> actividades en el área <b>${esc(yo.nombre)}</b>. ¿Seguimos?
      <button class="ci-b" id="ci-no">Volver</button><button class="ci-b pri" id="ci-si">Sí, cargar</button></div>`);
    document.getElementById('ci-no').onclick = () => pintarAcciones();
    document.getElementById('ci-si').onclick = cargar;
  }

  function progreso(txt) { pintarAcciones(`<span class="ci-sub">${esc(txt)}</span>`); }

  async function cargar() {
    ocupado = true;
    const out = document.getElementById('ci-out');
    const nuevas = plan.filter(p => p.estado === 'nueva');
    const usarGeo = document.getElementById('ci-geo').checked;
    const coords = {};
    try {
      if (usarGeo) {
        const lugares = [...new Set(nuevas.filter(p => !p.poligonos).map(p => p.lugar))];
        for (let i = 0; i < lugares.length; i++) {
          const l = lugares[i];
          progreso(`Ubicando lugares… ${i + 1}/${lugares.length}`);
          coords[l] = coordsExistentes[norm(l)] || await geocode(l);
        }
      }
      const { F, db } = fb;
      const que = `Alta por importación de Excel (${archivo})`.slice(0, 200);
      const creados = [];
      for (let i = 0; i < nuevas.length; i += LOTE) {
        progreso(`Guardando… ${Math.min(i + LOTE, nuevas.length)}/${nuevas.length}`);
        const b = F.writeBatch(db);
        const ids = [];
        nuevas.slice(i, i + LOTE).forEach(p => {
          const ref = F.doc(F.collection(db, 'actividades'));
          const data = {
            fecha: p.fecha, tipo: p.tipo, lugar: p.lugar, hora: p.hora, horaFin: p.horaFin,
            equipos: p.equipos, obs: p.obs, noProg: p.noProg,
            modPor: yo.email, modEn: F.serverTimestamp(),
            area: yo.area, creadoPor: yo.email, creadoEn: F.serverTimestamp()
          };
          const g = p.poligonos ? null : coords[p.lugar];
          if (p.poligonos) {
            // igual que el formulario en modo polígonos: ids + punto en el centro del primero, sin barrio/comuna
            data.poligonos = p.poligonos;
            if (p.centro) Object.assign(data, { lat: p.centro[0], lng: p.centro[1], geoFail: false });
          } else if (g && g !== 'fail') Object.assign(data, { lat: g.lat, lng: g.lng, geoFail: false });
          else if (g === 'fail') data.geoFail = true;
          b.set(ref, data);
          b.set(F.doc(F.collection(db, 'historial')), { actividadId: ref.id, area: yo.area, quien: yo.email, que, cuando: F.serverTimestamp() });
          ids.push(ref.id);
        });
        try { await b.commit(); }
        catch (e) {
          guardarUltima(creados);
          throw new Error(`${e.code || ''} ${e.message}. Quedaron cargadas ${creados.length} de ${nuevas.length}.`);
        }
        creados.push(...ids);
        nuevas.slice(i, i + LOTE).forEach(p => { p.estado = 'existe'; p.cargada = true; p.msg = 'cargada ahora'; });
      }
      guardarUltima(creados);
      const sinUbicar = usarGeo ? nuevas.filter(p => !p.poligonos && coords[p.lugar] === 'fail').length : 0;
      ocupado = false;
      render();
      out.insertAdjacentHTML('afterbegin', `<div class="ci-msg ok">Listo: se cargaron <b>${creados.length}</b> actividades.${sinUbicar ? ` ${sinUbicar} quedaron sin ubicar en el mapa (el lugar no se encontró); se pueden ubicar editándolas.` : ''}</div>`);
    } catch (e) {
      console.error(e);
      ocupado = false;
      pintarAcciones();
      out.insertAdjacentHTML('afterbegin', `<div class="ci-msg err">Error al guardar: ${esc(e.message)}</div>`);
    }
    pintarDeshacer();
  }

  function guardarUltima(ids) {
    if (!ids.length) return;
    try { localStorage.setItem(KEY_ULT, JSON.stringify({ archivo, cuando: Date.now(), email: yo.email, area: yo.area, ids })); } catch (e) { }
  }
  function leerUltima() { try { return JSON.parse(localStorage.getItem(KEY_ULT) || 'null'); } catch (e) { return null; } }

  function pintarDeshacer(html) {
    const el = document.getElementById('ci-undo');
    if (!el) return;
    if (html != null) { el.innerHTML = html; return; }
    const u = leerUltima();
    if (!u || !u.ids || !u.ids.length) { el.innerHTML = ''; return; }
    const f = new Date(u.cuando);
    el.innerHTML = `<button class="ci-b pel" id="ci-undo-b" title="Borra las actividades creadas por la última importación">Deshacer última importación (${u.ids.length}, ${pad(f.getDate())}/${pad(f.getMonth() + 1)} ${pad(f.getHours())}:${pad(f.getMinutes())})</button>`;
    document.getElementById('ci-undo-b').onclick = () => {
      pintarDeshacer(`<div class="ci-conf">Se van a <b>borrar ${u.ids.length}</b> actividades de "${esc(u.archivo)}", aunque se hayan editado después. No se puede revertir.
        <button class="ci-b" id="ci-u-no">Volver</button><button class="ci-b pel" id="ci-u-si">Sí, borrar</button></div>`);
      document.getElementById('ci-u-no').onclick = () => pintarDeshacer();
      document.getElementById('ci-u-si').onclick = () => deshacer(u);
    };
  }

  async function deshacer(u) {
    const out = document.getElementById('ci-out');
    if (!fb || !yo || yo.email !== u.email) {
      out.insertAdjacentHTML('afterbegin', `<div class="ci-msg err">La última importación la hizo ${esc(u.email)}; entrá con ese usuario para deshacerla.</div>`);
      pintarDeshacer(); return;
    }
    ocupado = true;
    const { F, db } = fb;
    let borradas = 0;
    try {
      for (let i = 0; i < u.ids.length; i += LOTE) {
        pintarDeshacer(`<span class="ci-sub">Borrando… ${Math.min(i + LOTE, u.ids.length)}/${u.ids.length}</span>`);
        const b = F.writeBatch(db);
        const parte = u.ids.slice(i, i + LOTE);
        parte.forEach(id => {
          b.delete(F.doc(db, 'actividades', id));
          b.set(F.doc(F.collection(db, 'historial')), { actividadId: id, area: yo.area, quien: yo.email, que: `Baja por deshacer importación de Excel (${u.archivo})`.slice(0, 200), cuando: F.serverTimestamp() });
        });
        await b.commit();
        borradas += parte.length;
      }
      localStorage.removeItem(KEY_ULT);
      out.insertAdjacentHTML('afterbegin', `<div class="ci-msg ok">Se borraron ${borradas} actividades de la última importación.</div>`);
      if (plan.length) { await marcarExistentes(); render(); }
    } catch (e) {
      console.error(e);
      if (borradas) { u.ids = u.ids.slice(borradas); try { localStorage.setItem(KEY_ULT, JSON.stringify(u)); } catch (x) { } }
      out.insertAdjacentHTML('afterbegin', `<div class="ci-msg err">No se pudo deshacer: ${esc(e.message)}${borradas ? ` (se borraron ${borradas})` : ''}</div>`);
    }
    ocupado = false;
    pintarDeshacer();
  }

  montar();
})();
