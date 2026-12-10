/* Sanver · Garantías
   Captura y edición de OT que escribe directo en la tabla MATRIZ del Excel en OneDrive / SharePoint,
   usando Microsoft Graph con la cuenta de Microsoft 365 de quien la usa. No guarda datos en GitHub. */
'use strict';

const $ = s => document.querySelector(s);
const $$ = s => [...document.querySelectorAll(s)];
const LS = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} },
  del(k) { try { localStorage.removeItem(k); } catch (e) {} }
};
const CFG = Object.assign({ clientId: '', tenantId: '', tabla: 'MATRIZ', hojaListas: 'VALIDACION DATOS', filasRecientes: 250 },
  window.SANVER_CFG || {}, LS.get('sg_cfg', {}));
const SCOPES = ['User.Read', 'Files.ReadWrite.All'];
const GRAPH = 'https://graph.microsoft.com/v1.0';

/* ---------- campos que se capturan (el resto de columnas son fórmulas y no se tocan) ---------- */
const FIELDS = [
  { k: 'folio', h: ['FOLIO DE OT'], t: 'num', req: true },
  { k: 'fecha_asig', h: ['FECHA DE ASIGNACION'], t: 'date', req: true },
  { k: 'estatus', h: ['ESTATUS DEL EQUIPO'], t: 'txt', req: true },
  { k: 'empresa', h: ['EMPRESA'], t: 'txt', req: true, chip: true },
  { k: 'responsable', h: ['RESPONSABLE'], t: 'txt', req: true },
  { k: 'cliente', h: ['NOMBRE DEL CLIENTE'], t: 'txt' },
  { k: 'categoria', h: ['CATEGORIA CLIENTE'], t: 'txt', chip: true },
  { k: 'recepcion', h: ['RECEPCION DE EQUIPO'], t: 'date' },
  { k: 'fecha_diag', h: ['FECHA DE DIAGNOSTICO'], t: 'date' },
  { k: 'fecha_rep', h: ['FECHA DE REPARACION'], t: 'date' },
  { k: 'fecha_ent', h: ['FECHA DE ENTREGA'], t: 'date' },
  { k: 'tipo', h: ['TIPO DE SERVICIO'], t: 'txt', req: true, chip: true },
  { k: 'clave', h: ['CLAVE'], t: 'num' },
  { k: 'marca', h: ['MARCA'], t: 'txt' },
  { k: 'serie', h: ['NUMERO DE SERIE O ACTIVO'], t: 'txt' },
  { k: 'dictamen', h: ['DICTAMEN'], t: 'txt' },
  { k: 'procedio', h: ['PROCEDIO A GARANTIA'], t: 'txt', chip: true },
  { k: 'costo_ref', h: ['COSTO REFACCION'], t: 'num' },
  { k: 'clave_ref', h: ['CLAVE REFACCION O NUM DE PARTE'], t: 'txt' },
  { k: 'desc_ref', h: ['DESCRIPCION DE LA REFACCION'], t: 'txt' },
  { k: 'tecnico', h: ['TECNICO'], t: 'txt' },
  { k: 'observ', h: ['OBSERVACIONES'], t: 'txt' },
  { k: 'h_primer', h: ['PRIMER MENSAJE'], t: 'time' },
  { k: 'h_resp', h: ['RESPUESTA DE GARANTIAS'], t: 'time' },
  { k: 'h_resol', h: ['ASINACION DE FOLIO O RESOLUCION VIA REMOTA', 'ASIGNACION DE FOLIO O RESOLUCION VIA REMOTA'], t: 'time' }
];
const FK = Object.fromEntries(FIELDS.map(f => [f.k, f]));
const LIST_DEFAULTS = {
  tipo: ['GARANTIA', 'DIGITAL', 'ACTIVO', 'INVENTARIO', 'REPARACION CST', 'CLIENTE EXTERNO', 'INVENTARIO VIEJO', 'ACTIVO VIEJO'],
  empresa: ['MAYORISTA', 'MAS FERRE', 'NUEVA GENERACION', 'OBJETIVOS DYCA', 'CLIENTE EXTERNO', 'SANVER FORTE'],
  estatus: ['PENDIENTE POR LLEGAR', 'PENDIENTE POR REVISAR', 'PENDIENTE POR REPARAR', 'PENDIENTE POR REFACCIONES', 'PENDIENTE COTIZACIÓN',
    'PENDIENTE POR ENTREGAR A DEVOLUCIONES', 'PENDIENTE POR BAJA DE ACTIVO', 'ATENDIDO VIA REMOTA', 'ENTREGADO', 'CANCELADO'],
  categoria: ['N/A', 'A', 'AA', 'AAA', 'P'],
  procedio: ['SI APLICA', 'NO APLICA'],
  responsable: [], tecnico: []
};

/* ---------- utilidades ---------- */
const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase()
  .replace(/\./g, ' ').replace(/\s+/g, ' ').trim();
const clean = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
const colLetter = n => { let s = ''; n++; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const colIndex = L => [...L.toUpperCase()].reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;
const pad = n => String(n).padStart(2, '0');
const hoyISO = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const ahoraHM = () => { const d = new Date(); return `${pad(d.getHours())}:${pad(d.getMinutes())}`; };
const isoToSerial = iso => { const [y, m, d] = iso.split('-').map(Number); return Date.UTC(y, m - 1, d) / 86400000 + 25569; };
const serialToISO = n => { const d = new Date(Math.round((n - 25569) * 86400000)); return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`; };
const hmToFrac = hm => { const [h, m] = hm.split(':').map(Number); return (h * 60 + m) / 1440; };
const fracToHM = f => { const t = Math.round((f % 1) * 1440); return `${pad(Math.floor(t / 60) % 24)}:${pad(t % 60)}`; };
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const sleep = ms => new Promise(r => setTimeout(r, ms));
let toastT;
function toast(t, err) { const e = $('#toast'); e.textContent = t; e.className = err ? 'e' : ''; e.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => e.hidden = true, err ? 7000 : 3500); }

/* ---------- autenticación ---------- */
let pca = null, cuenta = null;
async function initAuth() {
  pca = new msal.PublicClientApplication({
    auth: {
      clientId: CFG.clientId,
      authority: 'https://login.microsoftonline.com/' + (CFG.tenantId || 'organizations'),
      redirectUri: location.origin + location.pathname.replace(/index\.html$/, '')
    },
    cache: { cacheLocation: 'localStorage' }
  });
  await pca.initialize();
  const r = await pca.handleRedirectPromise();
  if (r && r.account) pca.setActiveAccount(r.account);
  cuenta = pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (cuenta) pca.setActiveAccount(cuenta);
}
async function token() {
  try {
    const r = await pca.acquireTokenSilent({ scopes: SCOPES, account: cuenta });
    return r.accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|consent_required/.test(e.errorCode || '')) {
      await pca.acquireTokenRedirect({ scopes: SCOPES, account: cuenta });
      await new Promise(() => {}); // la página se va a Microsoft
    }
    throw e;
  }
}

/* ---------- Microsoft Graph ---------- */
async function g(method, path, body, { retry = true } = {}) {
  for (let i = 0; ; i++) {
    const t = await token();
    let r;
    try {
      r = await fetch(path.startsWith('http') ? path : GRAPH + path, {
        method, headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' },
        body: body ? JSON.stringify(body) : undefined
      });
    } catch (e) { const x = new Error('Sin conexión a internet'); x.offline = true; throw x; }
    if ((r.status === 429 || r.status === 503 || r.status === 504 || r.status === 409) && retry && i < 3) {
      await sleep((Number(r.headers.get('Retry-After')) || 2 + i * 2) * 1000); continue;
    }
    if (!r.ok) {
      let msg = r.status + '';
      try { const j = await r.json(); msg = (j.error && (j.error.message || j.error.code)) || msg; } catch (e) {}
      const x = new Error(msg); x.status = r.status; throw x;
    }
    return r.status === 204 ? null : r.json();
  }
}
const shareId = url => 'u!' + btoa(unescape(encodeURIComponent(url.trim()))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
const WB = () => `/drives/${ARCH.driveId}/items/${ARCH.itemId}/workbook`;
const rng = (hoja, addr) => `${WB()}/worksheets/${encodeURIComponent(hoja)}/range(address='${addr}')`;

/* ---------- estado ---------- */
let ARCH = LS.get('sg_archivo', null); // {driveId,itemId,nombre}
const S = { hoja: '', c0: 0, r0: 0, r1: 0, ncol: 0, headers: [], col: {}, folios: new Map(), recientes: [], listas: {}, maxFolio: 0 };
let modo = { tipo: 'nuevo', fila: null, folio: null, orig: {} };

async function leerTabla() {
  const tr = await g('GET', `${WB()}/tables/${encodeURIComponent(CFG.tabla)}/range?$select=address`);
  // Ej.: 'OT-2026'!A1:AG1605
  const m = /^(?:'?(.*?)'?!)?\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/.exec(tr.address);
  if (!m) throw new Error('No pude leer la dirección de la tabla: ' + tr.address);
  S.hoja = m[1].replace(/''/g, "'"); S.c0 = colIndex(m[2]); S.r0 = +m[3]; S.r1 = +m[5]; S.ncol = colIndex(m[4]) - S.c0 + 1;
  S.L0 = m[2]; S.L1 = m[4];
}
async function cargarTodo() {
  await leerTabla();
  const enc = await g('GET', rng(S.hoja, `${S.L0}${S.r0}:${S.L1}${S.r0}`) + '?$select=values');
  S.headers = enc.values[0];
  S.col = {};
  S.headers.forEach((h, i) => { const n = norm(h); FIELDS.forEach(f => { if (f.h.some(x => norm(x) === n) && S.col[f.k] == null) S.col[f.k] = i; }); });
  const faltan = FIELDS.filter(f => S.col[f.k] == null).map(f => f.h[0]);
  if (S.col.folio == null) throw new Error('La tabla ' + CFG.tabla + ' no tiene la columna FOLIO DE OT.');
  S.faltan = faltan;
  await cargarFolios();
  await cargarRecientes();
  await cargarListas();
}
async function cargarFolios() {
  const L = colLetter(S.c0 + S.col.folio);
  const v = await g('GET', rng(S.hoja, `${L}${S.r0 + 1}:${L}${S.r1}`) + '?$select=values');
  S.folios = new Map(); S.maxFolio = 0;
  v.values.forEach((r, i) => { const f = clean(r[0]); if (f) { S.folios.set(f, S.r0 + 1 + i); const n = Number(f); if (isFinite(n) && n > S.maxFolio && n < 9000000) S.maxFolio = n; } });
}
async function cargarRecientes() {
  const desde = Math.max(S.r0 + 1, S.r1 - CFG.filasRecientes + 1);
  if (S.r1 < desde) { S.recientes = []; return; }
  const v = await g('GET', rng(S.hoja, `${S.L0}${desde}:${S.L1}${S.r1}`) + '?$select=values,text');
  S.recientes = v.values.map((vals, i) => ({ fila: desde + i, vals, text: v.text[i] })).filter(x => clean(x.vals[S.col.folio]));
}
async function cargarListas() {
  const L = { ...LIST_DEFAULTS };
  try {
    const u = await g('GET', `${WB()}/worksheets/${encodeURIComponent(CFG.hojaListas)}/usedRange(valuesOnly=true)?$select=values`);
    const [hdr, ...rows] = u.values;
    const mapa = { 'ESTATUS DE EQUIPO': 'estatus', 'ESTATUS DEL EQUIPO': 'estatus', 'EMPRESA': 'empresa', 'RESPONSABLE': 'responsable', 'TIPO DE SERVICIO': 'tipo' };
    hdr.forEach((h, i) => {
      const k = mapa[norm(h)]; if (!k) return;
      const vals = [...new Set(rows.map(r => clean(r[i])).filter(Boolean))];
      if (vals.length) L[k] = k === 'estatus' ? ordenarEstatus(vals) : vals;
    });
  } catch (e) { console.warn('No se pudieron leer las listas', e); }
  // técnicos: los que más aparecen en las OT recientes
  if (S.col.tecnico != null) {
    const c = {}; S.recientes.forEach(r => { const t = clean(r.vals[S.col.tecnico]).toUpperCase(); if (t && t !== 'N/A' && t !== 'CANCELADO') c[t] = (c[t] || 0) + 1; });
    L.tecnico = Object.entries(c).filter(([, n]) => n >= 2).sort((a, b) => b[1] - a[1]).map(([t]) => t);
  }
  // tipo y empresa: los más usados primero
  [['tipo', S.col.tipo], ['empresa', S.col.empresa]].forEach(([k, i]) => {
    if (i == null) return; const c = {}; S.recientes.forEach(r => { const v = norm(r.vals[i]); c[v] = (c[v] || 0) + 1; });
    L[k] = [...L[k]].sort((a, b) => (c[norm(b)] || 0) - (c[norm(a)] || 0));
  });
  S.listas = L;
}
const ordenarEstatus = vals => [...vals.filter(v => /^PENDIENTE/i.test(v)), ...vals.filter(v => !/^PENDIENTE/i.test(v))];

/* ---------- formulario ---------- */
function pintarListas() {
  const L = S.listas;
  ['tipo', 'empresa', 'categoria', 'procedio'].forEach(k => {
    $('#c_' + k).innerHTML = L[k].map(v => `<button type="button" aria-pressed="false" data-v="${esc(v)}">${esc(v)}</button>`).join('');
  });
  $('#estatus').innerHTML = '<option value="">Elige…</option>' + L.estatus.map(v => `<option>${esc(v)}</option>`).join('');
  $('#dl_resp').innerHTML = L.responsable.map(v => `<option value="${esc(v)}">`).join('');
  $('#dl_tec').innerHTML = L.tecnico.map(v => `<option value="${esc(v)}">`).join('');
  FIELDS.forEach(f => { const el = $('#' + f.k) || $('#c_' + f.k); if (el && S.col[f.k] == null) { const w = el.closest('.grid > div, section.card, details.card'); if (w) w.hidden = true; } });
}
function chipVal(k) { const b = $(`#c_${k} button[aria-pressed=true]`); return b ? b.dataset.v : ''; }
function setChip(k, v) {
  const box = $('#c_' + k); const nv = norm(v); let hit = false;
  box.querySelectorAll('button[data-v]').forEach(b => { const on = !!nv && norm(b.dataset.v) === nv; b.setAttribute('aria-pressed', on); hit = hit || on; });
  if (nv && !hit) { // valor que no está en la lista: se agrega para no perderlo
    box.insertAdjacentHTML('beforeend', `<button type="button" aria-pressed="true" data-v="${esc(clean(v))}">${esc(clean(v))}</button>`);
  }
}
function leerForm() {
  const o = {};
  FIELDS.forEach(f => { o[f.k] = f.chip ? chipVal(f.k) : clean(($('#' + f.k) || {}).value || ''); });
  return o;
}
function ponerForm(o) {
  FIELDS.forEach(f => {
    const v = o[f.k] == null ? '' : o[f.k];
    if (f.chip) setChip(f.k, v);
    else if (f.k === 'estatus') {
      const sel = $('#estatus'); if (v && ![...sel.options].some(op => norm(op.value) === norm(v))) sel.insertAdjacentHTML('beforeend', `<option>${esc(v)}</option>`);
      sel.value = [...sel.options].find(op => norm(op.value) === norm(v))?.value || '';
    } else { const el = $('#' + f.k); if (el) el.value = v; }
  });
  $('#secDigital').open = norm(o.tipo) === 'DIGITAL' || !!(o.h_primer || o.h_resp || o.h_resol);
}
function celdaAForm(f, v) {
  if (v === '' || v == null) return '';
  if (f.t === 'date') return typeof v === 'number' ? serialToISO(v) : '';
  if (f.t === 'time') return typeof v === 'number' ? fracToHM(v) : (/^\d{1,2}:\d{2}/.test(v) ? v.slice(0, 5).padStart(5, '0') : '');
  return clean(v);
}
function formACelda(f, v) {
  if (v === '') return '';
  if (f.t === 'date') return isoToSerial(v);
  if (f.t === 'time') return hmToFrac(v);
  if (f.t === 'num') { const n = Number(String(v).replace(/[$,\s]/g, '')); return isFinite(n) ? n : v; }
  return v.toUpperCase();
}
function nuevo() {
  modo = { tipo: 'nuevo', fila: null, folio: null, orig: {} };
  $('#f').reset();
  ponerForm({ folio: S.maxFolio ? String(S.maxFolio + 1) : '', fecha_asig: hoyISO(), recepcion: hoyISO(), estatus: 'PENDIENTE POR LLEGAR', cliente: 'N/A', categoria: 'N/A' });
  $('#folio').readOnly = false;
  $('#modo').innerHTML = `Nueva OT · el folio sugerido es el siguiente al último de la matriz (${S.maxFolio || '—'}).`;
  $('#btnGuardar').textContent = 'Guardar en la matriz';
  pintarPendientes();
}
function abrir(fila, vals) {
  const o = {}; FIELDS.forEach(f => { if (S.col[f.k] != null) o[f.k] = celdaAForm(f, vals[S.col[f.k]]); });
  modo = { tipo: 'editar', fila, folio: o.folio, orig: { ...o } };
  $('#f').reset(); ponerForm(o);
  $('#folio').readOnly = true;
  $('#modo').innerHTML = `Editando la <b>OT ${esc(o.folio)}</b> (fila ${fila} de la hoja ${esc(S.hoja)}). Solo se guardan los campos que cambies. <button type="button" class="mini" id="btnCancelarEd">Nueva OT</button>`;
  $('#btnCancelarEd').onclick = () => { nuevo(); scrollTo(0, 0); };
  $('#btnGuardar').textContent = 'Guardar cambios';
  ver('captura'); scrollTo(0, 0);
}
function validar(o) {
  const faltan = FIELDS.filter(f => f.req && S.col[f.k] != null && !o[f.k]).map(f => ({ folio: 'folio', fecha_asig: 'fecha de asignación', estatus: 'estatus', empresa: 'empresa', responsable: 'responsable', tipo: 'tipo de servicio' }[f.k] || f.k));
  if (faltan.length) return 'Falta: ' + faltan.join(', ');
  if (!/^\d+$/.test(o.folio)) return 'El folio debe ser un número.';
  for (const k of ['h_primer', 'h_resp', 'h_resol']) if (o[k] && !/^\d{2}:\d{2}$/.test(o[k])) return 'Revisa el formato de las horas (hh:mm).';
  return '';
}

/* ---------- guardar ---------- */
let guardando = false;
async function guardar() {
  if (guardando) return;
  const o = leerForm(); const e = validar(o);
  if (e) { toast(e, true); return; }
  guardando = true; const b = $('#btnGuardar'); b.disabled = true; b.innerHTML = '<span class="spin"></span> Guardando…';
  try {
    if (modo.tipo === 'nuevo') {
      await agregarOT(o);
      toast(`OT ${o.folio} guardada en la matriz`);
      await refrescar(); nuevo();
    } else {
      const n = await editarOT(o);
      toast(n ? `OT ${o.folio} actualizada (${n} campo${n > 1 ? 's' : ''})` : 'No había cambios que guardar');
      await refrescar(); nuevo();
    }
    scrollTo(0, 0);
  } catch (err) {
    console.error(err);
    if (err.offline && modo.tipo === 'nuevo') { encolar(o); toast('Sin señal: la OT quedó guardada en el teléfono y se enviará al volver la conexión.', true); nuevo(); }
    else toast('No se guardó: ' + err.message, true);
  } finally { guardando = false; b.disabled = false; b.textContent = modo.tipo === 'nuevo' ? 'Guardar en la matriz' : 'Guardar cambios'; }
}

async function agregarOT(o) {
  await leerTabla(); await cargarFolios();
  if (S.folios.has(o.folio)) throw new Error(`el folio ${o.folio} ya existe en la fila ${S.folios.get(o.folio)}. Búscalo en "Buscar / editar".`);
  // filas modelo: las últimas 30 de la tabla. Por columna se toma la fórmula más reciente y el formato de la última fila.
  const desde = Math.max(S.r0 + 1, S.r1 - 29);
  const ult = await g('GET', rng(S.hoja, `${S.L0}${desde}:${S.L1}${S.r1}`) + '?$select=formulasR1C1,numberFormat');
  const nf = ult.numberFormat[ult.numberFormat.length - 1];
  const fR1 = new Array(S.ncol).fill('');
  for (let i = 0; i < S.ncol; i++) {
    for (let k = ult.formulasR1C1.length - 1; k >= 0; k--) { const x = ult.formulasR1C1[k][i]; if (typeof x === 'string' && x.startsWith('=')) { fR1[i] = x; break; } }
  }
  const fila = new Array(S.ncol).fill('');
  const conDato = new Set();
  FIELDS.forEach(f => { const i = S.col[f.k]; if (i == null) return; const v = formACelda(f, o[f.k]); if (v !== '') { fila[i] = v; conDato.add(i); } });
  const add = await g('POST', `${WB()}/tables/${encodeURIComponent(CFG.tabla)}/rows/add`, { index: null, values: [fila] }, { retry: false });
  const r = S.r0 + 1 + add.index;
  // formatos iguales a la fila anterior (fechas, horas, moneda)
  await g('PATCH', rng(S.hoja, `${S.L0}${r}:${S.L1}${r}`), { numberFormat: [nf] });
  // fórmulas: se copian de las filas anteriores en las columnas sin dato capturado
  const ahora = await g('GET', rng(S.hoja, `${S.L0}${r}:${S.L1}${r}`) + '?$select=formulasR1C1');
  const actual = ahora.formulasR1C1[0];
  const tramos = []; let ini = -1;
  for (let i = 0; i <= S.ncol; i++) {
    const falta = i < S.ncol && !conDato.has(i) && typeof fR1[i] === 'string' && fR1[i].startsWith('=') && actual[i] !== fR1[i];
    if (falta && ini < 0) ini = i;
    if (!falta && ini >= 0) { tramos.push([ini, i - 1]); ini = -1; }
  }
  for (const [a, z] of tramos) {
    await g('PATCH', rng(S.hoja, `${colLetter(S.c0 + a)}${r}:${colLetter(S.c0 + z)}${r}`), { formulasR1C1: [fR1.slice(a, z + 1)] });
  }
  return r;
}

async function editarOT(o) {
  const cambios = FIELDS.filter(f => S.col[f.k] != null && f.k !== 'folio' && (o[f.k] || '') !== (modo.orig[f.k] || ''));
  if (!cambios.length) return 0;
  // confirmar que la fila sigue siendo la misma OT (alguien pudo ordenar o insertar filas)
  await leerTabla(); await cargarFolios();
  const r = S.folios.get(String(modo.folio));
  if (!r) throw new Error(`ya no encuentro la OT ${modo.folio} en la matriz.`);
  for (const f of cambios) {
    const v = formACelda(f, o[f.k]);
    await g('PATCH', rng(S.hoja, `${colLetter(S.c0 + S.col[f.k])}${r}`), { values: [[v]] });
  }
  return cambios.length;
}

/* ---------- cola sin señal ---------- */
const cola = () => LS.get('sg_cola', []);
function encolar(o) { const c = cola(); c.push({ o, t: Date.now() }); LS.set('sg_cola', c); pintarPendientes(); }
function pintarPendientes() { const n = cola().length; $('#pendBox').hidden = !n; $('#pendTxt').textContent = n ? `${n} OT guardada${n > 1 ? 's' : ''} en el teléfono, pendiente${n > 1 ? 's' : ''} de enviar a la matriz.` : ''; }
let enviandoCola = false;
async function enviarCola() {
  if (enviandoCola || !navigator.onLine) return; const c = cola(); if (!c.length) return;
  enviandoCola = true; let ok = 0;
  try {
    while (cola().length) {
      const [x, ...resto] = cola();
      try { await agregarOT(x.o); ok++; } catch (e) {
        if (e.offline) break;
        if (/ya existe/.test(e.message)) { toast(`La OT ${x.o.folio} ya estaba en la matriz; se quitó de pendientes.`); }
        else { toast(`OT ${x.o.folio}: ${e.message}`, true); break; }
      }
      LS.set('sg_cola', resto);
    }
  } finally { enviandoCola = false; pintarPendientes(); }
  if (ok) { toast(`${ok} OT pendiente${ok > 1 ? 's' : ''} enviada${ok > 1 ? 's' : ''} a la matriz`); refrescar(); }
}

/* ---------- buscar ---------- */
let filtro = 'todas';
function pintarLista() {
  const q = norm($('#q').value); const hoy = isoToSerial(hoyISO());
  const iF = S.col.folio, iE = S.col.estatus, iR = S.col.responsable, iC = S.col.cliente, iB = S.col.fecha_asig, iT = S.col.tipo;
  let xs = [...S.recientes].sort((a, b) => (Number(b.vals[iF]) || 0) - (Number(a.vals[iF]) || 0));
  if (filtro === 'pend') xs = xs.filter(x => /^PENDIENTE/.test(norm(x.vals[iE])));
  if (filtro === 'hoy') xs = xs.filter(x => x.vals[iB] === hoy);
  if (q) xs = xs.filter(x => [iF, iE, iR, iC, iT].some(i => i != null && norm(x.vals[i]).includes(q)));
  let extra = '';
  if (q && /^\d+$/.test(q) && S.folios.has(q) && !xs.some(x => clean(x.vals[iF]) === q)) {
    extra = `<button class="ot" data-fila="${S.folios.get(q)}"><div class="r1"><span class="num">OT ${esc(q)}</span><span class="st">Abrir</span></div><div class="d">Fila ${S.folios.get(q)} · más antigua, se carga al tocar</div></button>`;
  }
  $('#cuenta').textContent = `${xs.length} de las ${S.recientes.length} OT más recientes` + (q ? ' coinciden' : '');
  $('#lista').innerHTML = extra + (xs.slice(0, 120).map(x => {
    const est = clean(x.vals[iE]); const cls = /^PENDIENTE/.test(norm(est)) ? 'p' : (/CANCEL/.test(norm(est)) ? 'c' : '');
    return `<button class="ot" data-fila="${x.fila}"><div class="r1"><span class="num">OT ${esc(clean(x.vals[iF]))}</span><span class="st ${cls}">${esc(est || 'SIN ESTATUS')}</span></div>
      <div class="d">${esc(clean(x.vals[iR]))}${iT != null ? ' · ' + esc(clean(x.vals[iT])) : ''}${iB != null && typeof x.vals[iB] === 'number' ? ' · ' + esc(serialToISO(x.vals[iB]).split('-').reverse().join('/')) : ''}</div></button>`;
  }).join('') || (extra ? '' : '<div class="empty">No hay OT que coincidan.</div>'));
}
async function abrirFila(fila) {
  let x = S.recientes.find(r => r.fila === fila);
  if (!x) {
    toast('Cargando OT…');
    const v = await g('GET', rng(S.hoja, `${S.L0}${fila}:${S.L1}${fila}`) + '?$select=values');
    x = { fila, vals: v.values[0] };
  }
  abrir(fila, x.vals);
}

/* ---------- vistas ---------- */
function ver(v) {
  $('#vCaptura').hidden = v !== 'captura'; $('#vBuscar').hidden = v !== 'buscar'; $('#bar').hidden = v !== 'captura';
  $$('#tabs button').forEach(b => b.setAttribute('aria-selected', b.dataset.v === v));
  if (v === 'buscar') pintarLista();
}
async function refrescar() { try { await leerTabla(); await cargarFolios(); await cargarRecientes(); if (!$('#vBuscar').hidden) pintarLista(); } catch (e) { console.warn(e); } }

function setup(html) {
  $('#vSetup').innerHTML = html; $('#vSetup').hidden = false;
  ['#vCaptura', '#vBuscar', '#bar', '#tabs'].forEach(s => $(s).hidden = true);
}
function pantallaIds() {
  setup(`<h2>Conectar con Microsoft 365</h2>
  <p>Falta el registro de la app en Microsoft. Pega aquí los dos identificadores (solo se hace una vez en este dispositivo).</p>
  <label for="sCli">Id. de aplicación (cliente)</label><input id="sCli" placeholder="00000000-0000-0000-0000-000000000000">
  <label for="sTen" style="margin-top:10px">Id. de directorio (inquilino)</label><input id="sTen" placeholder="00000000-0000-0000-0000-000000000000">
  <p class="muted">URI de redirección que debe estar registrada como “Aplicación de página única”: <b>${esc(location.origin + location.pathname.replace(/index\.html$/, ''))}</b></p>
  <button class="btn pri" id="sGo" type="button" style="width:100%">Guardar</button>`);
  $('#sGo').onclick = () => {
    const c = $('#sCli').value.trim(), t = $('#sTen').value.trim(); const re = /^[0-9a-f-]{36}$/i;
    if (!re.test(c) || !re.test(t)) { toast('Revisa los dos identificadores (36 caracteres).', true); return; }
    LS.set('sg_cfg', { clientId: c, tenantId: t }); location.reload();
  };
}
function pantallaLogin() {
  setup(`<h2>Bienvenida</h2><p>Inicia sesión con tu cuenta de Microsoft de Sanver (la del correo de la empresa) para capturar en la matriz de garantías.</p>
  <button class="btn pri" id="sLogin" type="button" style="width:100%">Iniciar sesión con Microsoft</button>`);
  $('#sLogin').onclick = () => pca.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
}
function pantallaArchivo(msg) {
  setup(`<h2>Elegir la matriz</h2>
  <p>Pega el vínculo del archivo de Excel de la matriz en OneDrive o SharePoint.</p>
  <ol class="muted"><li>Abre el archivo en OneDrive (en la computadora o la app).</li><li>Compartir → Copiar vínculo (personas de la organización, con permiso de edición).</li><li>Pégalo aquí.</li></ol>
  ${msg ? `<p class="err">${esc(msg)}</p>` : ''}
  <label for="sUrl">Vínculo del archivo</label><input id="sUrl" inputmode="url" placeholder="https://…sharepoint.com/…">
  <button class="btn pri" id="sGo" type="button" style="width:100%;margin-top:12px">Conectar</button>
  <p class="muted">Sesión: ${esc(cuenta ? cuenta.username : '')} · <a href="#" id="sOut">cambiar de cuenta</a></p>`);
  $('#sOut').onclick = ev => { ev.preventDefault(); pca.logoutRedirect(); };
  $('#sGo').onclick = async () => {
    const u = $('#sUrl').value.trim(); if (!/^https:\/\//.test(u)) { toast('Pega el vínculo completo (empieza con https://).', true); return; }
    const b = $('#sGo'); b.disabled = true; b.innerHTML = '<span class="spin"></span> Conectando…';
    try {
      const it = await g('GET', `/shares/${shareId(u)}/driveItem?$select=id,name,parentReference`);
      ARCH = { driveId: it.parentReference.driveId, itemId: it.id, nombre: it.name };
      await cargarTodo();
      LS.set('sg_archivo', ARCH); arrancar();
    } catch (e) { ARCH = null; pantallaArchivo('No pude abrir ese archivo: ' + e.message); }
  };
}
function pantallaAjustes() {
  setup(`<h2>Ajustes</h2>
  <p><b>Archivo:</b> ${esc(ARCH ? ARCH.nombre : '—')}<br><b>Tabla:</b> ${esc(CFG.tabla)} en la hoja ${esc(S.hoja)} (${S.r1 - S.r0} filas)<br><b>Sesión:</b> ${esc(cuenta ? cuenta.username : '—')}</p>
  ${S.faltan && S.faltan.length ? `<p class="err">Columnas que no encontré en la tabla: ${esc(S.faltan.join(', '))}</p>` : '<p class="okb">Todas las columnas de captura están conectadas.</p>'}
  <div class="grid">
    <button class="btn sec" id="aVolver" type="button">Volver</button>
    <button class="btn sec" id="aRecargar" type="button">Recargar listas y OT</button>
    <button class="btn sec" id="aArchivo" type="button">Cambiar de archivo</button>
    <button class="btn sec" id="aSalir" type="button">Cerrar sesión</button>
  </div>`);
  $('#aVolver').onclick = () => arrancar(true);
  $('#aRecargar').onclick = async () => { try { await cargarTodo(); pintarListas(); toast('Datos actualizados'); arrancar(true); } catch (e) { toast(e.message, true); } };
  $('#aArchivo').onclick = () => { LS.del('sg_archivo'); ARCH = null; pantallaArchivo(); };
  $('#aSalir').onclick = () => { LS.del('sg_archivo'); pca.logoutRedirect(); };
}

let listo = false;
async function arrancar(yaCargado) {
  $('#vSetup').hidden = true; $('#tabs').hidden = false; $('#btnAjustes').hidden = false;
  $('#sub').textContent = (ARCH && ARCH.nombre ? ARCH.nombre.replace(/\.xlsx?$/i, '') : 'Matriz de órdenes de trabajo');
  if (!yaCargado || !listo) { pintarListas(); nuevo(); }
  listo = true; ver('captura'); enviarCola();
}

async function main() {
  // eventos
  $('#tabs').onclick = e => { const b = e.target.closest('button[data-v]'); if (b) ver(b.dataset.v); };
  $('#btnGuardar').onclick = guardar;
  $('#btnLimpiar').onclick = () => { nuevo(); scrollTo(0, 0); };
  $('#btnAjustes').onclick = pantallaAjustes;
  $('#btnReintentar').onclick = enviarCola;
  document.addEventListener('click', e => {
    const c = e.target.closest('.chips[data-campo] button[data-v]');
    if (c) { const on = c.getAttribute('aria-pressed') !== 'true'; c.parentElement.querySelectorAll('button').forEach(x => x.setAttribute('aria-pressed', 'false')); c.setAttribute('aria-pressed', on); if (c.parentElement.dataset.campo === 'tipo' && on && norm(c.dataset.v) === 'DIGITAL') $('#secDigital').open = true; }
    const h = e.target.closest('[data-hoy]'); if (h) $('#' + h.dataset.hoy).value = hoyISO();
    const a = e.target.closest('[data-ahora]'); if (a) $('#' + a.dataset.ahora).value = ahoraHM();
    const ot = e.target.closest('.ot[data-fila]'); if (ot) abrirFila(Number(ot.dataset.fila)).catch(err => toast(err.message, true));
    const fb = e.target.closest('#fil button'); if (fb) { filtro = fb.dataset.f; $$('#fil button').forEach(x => x.setAttribute('aria-pressed', x === fb)); pintarLista(); }
  });
  $('#q').oninput = pintarLista;
  window.addEventListener('online', enviarCola);
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});

  if (!CFG.clientId || !CFG.tenantId) { pantallaIds(); return; }
  if (typeof msal === 'undefined') { setup('<p class="err">No cargó el componente de inicio de sesión. Revisa tu conexión y vuelve a abrir.</p>'); return; }
  try { await initAuth(); } catch (e) { setup(`<p class="err">Error al iniciar sesión: ${esc(e.message)}</p><button class="btn sec" onclick="location.reload()">Reintentar</button>`); return; }
  if (!cuenta) { pantallaLogin(); return; }
  if (!ARCH) { pantallaArchivo(); return; }
  setup('<p><span class="spin"></span> Abriendo la matriz…</p>');
  try { await cargarTodo(); arrancar(); }
  catch (e) {
    if (e.offline) { setup('<p class="err">Sin conexión. La app necesita internet para leer la matriz.</p><button class="btn sec" onclick="location.reload()">Reintentar</button>'); }
    else pantallaArchivo('No pude abrir la matriz: ' + e.message);
  }
}
main();
